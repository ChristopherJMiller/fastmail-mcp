import { escapeICalText, foldICalLine, normalizeTimeZone, validateAttendeeEmail } from './ical-patch.js';

// Recurrence rules and reminders for new events. Every value is checked against
// a fixed shape, so nothing caller-supplied can inject an iCalendar line.

export interface RecurrenceInput {
  frequency: string;
  interval?: number;
  count?: number;
  until?: string;
  byDay?: Array<{ day: string; nthOfPeriod?: number }>;
  byMonth?: Array<number | string>;
  byMonthDay?: number[];
}

export interface AlertInput {
  minutesBefore: number;
  type?: string;
}

function integer(value: unknown, field: string, min: number, max: number): number {
  const number = typeof value === 'string' && /^-?\d+$/.test(value.trim()) ? Number(value) : value;
  if (typeof number !== 'number' || !Number.isInteger(number) || number < min || number > max) {
    throw new Error(`${field} must be a whole number from ${min} to ${max}`);
  }
  return number;
}

function list(value: unknown, field: string): any[] {
  if (!Array.isArray(value) || value.length === 0) throw new Error(`${field} must be a non-empty array`);
  return value;
}

const compact = (date: Date) => date.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');

/** The UTC instant of a wall-clock time in a zone. */
function zonedToUtc(local: string, timeZone: string): Date {
  const wall = Date.parse(`${local}Z`);
  const format = new Intl.DateTimeFormat('en-US', {
    timeZone, hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric', second: 'numeric',
  });
  const offsetAt = (instant: number) => {
    const part = Object.fromEntries(format.formatToParts(instant).map((p) => [p.type, Number(p.value)]));
    return Date.UTC(part.year, part.month - 1, part.day, part.hour, part.minute, part.second) - instant;
  };
  // Second pass settles times near a DST change.
  const guess = wall - offsetAt(wall);
  return new Date(wall - offsetAt(guess));
}

/**
 * UNTIL must match DTSTART (RFC 5545 §3.3.10): a date for all-day events, a
 * local time for floating ones, UTC otherwise. A bare date includes that day.
 */
function formatUntil(until: unknown, start: string, timeZone?: string): string {
  const match = typeof until === 'string' ? /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2}:\d{2})(?:\.\d+)?(Z|[+-]\d{2}:\d{2})?)?$/.exec(until) : null;
  if (!match || Number.isNaN(Date.parse(until as string)) || new Date(`${match[1]}T00:00:00Z`).toISOString().slice(0, 10) !== match[1]) {
    throw new Error('recurrence.until must be an ISO 8601 date or date-time');
  }
  const [, date, time = '23:59:59', offset] = match;
  if (/^\d{4}-\d{2}-\d{2}$/.test(start)) return date.replace(/-/g, '');
  if (offset) {
    if (!timeZone && !/(?:Z|[+-]\d{2}:\d{2})$/.test(start)) {
      throw new Error('recurrence.until must be a local time when start has no time zone');
    }
    return compact(new Date(until as string));
  }
  const local = `${date}T${time}`;
  if (timeZone) return compact(zonedToUtc(local, normalizeTimeZone(timeZone)));
  const startOffset = /(Z|[+-]\d{2}:\d{2})$/.exec(start)?.[1];
  return startOffset ? compact(new Date(`${local}${startOffset}`)) : local.replace(/[-:]/g, '');
}

export function buildRRule(rule: RecurrenceInput, start: string, timeZone?: string): string {
  const frequency = String(rule?.frequency ?? '').toUpperCase();
  if (!['YEARLY', 'MONTHLY', 'WEEKLY', 'DAILY', 'HOURLY'].includes(frequency)) {
    throw new Error('recurrence.frequency must be yearly, monthly, weekly, daily or hourly');
  }
  if (rule.count !== undefined && rule.until !== undefined) {
    throw new Error('recurrence takes count or until, not both');
  }
  const parts = [`FREQ=${frequency}`];
  if (rule.interval !== undefined) parts.push(`INTERVAL=${integer(rule.interval, 'recurrence.interval', 1, 1000)}`);
  if (rule.count !== undefined) parts.push(`COUNT=${integer(rule.count, 'recurrence.count', 1, 10000)}`);
  if (rule.until !== undefined) parts.push(`UNTIL=${formatUntil(rule.until, start, timeZone)}`);
  if (rule.byMonth !== undefined) {
    parts.push(`BYMONTH=${list(rule.byMonth, 'recurrence.byMonth').map((m) => integer(m, 'recurrence.byMonth', 1, 12)).join(',')}`);
  }
  if (rule.byMonthDay !== undefined) {
    if (frequency === 'WEEKLY') throw new Error('recurrence.byMonthDay cannot be used with weekly');
    const days = list(rule.byMonthDay, 'recurrence.byMonthDay').map((d) => integer(d, 'recurrence.byMonthDay', -31, 31));
    if (days.includes(0)) throw new Error('recurrence.byMonthDay cannot be 0');
    parts.push(`BYMONTHDAY=${days.join(',')}`);
  }
  if (rule.byDay !== undefined) {
    const days = list(rule.byDay, 'recurrence.byDay').map((entry) => {
      const day = String(entry?.day ?? '').toUpperCase();
      if (!['MO', 'TU', 'WE', 'TH', 'FR', 'SA', 'SU'].includes(day)) {
        throw new Error('recurrence.byDay days must be mo, tu, we, th, fr, sa or su');
      }
      if (entry.nthOfPeriod === undefined) return day;
      if (frequency !== 'MONTHLY' && frequency !== 'YEARLY') {
        throw new Error('recurrence.byDay nthOfPeriod needs a monthly or yearly frequency');
      }
      const nth = integer(entry.nthOfPeriod, 'recurrence.byDay nthOfPeriod', -53, 53);
      if (nth === 0) throw new Error('recurrence.byDay nthOfPeriod cannot be 0');
      return `${nth}${day}`;
    });
    parts.push(`BYDAY=${days.join(',')}`);
  }
  return `RRULE:${parts.join(';')}`;
}

export function buildAlarms(alerts: AlertInput[], title: string, email: string): string[] {
  if (!Array.isArray(alerts)) throw new Error('alerts must be an array');
  return alerts.flatMap((alert) => {
    const minutes = integer(alert?.minutesBefore, 'alerts.minutesBefore', 0, 525600);
    const type = alert.type ?? 'display';
    if (type !== 'display' && type !== 'email') throw new Error('alerts.type must be display or email');
    const lines = [
      'BEGIN:VALARM',
      `ACTION:${type.toUpperCase()}`,
      `TRIGGER:${minutes === 0 ? 'PT0M' : `-PT${minutes}M`}`,
      foldICalLine(`DESCRIPTION:${escapeICalText(title)}`),
    ];
    if (type === 'email') {
      validateAttendeeEmail(email);
      lines.push(foldICalLine(`SUMMARY:${escapeICalText(title)}`), foldICalLine(`ATTENDEE:mailto:${email}`));
    }
    return [...lines, 'END:VALARM'];
  });
}

/** STATUS / CLASS lines, limited to the legal values. */
export function buildEventFlag(property: 'STATUS' | 'CLASS', value: unknown): string {
  const allowed = property === 'STATUS'
    ? { confirmed: 'CONFIRMED', tentative: 'TENTATIVE', cancelled: 'CANCELLED' }
    : { public: 'PUBLIC', private: 'PRIVATE', secret: 'CONFIDENTIAL' };
  const mapped = new Map(Object.entries(allowed)).get(String(value).toLowerCase());
  if (!mapped) throw new Error(`${property === 'STATUS' ? 'status' : 'privacy'} must be one of: ${Object.keys(allowed).join(', ')}`);
  return `${property}:${mapped}`;
}
