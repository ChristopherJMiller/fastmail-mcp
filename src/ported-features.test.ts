import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { FastmailAuth } from './auth.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { buildAlarms, buildEventFlag, buildRRule } from './ical-create.js';
import { extractVEvent } from './ical-parse.js';
import { buildEmailQueryFilter } from './jmap-query.js';

function contacts(...results: any[]) {
  const client = new ContactsCalendarClient(new FastmailAuth({ apiToken: 'fake-token' }));
  mock.method(client, 'getSession', async () => ({
    apiUrl: '', accountId: 'mail', capabilities: {}, primaryAccounts: { 'urn:ietf:params:jmap:contacts': 'contacts' },
  }));
  let call = 0;
  const request = mock.method(client, 'makeRequest', async (_request: any) => ({ methodResponses: [['x', results[call++], 'c']], sessionState: '' }));
  return { client, params: (index: number) => request.mock.calls[index].arguments[0].methodCalls[0][1] };
}

describe('contact groups and fields', () => {
  it('creates a group keyed by uid on the contacts account', async () => {
    const { client, params } = contacts({ created: { newGroup: { id: 'G1' } } });
    assert.equal(await client.createContactGroup({ name: 'Family', memberUids: ['u1'] }), 'G1');
    assert.equal(params(0).accountId, 'contacts');
    assert.equal(params(0).create.newGroup.kind, 'group');
    assert.deepEqual(params(0).create.newGroup.members, { u1: true });
  });

  it('patches members with escaped uids', async () => {
    const add = contacts({ list: [{ id: 'G1', kind: 'group' }] }, { updated: { G1: null } });
    await add.client.setGroupMembership('G1', ['a/b~c'], true);
    assert.deepEqual(add.params(1).update, { G1: { 'members/a~1b~0c': true } });
    const remove = contacts({ list: [{ id: 'G1', kind: 'group' }] }, { updated: { G1: null } });
    await remove.client.setGroupMembership('G1', ['u1'], false);
    assert.deepEqual(remove.params(1).update, { G1: { 'members/u1': null } });
  });

  it('will not add members to an ordinary contact', async () => {
    await assert.rejects(contacts({ list: [{ id: 'C1', kind: 'individual' }] }).client.setGroupMembership('C1', ['u'], true), /Not a contact group/);
    await assert.rejects(contacts({ list: [] }).client.setGroupMembership('C1', ['u'], true), /not found/);
  });

  it('stores company, birthday and structured addresses', async () => {
    const { client, params } = contacts({ created: { newContact: { id: 'C1' } } });
    await client.createContact({ name: { full: 'Ada' }, company: 'Engines', birthday: '1815-12-10', addresses: [{ street: '1 Main St', locality: 'London', countryCode: 'GB' }] });
    const card = params(0).create.newContact;
    assert.deepEqual(card.organizations, { o0: { name: 'Engines' } });
    assert.deepEqual(card.anniversaries, { a0: { kind: 'birth', date: { year: 1815, month: 12, day: 10 } } });
    assert.deepEqual(card.addresses.a0, { components: [{ kind: 'name', value: '1 Main St' }, { kind: 'locality', value: 'London' }], countryCode: 'gb' });
    await assert.rejects(contacts({}).client.createContact({ name: { full: 'A' }, birthday: '2026-02-30' }), /valid date/);
    await assert.rejects(contacts({}).client.createContact({ name: { full: 'A' }, addresses: [{ label: 'home' }] }), /Each address needs/);
  });

  it('clears company and birthday on update', async () => {
    const { client, params } = contacts({ list: [{ id: 'C1' }] }, { updated: { C1: null } });
    await client.updateContact('C1', { company: '', birthday: '' });
    assert.deepEqual(params(1).update, { C1: { organizations: null, anniversaries: null } });
  });
});

describe('date-only email filters', () => {
  it('become UTC midnight; full timestamps are untouched', () => {
    assert.deepEqual(buildEmailQueryFilter({ after: '2026-03-15', before: '2026-03-20T10:00:00Z' }), { after: '2026-03-15T00:00:00Z', before: '2026-03-20T10:00:00Z' });
  });
});

describe('recurrence rules', () => {
  const timed = '2026-04-07T09:00:00';
  it('builds common rules', () => {
    assert.equal(buildRRule({ frequency: 'weekly', byDay: [{ day: 'mo' }, { day: 'fr' }], count: 10 }, timed), 'RRULE:FREQ=WEEKLY;COUNT=10;BYDAY=MO,FR');
    assert.equal(buildRRule({ frequency: 'monthly', interval: 2, byDay: [{ day: 'tu', nthOfPeriod: -1 }] }, timed), 'RRULE:FREQ=MONTHLY;INTERVAL=2;BYDAY=-1TU');
    assert.equal(buildRRule({ frequency: 'yearly', byMonth: ['4', 5], byMonthDay: [7] }, timed), 'RRULE:FREQ=YEARLY;BYMONTH=4,5;BYMONTHDAY=7');
  });

  it('matches UNTIL to the kind of start', () => {
    const until = (value: string, start: string, zone?: string) => buildRRule({ frequency: 'daily', until: value }, start, zone).split('UNTIL=')[1];
    assert.equal(until('2026-04-30', '2026-04-07'), '20260430');
    assert.equal(until('2026-04-30', timed), '20260430T235959');
    assert.equal(until('2026-04-30', timed, 'America/New_York'), '20260501T035959Z');
    assert.equal(until('2026-12-30', timed, 'America/New_York'), '20261231T045959Z');
    assert.equal(until('2026-04-30T12:00:00Z', timed, 'America/New_York'), '20260430T120000Z');
    assert.equal(until('2026-04-30', '2026-04-07T09:00:00Z'), '20260430T235959Z');
  });

  it('rejects anything outside the grammar', () => {
    for (const rule of [
      { frequency: 'weekly\r\nATTENDEE:x' }, { frequency: 'daily', count: 1, until: '2026-05-01' }, { frequency: 'daily', interval: 0 },
      { frequency: 'daily', until: 'soon' }, { frequency: 'daily', until: '2026-02-30' }, { frequency: 'daily', until: '2026-05-01T00:00:00Z' },
      { frequency: 'weekly', byDay: [{ day: 'mo', nthOfPeriod: 1 }] }, { frequency: 'weekly', byDay: [{ day: 'xx' }] },
      { frequency: 'monthly', byMonthDay: [0] }, { frequency: 'yearly', byMonth: [13] },
    ]) assert.throws(() => buildRRule(rule as any, timed), Error, JSON.stringify(rule));
  });

  it('builds alarms and flags from fixed values', () => {
    assert.deepEqual(buildAlarms([{ minutesBefore: 15 }], 'A; b', 'me@example.com'), ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT15M', 'DESCRIPTION:A\\; b', 'END:VALARM']);
    assert.ok(buildAlarms([{ minutesBefore: 0, type: 'email' }], 'T', 'me@example.com').includes('ATTENDEE:mailto:me@example.com'));
    assert.throws(() => buildAlarms([{ minutesBefore: -5 }], 'T', 'me@example.com'));
    assert.equal(buildEventFlag('CLASS', 'secret'), 'CLASS:CONFIDENTIAL');
    assert.throws(() => buildEventFlag('STATUS', 'constructor'));
  });

  it('puts them in the created event, alarms last', async () => {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const create = mock.fn(async (_args: any) => ({}));
    (client as any).client = { fetchCalendars: async () => [{ displayName: 'P', url: '/p/' }], createCalendarObject: create };
    await client.createCalendarEvent({
      calendarId: 'P', title: 'Standup', start: timed, end: '2026-04-07T09:15:00', timeZone: 'Europe/London',
      status: 'tentative', privacy: 'private', alerts: [{ minutesBefore: 10 }], recurrence: { frequency: 'daily', count: 3 },
      participants: [{ email: 'a@example.com' }],
    });
    const event = extractVEvent(create.mock.calls[0].arguments[0].iCalString)!;
    for (const line of ['RRULE:FREQ=DAILY;COUNT=3', 'STATUS:TENTATIVE', 'CLASS:PRIVATE', 'TRIGGER:-PT10M']) assert.ok(event.includes(line), line);
    assert.ok(event.indexOf('ATTENDEE') < event.indexOf('BEGIN:VALARM'));
  });
});
