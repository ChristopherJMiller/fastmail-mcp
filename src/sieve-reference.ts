import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { jmapFetch, readResponseBodyWithLimit } from './jmap-transport.js';

// MCP resources serving the RFC behind each Sieve capability. Only the fixed
// numbers below are ever fetched; the capability name just selects one.

export const SIEVE_RFC_MAP: Record<string, { rfc: number; description: string }> = {
  'core':              { rfc: 5228, description: 'Sieve base specification — tests (header, address, size, exists, allof, anyof, not), actions (keep, fileinto, redirect, discard, stop), match types (:is, :contains, :matches), control flow (if/elsif/else), require' },
  'variables':         { rfc: 5229, description: 'Variables extension — set action, ${var} substitution, match variables ${1}/${2}, modifiers (:lower, :upper, :upperfirst, :lowerfirst, :length, :quotewildcard)' },
  'vacation':          { rfc: 5230, description: 'Vacation auto-reply — automatic responses with rate limiting, :days, :subject, :from, :addresses, :mime parameters' },
  'relational':        { rfc: 5231, description: 'Relational extension — :value and :count match types for ordered/numeric comparisons (gt, ge, lt, le, eq, ne)' },
  'imap4flags':        { rfc: 5232, description: 'IMAP flags — setflag, addflag, removeflag actions and hasflag test for \\Seen, \\Flagged, \\Answered, custom $keywords' },
  'subaddress':        { rfc: 5233, description: 'Subaddress — :user and :detail address parts for plus-addressing (user+detail@domain)' },
  'date':              { rfc: 5260, description: 'Date and index — date/currentdate tests with parts (year, month, day, hour, minute, weekday, date, time, iso8601), :zone, :originalzone, :index for header instances' },
  'editheader':        { rfc: 5293, description: 'Edit headers — addheader and deleteheader actions for modifying message headers in-flight' },
  'body':              { rfc: 5173, description: 'Body extension — test against message body content with transforms (:raw, :text, :content)' },
  'envelope':          { rfc: 5228, description: 'Envelope test — test SMTP envelope from/to addresses (section 5.4 of base spec)' },
  'reject':            { rfc: 5429, description: 'Reject/ereject — refuse delivery with a reason sent back to sender' },
  'copy':              { rfc: 3894, description: 'Copy extension — :copy flag on fileinto/redirect to keep original and make a copy' },
  'mailbox':           { rfc: 5490, description: 'Mailbox extension — mailboxexists test, :create tag on fileinto, metadata/metadataexists tests' },
  'duplicate':         { rfc: 7352, description: 'Duplicate detection — duplicate test to detect repeat deliveries by Message-ID or custom :uniqueid with :handle and :seconds' },
  'special-use':       { rfc: 8579, description: 'Special-use — specialuse_exists test and :specialuse tag on fileinto for \\Trash, \\Junk, \\Archive, etc.' },
  'fcc':               { rfc: 8580, description: 'Filed carbon copy — :fcc parameter on message-generating actions (vacation) to save copies' },
  'vacation-seconds':  { rfc: 6131, description: 'Vacation-seconds — :seconds parameter for sub-day vacation response intervals' },
  'mailboxid':         { rfc: 9042, description: 'Mailbox ID — mailboxidexists test and :mailboxid on fileinto for immutable mailbox references that survive renames' },
  'processcalendar':   { rfc: 9671, description: 'Process calendar — processcalendar action for auto-processing iCalendar invites, updates, and cancellations' },
};

const URI_PREFIX = 'sieve-rfc://';
const MAX_RFC_BYTES = 2 * 1024 * 1024;

export function listSieveResources() {
  return Object.entries(SIEVE_RFC_MAP).map(([capability, info]) => ({
    uri: `${URI_PREFIX}${capability}`,
    name: `Sieve: ${capability} (RFC ${info.rfc})`,
    description: info.description,
    mimeType: 'text/plain',
  }));
}

export function listSieveResourceTemplates() {
  return [{
    uriTemplate: `${URI_PREFIX}{capability}`,
    name: 'Sieve RFC Reference',
    description: `The RFC for a Sieve capability. Available: ${Object.keys(SIEVE_RFC_MAP).join(', ')}`,
    mimeType: 'text/plain',
  }];
}

export async function readSieveResource(uri: string) {
  const capability = uri.startsWith(URI_PREFIX) ? uri.slice(URI_PREFIX.length) : '';
  if (!Object.prototype.hasOwnProperty.call(SIEVE_RFC_MAP, capability)) {
    throw new ProtocolError(
      ProtocolErrorCode.InvalidParams,
      `Unknown resource. Available: ${listSieveResources().map((resource) => resource.uri).join(', ')}`,
    );
  }
  const info = SIEVE_RFC_MAP[capability];
  const response = await jmapFetch(`https://www.rfc-editor.org/rfc/rfc${info.rfc}.txt`, { method: 'GET' });
  if (!response.ok) throw new Error(`Failed to fetch RFC ${info.rfc}: ${response.status}`);
  const text = (await readResponseBodyWithLimit(response, MAX_RFC_BYTES, `RFC ${info.rfc}`)).toString('utf8');
  return {
    contents: [{
      uri,
      mimeType: 'text/plain',
      text: `# Sieve capability: ${capability}\n# ${info.description}\n# Source: RFC ${info.rfc}\n\n${text}`,
    }],
  };
}
