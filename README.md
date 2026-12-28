# Fastmail MCP Server (Unofficial)

An **unofficial** Model Context Protocol (MCP) server that provides access to the Fastmail API, enabling AI assistants to interact with email, contacts, calendar data, and files in WebDAV storage (such as Fastmail Files).

> **Disclaimer:** This is a community project. It is **not affiliated with, endorsed by, or supported by Fastmail**. "Fastmail" is a trademark of Fastmail Pty Ltd; it is used here only to describe compatibility with their public JMAP/CalDAV/WebDAV APIs. Use at your own risk under the terms of the project license.

## Features

### Core Email Operations
- List mailboxes and get mailbox statistics
- List, search, and filter emails with advanced criteria
- Get specific emails by ID with full content
- Send emails (text and HTML) with proper draft/sent handling
- Reply to emails with proper threading (In-Reply-To, References headers)
- Create, edit, and send email drafts (with or without threading)
- Email management: mark read/unread, delete, move between folders

### Advanced Email Features
- **Attachment Handling**: List, download, and send attachments; save attachments straight to WebDAV cloud storage
- **Privacy-lean metadata tools**: Metadata-only variants of list/search/thread tools (no body content)
- **Threading Support**: Get complete conversation threads
- **Advanced Search**: Multi-criteria filtering (sender, date range, attachments, read status)
- **Bulk Operations**: Process multiple emails simultaneously
- **Statistics & Analytics**: Account summaries and mailbox statistics

### Contacts Operations
- List all contacts with full contact information
- Get specific contacts by ID
- Search contacts by name or email
- Create, update, and delete contacts (JMAP ContactCard/set; requires an API token with read-write contacts scope)

### Calendar Operations
- List, get, create, update, and delete calendar events (via CalDAV)
- All-day and timed events, participants, recurrence-aware updates

### File Operations (WebDAV)
- List folders, stat and read files, and find files by name in Fastmail Files or any WebDAV server
- Text up to 1 MiB with charset handling, images as image content, PDFs as their text, metadata for other binaries
- Optional writes (the opt-in `files-write` group): write and replace files (guarded by etags), create folders, move and rename, and delete into a trash folder, never permanently
- Hide chosen folders from every WebDAV operation (`FASTMAIL_WEBDAV_HIDDEN_PATHS`)

### Deployment Options
- stdio (default) for desktop MCP clients
- Streamable HTTP (`FASTMAIL_HTTP_ADDR`) behind OIDC bearer-token checks, for remote clients
- Expose only some tool groups (`FASTMAIL_TOOLS`); the JMAP API token is needed only by the groups that use it

### Label vs Move Operations
- **move_email/bulk_move**: Replaces ALL mailboxes for an email (folder behavior)
- **add_labels/remove_labels**: Adds/removes SPECIFIC mailboxes while preserving others (label behavior)

### Identity & Account Management
- List available sending identities
- Account summary with comprehensive statistics

## Setup

### Prerequisites
- Node.js 22 LTS or newer (22, 24, or 26)
- A Fastmail account with API access
- Fastmail API token (not needed when `FASTMAIL_TOOLS` enables only groups that do not use JMAP, such as `files` or `calendar`; see [Tool groups](#tool-groups-fastmail_tools))

### Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   npm install
   ```

3. Build the project:
   ```bash
   npm run build
   ```

### Configuration

1. Get your Fastmail API token:
   - Log in to Fastmail web interface
   - Go to Settings → Privacy & Security
   - Find "Connected apps & API tokens" section
   - Click "Manage API tokens"
   - Click "New API token"
   - Copy the generated token

2. Set environment variables:
   ```bash
   export FASTMAIL_API_TOKEN="your_api_token_here"
   # Optional: customize base URL (defaults to https://api.fastmail.com)
   # Only api.fastmail.com and www.fastmailusercontent.com are accepted by default,
   # each with an optional regional prefix (phl.api.fastmail.com,
   # phl-www.fastmailusercontent.com) as returned by JMAP session discovery.
   # For self-hosted JMAP servers, also set FASTMAIL_ALLOW_UNSAFE_BASE_URL=true.
   export FASTMAIL_BASE_URL="https://api.fastmail.com"
   # Optional: customize attachment download directory (defaults to ~/Downloads/fastmail-mcp/).
   # download_attachment savePaths are confined to this directory; set it to the root
   # you want attachments saved under to write there directly in one step.
   export FASTMAIL_DOWNLOAD_DIR="/path/to/your/downloads"
   # Optional: require confirm: true on high-impact tools (sending, deleting, and
   # overwrites). Off by default; strongly recommended when the assistant reads
   # untrusted email. MCPB users can toggle "Require Confirmation" in settings.
   export FASTMAIL_REQUIRE_CONFIRM="true"
   # Optional: expose the developer-only test_bulk_operations tool. Hidden by default.
   # export FASTMAIL_ENABLE_TEST_TOOLS="true"
   ```

### Running the Server

Start the MCP server:
```bash
npm start
```

For development with auto-reload:
```bash
npm run dev
```

### Tool groups (`FASTMAIL_TOOLS`)

Tools are grouped by area. `FASTMAIL_TOOLS` takes a comma-separated list of groups and exposes only those: `tools/list` shows only their tools, and `tools/call` treats every other tool as unknown.

| Group | Tools | Needs |
|---|---|---|
| `email-read` | mailbox, read, search, thread, attachment and statistics tools, `save_attachment_to_webdav` | API token |
| `email-write` | send, reply, draft, mark, move, label, delete and bulk tools | API token |
| `contacts` | contact tools | API token |
| `calendar` | calendar tools | CalDAV credentials |
| `system` | `check_function_availability`, `test_bulk_operations` | API token |
| `files` | `list_files`, `stat_file`, `read_file`, `find_files` | WebDAV credentials |
| `files-write` | `write_file`, `create_folder`, `move_file`, `delete_file` (opt-in; needs `files`) | WebDAV credentials |
| `sieve` | mail filter tools and RFC references (opt-in; stdio only) | `--firefox-token` (Fastmail does not offer Sieve to API tokens) |

```bash
# Only the read-only file tools; no JMAP API token needed:
export FASTMAIL_TOOLS="files"
# Read and write files:
export FASTMAIL_TOOLS="files,files-write"
```

- Unset (or blank) means every group except `files-write` and `sieve`, which is the behaviour from before the setting existed. The API token is then required on every call, as before.
- `files-write` is never on unless named, and naming it without `files` stops startup: the write tools rely on `stat_file` and `list_files` for the etags that guard an overwrite.
- `sieve` is never on unless named, and stops startup in HTTP mode: it keeps scripts in local files and writes need a browser session.
- An unknown group name stops startup.
- With `FASTMAIL_TOOLS` set, `FASTMAIL_API_TOKEN` is required only if an enabled group needs it, and missing credentials for an enabled group are a startup error instead of a failure on first use.

### Local credential flags

- `--token-file <path>`: read the API token from a file instead of `FASTMAIL_API_TOKEN`.
- `--firefox-token`: use the Fastmail session you are signed in to in Firefox (needs `sqlite3` on `PATH`). This has your full account access, not a scoped token's. If no session is found, `FASTMAIL_API_TOKEN` is used. Refused in HTTP mode, and its cookies are never sent when `FASTMAIL_ALLOW_UNSAFE_BASE_URL` is set.

### Alongside Fastmail's official MCP server

Fastmail runs its own server at `https://api.fastmail.com/mcp`. To add only what you want from this one, name the groups, for example `FASTMAIL_TOOLS="files,files-write"` or `FASTMAIL_TOOLS="sieve"` with `--firefox-token`.

### HTTP mode (Streamable HTTP)

Set `FASTMAIL_HTTP_ADDR` to serve MCP over [Streamable HTTP](https://modelcontextprotocol.io/specification/2025-06-18/basic/transports#streamable-http) instead of stdio, for remote MCP clients:

| Path | |
|---|---|
| `/mcp` | the MCP endpoint; every request needs a valid bearer token |
| `/healthz` | `GET` returns `200 ok` without authentication, for health probes |

Serving is stateless: each request gets a fresh server instance, no session id is issued, and `GET`/`DELETE` on `/mcp` answer `405`. Both the 2026-07-28 protocol and 2025-era clients are served.

HTTP mode **verifies every token itself** and has no switch that turns this off. It needs an OpenID Connect provider that issues signed JWT access tokens (for example Dex), and refuses to start unless all three of these are set:

```bash
export FASTMAIL_HTTP_ADDR=":8080"                    # or "127.0.0.1:8080", "[::1]:8080"
export OIDC_ISSUER="https://login.example.com"       # HTTPS; discovery and JWKS come from here
export EXPECTED_CLIENT_ID="mcp-files"                # the OAuth client tokens must be minted for
export ALLOWED_EMAILS_FILE="/etc/fastmail-mcp/emails" # who may use the server
```

A request is served only if its `Authorization: Bearer` token:

- is signed by a key in the issuer's JWKS (found through `${OIDC_ISSUER}/.well-known/openid-configuration`, which must name the same issuer; asymmetric algorithms only). Keys are cached and refetched when a token names an unknown `kid`, at most every 30 seconds;
- has `iss` equal to `OIDC_ISSUER` and an `exp` that has not passed;
- was minted for `EXPECTED_CLIENT_ID`: the token's client (its single `aud`, or `azp` when `aud` lists several) must equal it, and `aud` must contain it;
- carries an `email` listed in `ALLOWED_EMAILS_FILE`, with `email_verified` not false. The file has one address per line; `#` starts a comment; matching ignores case. It is re-read every minute; if a re-read fails, nobody is admitted until it succeeds.

Anything else gets `401` with `WWW-Authenticate: Bearer`. The response does not say why; the reason is logged. Startup also fails if the allowlist cannot be read or is empty, if discovery fails, or if an enabled tool group lacks its credentials.

The server does not run an OAuth authorization server or publish protected-resource metadata; put it behind a gateway that does, or point clients at your provider directly. Request bodies over 1 MiB get `413`; with `files-write` enabled the cap grows to fit a base64 upload of `FASTMAIL_MAX_UPLOAD_BYTES` plus 64 KiB (about 10.7 MiB at the default). Text sent as `content` is counted after JSON escaping, so send large or binary files as `content_base64`.

### Container image

The `Dockerfile` builds a small image that runs as a non-root user and listens on port 8080 when `FASTMAIL_HTTP_ADDR=:8080` is set:

```bash
docker build -t fastmail-mcp .
docker run --rm -p 8080:8080 \
  -e FASTMAIL_HTTP_ADDR=:8080 -e FASTMAIL_TOOLS=files \
  -e OIDC_ISSUER=... -e EXPECTED_CLIENT_ID=... -e ALLOWED_EMAILS_FILE=/run/emails \
  -e FASTMAIL_WEBDAV_URL=https://myfiles.fastmail.com/ -e FASTMAIL_WEBDAV_USERNAME=... -e FASTMAIL_WEBDAV_PASSWORD=... \
  -v "$PWD/emails:/run/emails:ro" fastmail-mcp
```

### Run from a clone

```bash
git clone https://github.com/MadLlama25/fastmail-mcp && cd fastmail-mcp
npm install && npm run build
FASTMAIL_API_TOKEN="your_token" node dist/index.js
```

> Note: `npx github:MadLlama25/fastmail-mcp` does **not** work on npm 10 (a known npm
> `GitFetcher` bug). Use the clone above, or install the packaged
> [MCP Bundle](#install-as-a-claude-desktop-extension-mcpb).

## Install as a Claude Desktop Extension (MCPB)

You can install this server as an MCP Bundle (MCPB) for Claude Desktop using the packaged `.mcpb` file.

1. Build and pack:
   ```bash
   npm run build
   npx @anthropic-ai/mcpb pack
   ```
   This produces `fastmail-mcp.mcpb` in the project root.

2. Install into Claude Desktop:
   - Open the `.mcpb` file, or drag it into Claude Desktop
   - When prompted:
     - Fastmail API Token: paste your token (stored encrypted by Claude) — required
     - Fastmail Base URL: leave blank to use `https://api.fastmail.com` (default)
     - Download Directory: leave blank for `~/Downloads/fastmail-mcp/`
     - CalDAV Username / Password / Display Name: optional — required for calendar tools (use an app-specific password; see [CalDAV Calendar Support](#caldav-calendar-support))
     - WebDAV URL / Username / Password: optional — required for `save_attachment_to_webdav` (see [WebDAV file storage](#webdav-file-storage-optional))

3. Use any of the tools (e.g. `get_recent_emails`).

## Available Tools (60 Default; 61 with `FASTMAIL_ENABLE_TEST_TOOLS`; 4 more with `files-write`; 6 more with `sieve`)

**Response shape for list/search tools:** the query tools (`list_emails`, `list_emails_metadata`, `search_emails`, `search_emails_metadata`, `get_recent_emails`, `advanced_search`, `advanced_search_metadata`, `list_contacts`, `search_contacts`) return a `{"total", "items"}` JSON envelope — `total` is the server-reported match count, `items` the returned page. When the server reports no total, a bare array is returned. Email results include `mailboxIds` and resolved `mailboxPaths` (e.g. `["Gillhome.org/Catch-All"]`), strip invisible Fastmail padding characters from `preview` and collapse/trim whitespace, drop null/undefined fields, and omit internal `$x-*` keywords. When an unscoped search returns no results but matching messages exist in Trash/Spam, the envelope includes a `notes` array explaining how many were hidden and how to include them (`includeTrashSpam: true`).

Unknown tool parameters are rejected with `InvalidParams` rather than silently ignored.

**🎯 Most Popular Tools:**
- **check_function_availability**: Check what's available and get setup guidance  
- **send_email**: Full-featured email sending with proper draft/sent handling
- **advanced_search**: Powerful multi-criteria email filtering
- **get_recent_emails**: Quick access to recent emails from any mailbox

### Email Tools

- **list_mailboxes**: Get all mailboxes in your account. Every mailbox includes a `path` (e.g. `Gillhome.org/Catch-All`) to disambiguate duplicate leaf names. Default output omits the bulky `myRights` field (request it explicitly in `properties` if needed). On accounts with many mailboxes the full output can be large — pass `properties` for a slim view.
  - Parameters: `properties` (optional array of fields to return), `parentId` (optional; only children of this mailbox, `null` for top level)
- **get_mailbox_by_name**: Look up a mailbox by its full path from the root (e.g. `Inbox/Receipts`)
  - Parameters: `path` (required)
- **create_mailbox**: Create a new mailbox (folder/label)
  - Parameters: `name` (required), `parentId` (optional, omit or null for top level)
- **list_emails**: List emails from a specific mailbox or all mailboxes
  - Parameters: `mailboxId` (optional), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false; when `mailboxId` is omitted, Trash and Spam are excluded unless true)
- **list_emails_metadata**: List emails from a mailbox, metadata only (headers, no body content)
  - Parameters: `mailboxId` (optional), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
- **get_email**: Get a specific email by ID. Returns the text body by default (HTML body/HTML body values are omitted when a usable text body exists); HTML is returned automatically for HTML-only messages.
  - Parameters: `emailId` (required), `includeHtml` (optional, default false; include `htmlBody`/HTML `bodyValues`)
  - Results include `mailboxIds`/`mailboxPaths`, cleaned preview text, and meaningful keywords only.
- **get_email_metadata**: Get a specific email's metadata only (allowlisted headers, no body; includes `mailboxIds`/`mailboxPaths`)
  - Parameters: `emailId` (required)
- **send_email**: Send an email (supports threading via optional `inReplyTo` and `references` headers)
  - Parameters: `to` (required — array or comma-separated string), `cc` (optional array), `bcc` (optional array), `from` (optional), `mailboxId` (optional), `subject` (required), `textBody` (optional), `htmlBody` (optional), `inReplyTo` (optional array), `references` (optional array), `replyTo` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **reply_email**: Reply to an existing email with proper threading headers (automatically builds In-Reply-To and References). Set `send=false` to save as draft instead of sending.
  - Parameters: `originalEmailId` (required), `to` (optional array, defaults to the original message's Reply-To address, then its sender), `cc` (optional array), `bcc` (optional array), `from` (optional), `textBody` (optional), `htmlBody` (optional), `send` (optional boolean, default: true; ambiguous values such as `"0"` are rejected instead of sending), `replyTo` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **create_draft**: Create an email draft (at least one of to/subject/body/attachments required; supports threading headers for reply drafts)
  - Parameters: `to` (optional array), `cc` (optional array), `bcc` (optional array), `from` (optional), `mailboxId` (optional), `subject` (optional), `textBody` (optional), `htmlBody` (optional), `replyTo` (optional array), `inReplyTo` (optional array), `references` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **edit_draft**: Save an updated replacement before deleting the original draft — only provided fields change; existing keywords (flags/labels), attachments, and every body part of an untouched MIME type are preserved. If a body part cannot be retrieved for preservation, the edit is rejected before anything is written. Returns the replacement's new email ID. State checks reject concurrent changes; if saving succeeds but cleanup fails, the error includes the replacement ID. Inspect both drafts rather than automatically repeating the edit.
  - Parameters: `emailId` (required), `to`, `cc`, `bcc`, `from`, `subject`, `textBody`, `htmlBody`, `replyTo`, `attachments` (all optional)
- **send_draft**: Send an existing draft. If the post-send move-to-Sent/draft-keyword cleanup cannot be confirmed, the tool returns a warning with the message ID; do not resend it.
  - Parameters: `emailId` (required)
- **search_emails**: Search emails by content
  - Parameters: `query` (required), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `excludeDrafts` (optional, omit draft messages), `includeTrashSpam` (optional, default false)
  - Drafts are **included by default**. Set `excludeDrafts: true` to filter them out server-side.
  - Searches all mailboxes **except Trash and Spam by default**. Set `includeTrashSpam: true` to include Trash and Spam (for cleanup/verification flows, pass this or use `advanced_search` with an explicit Trash `mailboxId`).
- **get_recent_emails**: Get the most recent emails (inspired by JMAP-Samples top-ten). Results include `threadId` and `mailboxPaths`.
  - Parameters: `limit` (default: 10, max: 50), `mailboxName` (optional), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
  - When `mailboxName` is omitted, all mailboxes are searched **except Trash and Spam** unless `includeTrashSpam: true`. Pass a mailbox name (e.g. `'inbox'`, `'sent'`) to scope to one folder.
  - If the result is empty but matching messages exist only in Trash/Spam, a `notes` entry says how many were hidden.
- **search_emails_metadata**: Search emails by content, returning metadata only (Trash and Spam excluded by default)
  - Parameters: `query` (required), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
- **mark_email_read**: Mark an email as read or unread
  - Parameters: `emailId` (required), `read` (default: true)
- **pin_email**: Pin or unpin an email
  - Parameters: `emailId` (required), `pinned` (default: true)
- **archive_email**: Archive an email — moves it and marks it read in one atomic step
  - Parameters: `emailId` (required), `targetMailboxId` (required)
- **delete_email**: Delete an email (move to trash)
  - Parameters: `emailId` (required)
- **move_email**: Move an email to a different mailbox (replaces all mailboxes)
  - Parameters: `emailId` (required), `targetMailboxId` (required)
- **add_labels**: Add labels (mailboxes) to an email without removing existing ones
  - Parameters: `emailId` (required), `mailboxIds` (required array)
- **remove_labels**: Remove specific labels (mailboxes) from an email
  - Parameters: `emailId` (required), `mailboxIds` (required array)

### Advanced Email Features

- **get_email_attachments**: Get list of attachments for an email
  - Parameters: `emailId` (required)
- **download_attachment**: Download an email attachment. If savePath is provided, saves the file to disk and returns the file path and size. Otherwise returns a download URL.
  - Parameters: `emailId` (required), `attachmentId` (required), `savePath` (optional)
  - `savePath` may be absolute or relative. Relative paths (including a bare filename) resolve against the download directory, so an attachment lands there in one step. Absolute paths must fall within that directory; traversal or symlink escape outside it is rejected. To save directly into your own location, set `FASTMAIL_DOWNLOAD_DIR` to that root — confinement stays on, scoped to the directory you choose.
- **save_attachment_to_webdav**: Save an attachment directly to WebDAV cloud storage (Fastmail Files, Nextcloud, ...) without touching local disk
  - Parameters: `emailId` (required), `attachmentId` (required), `remotePath` (required, relative), `overwrite` (default false), `createParents` (default true)
  - The storage server and credentials come from `FASTMAIL_WEBDAV_*` env config; the tool only chooses the relative path beneath that base. Existing files are never replaced unless `overwrite: true`.
- **advanced_search**: Advanced email search with multiple criteria
  - Parameters: `query` (optional), `from` (optional), `to` (optional), `subject` (optional), `hasAttachment` (optional), `isUnread` (optional), `isPinned` (optional), `mailboxId` (optional), `requiredMailboxIds` (optional array — email must be in ALL of these), `excludeMailboxIds` (optional array — exclude emails in any of these), `after` (optional), `before` (optional), `limit` (default: 50, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
  - Unscoped searches exclude **Trash and Spam** by default; set `includeTrashSpam: true` to include them. Explicit mailbox scopes (`mailboxId`/`requiredMailboxIds`) are honored as given.
- **advanced_search_metadata**: Same filters as `advanced_search`, metadata-only results (no body content; Trash/Spam excluded by default for unscoped searches)
- **get_thread**: Get all emails in a conversation thread
  - Parameters: `threadId` (required), `includeDrafts` (optional, include in-progress drafts)
  - Draft messages are **excluded by default** (an in-progress reply is noise when reading a conversation). Set `includeDrafts: true` to include them. Drafts are identified by the `$draft` keyword, so the asymmetry with `search_emails` (which includes drafts by default) is deliberate: a search should still find everything you've written.
- **get_thread_metadata**: Get all emails in a thread, metadata only. Also accepts an email ID and resolves its parent thread.
  - Parameters: `threadId` (required), `includeDrafts` (optional, include in-progress drafts; excluded by default)

### Email Statistics & Analytics

- **get_mailbox_stats**: Get statistics for a mailbox (unread count, total emails, etc.)
  - Parameters: `mailboxId` (optional, defaults to all mailboxes)
- **get_account_summary**: Get overall account summary with statistics

### Bulk Operations

- **bulk_mark_read**: Mark multiple emails as read/unread
  - Parameters: `emailIds` (required array), `read` (default: true)
- **bulk_pin**: Pin or unpin multiple emails
  - Parameters: `emailIds` (required array), `pinned` (default: true)
- **bulk_move**: Move multiple emails to a mailbox
  - Parameters: `emailIds` (required array), `targetMailboxId` (required)
- **bulk_delete**: Delete multiple emails (move to trash)
  - Parameters: `emailIds` (required array)
- **bulk_add_labels**: Add labels to multiple emails simultaneously
  - Parameters: `emailIds` (required array), `mailboxIds` (required array)
- **bulk_remove_labels**: Remove labels from multiple emails simultaneously
  - Parameters: `emailIds` (required array), `mailboxIds` (required array)

### Contact Tools

- **list_contacts**: List all contacts
  - Parameters: `limit` (default: 50, max: 200)
- **get_contact**: Get a specific contact by ID
  - Parameters: `contactId` (required)
- **search_contacts**: Search contacts by name or email
  - Parameters: `query` (required), `limit` (default: 20, max: 100)
- **create_contact**: Create a new contact (requires read-write contacts scope on the API token)
  - Parameters: `name` `{given, surname, full}`, `emails` `[{address, label}]`, `phones` `[{number, label}]`, `addresses` `[{full, label}]` or separate `{street, locality, region, postcode, country, countryCode}`, `notes`, `company`, `birthday` (YYYY-MM-DD), `addressBookId` (all optional, but a name or one email is required)
- **update_contact**: Update an existing contact — each provided field **wholly replaces** the stored value (`emails: []` / `phones: []` / `addresses: []` removes them; `notes: ""` clears the note); unspecified fields are untouched
  - Parameters: `contactId` (required), same fields as create, `expectState` (optional JMAP state precondition)
- **delete_contact**: Permanently delete a contact (cannot be undone)
  - Parameters: `contactId` (required), `expectState` (optional)
- **list_address_books**: List all address books
- **list_contact_groups**: List contact groups and their members
  - Parameters: `limit` (default: 50, max: 200)
- **create_contact_group**: Create a contact group
  - Parameters: `name` (required), `memberUids` (optional; contact `uid` values, not ids), `addressBookId` (optional)
- **add_contact_to_group** / **remove_contact_from_group**: Change a group's members
  - Parameters: `groupId` (required), `contactUids` (required)

### Calendar Tools

- **list_calendars**: List all calendars
- **list_calendar_events**: List calendar events (core fields only — no participants for token efficiency)
  - Parameters: `calendarId` (optional), `startDate` (optional, ISO 8601), `endDate` (optional, ISO 8601), `limit` (default: 50, max: 500)
- **get_calendar_event**: Get a specific calendar event by ID. Returns organizer and participants when available.
  - Parameters: `eventId` (required)
- **create_calendar_event**: Create a new calendar event. Supports date-only (e.g. `2026-04-01`) for all-day events. DTEND is exclusive per RFC 5545 — a one-day event on April 1 needs `end: "2026-04-02"`. Optional `transparency` (`OPAQUE`/`TRANSPARENT`) sets the iCal TRANSP free/busy flag.
  - Parameters: `calendarId` (required), `title` (required), `description` (optional), `start` (required, ISO 8601 or date-only), `end` (required, ISO 8601 or date-only), `location` (optional), `transparency` (optional, `OPAQUE`/`TRANSPARENT`), `timeZone` (optional IANA name, e.g. `Europe/London`; tags local `start`/`end` with that TZID so the event keeps its wall-clock time across DST), `participants` (optional array of `{email, name?}`), `status` (`confirmed`/`tentative`/`cancelled`), `privacy` (`public`/`private`/`secret`), `alerts` (array of `{minutesBefore, type?}`), `recurrence` (`{frequency, interval?, count? or until?, byDay?, byMonth?, byMonthDay?}`)
- **update_calendar_event**: Patch an existing calendar event. Preserves all existing data (attendees, reminders, recurrence rules, etc.) not being changed. Omit a field to leave it unchanged; passing an empty or whitespace-only string for `title`, `description`, or `location` is rejected (it won't silently blank the property). To delete `description`, `location`, or `transparency`, list them in `clearFields`. Floating times (no Z/offset) preserve the original timezone. WARNING: providing `participants` replaces ALL existing attendee data; `participants: []` removes all attendees (and the now-orphaned ORGANIZER).
  - Parameters: `eventId` (required), `title`, `description`, `start`, `end`, `location`, `transparency` (`OPAQUE`/`TRANSPARENT`), `timeZone` (IANA name; applies to `start`/`end` passed in the same call), `participants` (array of `{email, name?}`), `clearFields` (array of `"description"`/`"location"`/`"transparency"` to delete), `confirmRecurring` (boolean)
- **delete_calendar_event**: Delete a calendar event by UID or exact object URL. If a UID matches events in multiple calendars the call is rejected as ambiguous; pass the exact URL to pick one. Deleting a recurring event removes the entire series and requires `confirmRecurring: true`.
  - Parameters: `eventId` (required)

#### Calendar known limitations

- **Recurring events**: Only "all events" modification is supported (master VEVENT). "This event only" or "this and future events" are not supported. Changing start/end on recurring events with exception overrides requires `confirmRecurring: true` — orphaned exceptions are pruned to prevent server errors. Deleting a recurring event also requires `confirmRecurring: true` because it removes the entire series.
- **Attendee parameters**: RSVP, ROLE, CUTYPE and other attendee parameters are parsed on read but not settable on create/update — only `email` and `name` are accepted.

### File Tools (WebDAV, read-only)

These tools read the storage configured with `FASTMAIL_WEBDAV_*` (see [WebDAV file storage](#webdav-file-storage-optional)). Paths are relative to the configured base URL (for Fastmail, the root of Files); `""` or `"/"` is the base itself, and surrounding slashes are ignored. All four are annotated read-only.

- **list_files**: List a folder: each entry's `name`, `path`, `type` (`file` or `directory`), `size`, `modified`, `etag` and `contentType`. Directories come first. At most 1,000 entries; `truncated` says whether there were more. Directories report no size or etag.
  - Parameters: `path` (optional, default the base)
- **stat_file**: Metadata for one file or folder.
  - Parameters: `path` (required)
- **read_file**: Read a file. Text is returned up to 1 MiB (longer files are cut and flagged `truncated`), decoded by byte-order mark, declared charset, UTF-8, then windows-1252. PNG, JPEG, GIF and WebP images up to 4 MiB are returned as MCP image content. PDFs are returned as their text (see [PDF text](#pdf-text)). Other binary files (archives, media, ...) return metadata and `binary file not shown`, and are not downloaded. Files of unknown type are sniffed.
  - Parameters: `path` (required)
- **find_files**: Find entries by name below a folder. The glob is matched case-insensitively against each entry's name, or against its path relative to the starting folder when the glob contains `/`. Supports `*`, `**`, `?`, `[abc]`, `[!abc]` and `{a,b}`. The walk (`PROPFIND Depth: 1`, breadth-first) is bounded by depth 8, 5,000 entries, 1,000 matches and 20 seconds; `truncated` and `truncatedBy` report any bound that cut it short.
  - Parameters: `glob` (required), `path` (optional, default the base)

#### PDF text

`read_file` recognises a PDF by its media type (`application/pdf`) or its `.pdf` extension, and returns its text, each page headed `--- page N of M ---`. The metadata says `kind: "pdf"`, the page count (`pages`), how many were read (`pagesRead`) and whether the text is `truncated`, with a `note` (repeated at the end of the text) saying where and why.

- Extraction uses [unpdf](https://github.com/unjs/unpdf) (pdf.js, pure JavaScript), in a worker thread with a memory limit, terminated at the time limit, so a large or hostile PDF cannot block or exhaust the server. One PDF is extracted at a time.
- It never touches the network: `fetch` is removed from the worker before pdf.js loads, and pdf.js is given no font, CMap or decoder URLs. Text in fonts that need external CMaps (some CJK documents) may therefore come out incomplete.
- A password-protected PDF, one with no text layer (a scan), a damaged one, a timeout or the memory limit return the usual metadata answer (`binary file not shown`) plus a one-line `reason`. There is no OCR.
- The worker's JavaScript heap is limited to 160 MB, and the PDF is held in memory while it is read. Under a container memory limit, leave room for both on top of the server itself, or lower `FASTMAIL_PDF_MAX_BYTES`.

| Setting | Default | |
|---|---|---|
| `FASTMAIL_PDF_MAX_BYTES` | 26214400 (25 MiB) | larger PDFs are not downloaded |
| `FASTMAIL_PDF_MAX_PAGES` | 200 | later pages are not read |
| `FASTMAIL_PDF_MAX_CHARS` | 200000 | the text is cut here |
| `FASTMAIL_PDF_TIMEOUT_MS` | 20000 | then the worker is terminated |

### Sieve Filter Tools (`sieve`)

Off unless `FASTMAIL_TOOLS` lists `sieve`. Only the three custom blocks are writable; Fastmail generates the rest from your settings. Pulled files go to `~/.cache/fastmail-mcp/sieve` (or `FASTMAIL_SIEVE_DIR`), readable only by you.

- **pull_sieve_filters**: Save every block to local files, replacing earlier copies
- **push_sieve_filters**: Replace custom blocks with the local files
  - Parameters: `blocks` (required; `custom-start`, `custom-middle`, `custom-end`)
- **list_sieve_rules**: Summarise the rules made in Fastmail settings
- **get_sieve_blocks**: Get every raw block
- **update_sieve_block**: Replace one custom block
  - Parameters: `block` (required; `sieveAtStart`, `sieveAtMiddle`, `sieveAtEnd`), `content` (required; empty clears it)
- **test_sieve_script**: Run a script against a test email without changing any filter
  - Parameters: `sieveScript` (default: the pulled files), `rawEmail` (optional)

The RFC for each Sieve capability is available as an MCP resource, `sieve-rfc://{capability}`.

### File Write Tools (WebDAV, `files-write`)

Off unless `FASTMAIL_TOOLS` lists `files-write` (together with `files`; see [Tool groups](#tool-groups-fastmail_tools)). They use the same `FASTMAIL_WEBDAV_*` storage, paths and [hidden paths](#hidden-paths) as the read tools. Every precondition is checked with a `PROPFIND` first; the matching WebDAV headers (`If-None-Match: *`, `If-Match`, `Overwrite: F`) are sent as well, but are never relied on alone, because servers do not all honour them (Fastmail Files ignores `If-None-Match` on `PUT`). Nothing is ever replaced or removed without the checks below, and **no request ever sends `DELETE`**.

- **write_file**: Write a file from text (`content`, stored as UTF-8) or bytes (`content_base64`); exactly one, at most `FASTMAIL_MAX_UPLOAD_BYTES` (default 8 MiB, decoded size). The parent folder must exist unless `create_parents` is true. An existing file is refused unless `overwrite` is true **and** `expected_etag` equals its current etag, as `stat_file` or `list_files` reported it (compared weakly); the file is checked again immediately before the `PUT`. Returns the path, the action (`created` or `overwritten`), the size, and the new etag and modification time.
  - Parameters: `path` (required), `content` or `content_base64`, `content_type` (default: from the extension), `create_parents`, `overwrite`, `expected_etag`
- **create_folder**: Create a folder (`MKCOL`). Refused if anything exists at the path; the parent must exist unless `create_parents` is true.
  - Parameters: `path` (required), `create_parents`
- **move_file**: Move or rename a file or folder (a folder with everything in it). Refused if the destination exists (checked first, then `Overwrite: F`), if it is the source or below it, or if it differs from the source only in case (names compare case-insensitively; go through a temporary name). The destination's parent must exist unless `create_parents` is true.
  - Parameters: `path` (required), `destination` (required), `create_parents`
- **delete_file**: Move a file or folder to the trash folder, `FASTMAIL_WEBDAV_TRASH_DIR` (default `Trash/fastmail-mcp`), under `<UTC timestamp>/<its path>`, for example `Trash/fastmail-mcp/2026-03-01T09-30-00.000Z/Documents/old.txt`. The result's `trashedTo` says where it went and `restore` how to move it back with `move_file`. With `expected_etag` (files only) it is refused if the file has changed, checked again just before the move. The trash folder itself, a folder containing it, and anything already in it cannot be deleted: nothing is deleted permanently through this server, and nothing prunes the trash; empty it in the storage's own interface.
  - Parameters: `path` (required), `expected_etag`

| Tool | `readOnlyHint` | `destructiveHint` | `idempotentHint` |
|---|---|---|---|
| `write_file` | false | true (it can replace a file) | true |
| `create_folder` | false | false | true |
| `move_file` | false | false | true |
| `delete_file` | false | true | true |

Each is idempotent because it refuses rather than repeats: a second identical call finds the file it created, the etag it changed, or the source it moved away. `write_file` with `overwrite: true` and `delete_file` also take `confirm` under `FASTMAIL_REQUIRE_CONFIRM`.

| Setting | Default | |
|---|---|---|
| `FASTMAIL_MAX_UPLOAD_BYTES` | 8388608 (8 MiB) | largest file `write_file` accepts; also sizes the HTTP body cap |
| `FASTMAIL_WEBDAV_TRASH_DIR` | `Trash/fastmail-mcp` | relative to the base; must not be the base or inside a hidden path |

### Identity & Testing Tools

- **list_identities**: List sending identities (email addresses that can be used for sending)
- **check_function_availability**: Check which functions are available based on account permissions (includes the server `version` and setup guidance). Calendar tools run over CalDAV, so calendar is reported available when CalDAV credentials are configured, regardless of the JMAP calendar capability.
- **test_bulk_operations**: Opt-in developer/testing tool, hidden from `tools/list` and availability unless `FASTMAIL_ENABLE_TEST_TOOLS=1` (or `true`/`yes`/`on`). Safely tests bulk operations with dry-run mode.
  - Parameters: `dryRun` (default: true), `limit` (default: 3)

## API Information

This server uses the JMAP (JSON Meta Application Protocol) API provided by Fastmail. JMAP is a modern, efficient alternative to IMAP for email access.

### Inspired by Fastmail JMAP-Samples

Many features in this MCP server are inspired by the official [Fastmail JMAP-Samples](https://github.com/fastmail/JMAP-Samples) repository, including:
- Recent emails retrieval (based on top-ten example)
- Email management operations
- Efficient chained JMAP method calls

### Authentication
The server uses bearer token authentication with Fastmail's API. API tokens provide secure access without exposing your main account password.

### Rate Limits
Fastmail applies rate limits to API requests. JMAP requests use a bounded timeout and retry HTTP 429 responses with a capped `Retry-After` delay; excessive requests may still be throttled.

## CalDAV Calendar Support

Fastmail does not currently expose calendar access via JMAP API tokens — the `urn:ietf:params:jmap:calendars` scope is not available because the JMAP Calendars specification is still an IETF Internet-Draft ([draft-ietf-jmap-calendars](https://datatracker.ietf.org/doc/draft-ietf-jmap-calendars/)). Fastmail has stated they will add JMAP calendar support once the spec becomes an RFC, but there is no public timeline.

However, Fastmail fully supports **CalDAV** for calendar access via `caldav.fastmail.com`. All calendar tools use CalDAV directly.

### Setup

1. Create an app-specific password on Fastmail:
   - Go to **Settings → Privacy & Security → Manage app passwords**
   - Create a new app password (you can name it "CalDAV MCP" or similar)

2. Set the following environment variables:
   ```bash
   export FASTMAIL_CALDAV_USERNAME="your-email@fastmail.com"
   export FASTMAIL_CALDAV_PASSWORD="your-app-specific-password"
   # Optional: display name for ORGANIZER when creating events with participants
   export FASTMAIL_CALDAV_DISPLAY_NAME="Your Name"
   ```

When these variables are set, all calendar tools are available. When they are not set, calendar tools will return an error with setup instructions.

### WebDAV file storage (optional)

`save_attachment_to_webdav` saves attachments straight to cloud storage. Configure the target (never supplied by tools at runtime — this is deliberate, so a misbehaving caller cannot redirect uploads):

```bash
# Fastmail Files:
export FASTMAIL_WEBDAV_URL="https://myfiles.fastmail.com/"
export FASTMAIL_WEBDAV_USERNAME="your-email@fastmail.com"
export FASTMAIL_WEBDAV_PASSWORD="app-password-with-files-scope"

# ...or any WebDAV server, e.g. Nextcloud:
# export FASTMAIL_WEBDAV_URL="https://cloud.example.com/remote.php/dav/files/USERNAME/"
```

The URL must be HTTPS. Note: Fastmail Files ignores the WebDAV `If-None-Match` precondition, so the tool performs an explicit existence check before non-overwrite uploads.

The same settings serve the read-only [file tools](#file-tools-webdav-read-only) and the opt-in [write tools](#file-write-tools-webdav-files-write).

#### Hidden paths

`FASTMAIL_WEBDAV_HIDDEN_PATHS` is a comma-separated list of paths, relative to the base, that no WebDAV operation may touch, for example a folder another tool manages:

```bash
export FASTMAIL_WEBDAV_HIDDEN_PATHS="Notes,Archive/Private"
```

- **Listings** omit hidden entries, and `find_files` never walks into them.
- **Direct access** to a hidden path, or anything below it, fails with `This path is not available through this connector.` before any request is sent, whatever the tool (`save_attachment_to_webdav` included) and whether or not the path exists. No tool shows content, size or existence below it.
- **Matching** is on normalised segments: percent-decoded (repeatedly), Unicode NFC, case-folded, and trimmed of surrounding whitespace and trailing dots, because a server may treat such variants as one name (Fastmail Files is case-insensitive). So `notes`, `NOTES/`, `./Notes` and `%4Eotes` are all hidden by `Notes`.
- **Writes** follow the same rule for every path they take: a write tool's path, a move's destination, the parents it would create, and the trash destination. A move (and so a delete) is also refused when a hidden path lies *below* its source or its destination, since it would carry hidden content out, or move content into a hidden path: with `Archive/Private` hidden, `Archive` can be neither moved nor deleted, nor be a move's destination.
- **Lookalikes are not hidden.** A name spelled with, say, a Cyrillic or full-width letter is a different name to the server, so it is not covered.
- The rule is enforced in the WebDAV client's single path resolver, not in each tool. It keeps this server out of a folder; it does not narrow the credential, which can still reach it.

### Masked email authoring and sending

Draft authoring and sending accept an explicit `from` address that matches a
sending identity (including wildcard identities), or an owned Fastmail Masked
Email address in the `enabled` or `disabled` state. `enabled` masks receive mail
normally; `disabled` masks still allow outgoing mail while incoming mail is
routed to Trash. `pending` and `deleted` masks are rejected. Mask ownership and
state are verified with [Fastmail's Masked Email API](https://www.fastmail.com/dev/#masked-email-api)
on the mail account for every authoring or send operation, even when a matching
or wildcard sending identity already exists; received-message headers alone are
not proof of ownership. If this API is unavailable, errors, or the token lacks
the Masked Email scope, an existing matching sending identity is still accepted;
a sender that is not a verified identity is rejected. Malformed ownership
responses fail closed.

`create_draft`, `edit_draft`, and `reply_email` with `send=false` do not create
sending identities. Editing a reply draft preserves its `In-Reply-To` and
`References` headers, including when the subject changes.

On an explicit send (`send_email`, `send_draft`, or `reply_email` with `send=true`,
which is the default), an owned mask without a matching identity first gets a
persistent sending identity through standard JMAP `Identity/set`. This identity
uses the masked address and an empty display name; it does not copy the primary
identity's name, reply-to address, Bcc, or signatures. Later sends reuse it
through `Identity/get` after rechecking the current mask state, so a mask that
has since become `deleted` or `pending` is rejected before writing mail. The
server must permit identity creation: a denial or missing returned identity ID
stops before mail creation or submission. If a later send step fails, the newly
created identity may remain for reuse. No mask is created, enabled, disabled, or
deleted by these tools.

### Email attachments on send

`send_email`, `create_draft`, `edit_draft`, and `reply_email` accept an `attachments` array. Each entry uses exactly one source:

- `{ "localPath": "report.pdf" }` — a file inside `FASTMAIL_DOWNLOAD_DIR` (same confinement as downloads)
- `{ "emailId": "...", "attachmentId": "..." }` — re-attach from an existing email (zero-copy: no bytes are transferred)
- `{ "blobId": "...", "name": "...", "type": "..." }` — an already-uploaded JMAP blob

Uploads respect the server's `maxSizeUpload` (~50 MB on Fastmail). Editing a draft preserves its existing attachments.

### Identity signatures

Automatic signatures are disabled by default. To enable them, set `FASTMAIL_AUTO_SIGNATURE`
to `1`, `true`, `yes`, or `on` in the server's environment (Claude Desktop extension users
can toggle **Automatic Email Signatures** in the extension settings).

The descriptions of `send_email`, `reply_email`, `create_draft`, and `edit_draft` explicitly
state whether automatic signatures are enabled or disabled. When enabled, the server adds a
signature only if the resolved sending JMAP identity (RFC 8621 §6.1) has a nonblank signature
configured for that body part's format.

An exact identity match for `from` takes priority over a wildcard such as `*@example.com`,
even when the exact identity has no signature.

- Each body part is signed with its matching signature: `textBody` gets `textSignature`,
  `htmlBody` gets `htmlSignature`. A part you did not supply is never created, so a plain-text
  message stays plain text. Blank or whitespace-only `htmlBody` values are preserved.
- In a full HTML document, the signature goes before the closing `</body>` tag, or before
  `</html>` if there is no closing `</body>`.
- For common quoted replies (lines starting with `>`, an `On ... wrote:`
  attribution, or an HTML `<blockquote>`), the server tries to place the signature above
  the quote. Other quote formats may go unrecognized.
- Identities with no signature configured are left alone. Fastmail stores placeholders (`"\n"`,
  `<div><br></div>`) for these, and appending them would add nothing but whitespace.
- Replaying a simple body with the same signature at the insertion point avoids a duplicate.
  Edited signatures or complex formatting may still result in duplicates.
- With automatic signatures enabled, changing the `from` address in `edit_draft` (including
  switching to a Masked Email address) requires explicitly replacing every existing body
  format. If any is omitted, the edit fails before any writes. Remove the old signature from
  both `textBody` and `htmlBody` when supplying them. The server does not strip it.
- If the address stays the same, `edit_draft` signs only the parts you replace and preserves
  omitted parts. With automatic signatures disabled, omitted parts are preserved even when
  the address changes.
- `send_draft` does not sign — it submits an already-composed draft as-is.

To change what is appended, edit the signature on the identity in Fastmail
(Settings → Identities); this server does not define signatures of its own.

### Contacts write scope

`create_contact` / `update_contact` / `delete_contact` need the API token to have **read-write** contacts scope (Settings → Privacy & Security → API tokens). Read-only tokens keep the three read tools working and fail writes with a `forbidden` error.

## Development

### Project Structure
```
src/
├── index.ts               # Main MCP server implementation
├── auth.ts                # Authentication handling
├── jmap-client.ts         # JMAP client wrapper
├── contacts-calendar.ts   # Contacts extensions (JMAP)
├── caldav-client.ts       # CalDAV calendar client (the calendar path — JMAP calendars are not available)
├── webdav-files-client.ts # WebDAV file storage client (uploads, the file tools and the write tools)
├── webdav-paths.ts        # Hidden-path matching (FASTMAIL_WEBDAV_HIDDEN_PATHS)
├── file-content.ts        # File classification, charset decoding, globs
├── pdf-text.ts            # PDF text for read_file: limits, timeout, formatting
├── pdf-worker.ts          # The worker thread that runs pdf.js (unpdf)
├── http-server.ts         # Streamable HTTP transport (FASTMAIL_HTTP_ADDR)
├── http-auth.ts           # Bearer-token verification for HTTP mode
├── config.ts              # Startup configuration checks
├── tools/                 # Tool definitions and handlers, one module per tool group
├── url-validation.ts      # Base-URL allowlist / HTTPS validation
├── coerce.ts              # Input coercion helpers
├── signature.ts           # Identity signature application (textSignature / htmlSignature)
└── *.test.ts              # Unit tests (colocated)
```

### Building
```bash
npm run build
```

### Development Mode
```bash
npm run dev
```

## License

MIT

## Contributing

Contributions are welcome! Please ensure that:
1. Code follows the existing style
2. All functions are properly typed
3. Error handling is implemented
4. Documentation is updated for new features

## Troubleshooting

### Common Issues

1. **Authentication Errors**: Ensure your API token is valid and has the necessary permissions
2. **Missing Dependencies**: Run `npm install` to ensure all dependencies are installed  
3. **Build Errors**: Check that TypeScript compilation completes without errors using `npm run build`
4. **Calendar/Contacts "Forbidden" Errors**: Use `check_function_availability` to see setup guidance

### Email Tools Failing with Serialization Errors?

If `get_email`, `list_emails`, `search_emails`, or `advanced_search` fail with "content serialization" or "Cannot read properties of undefined" errors, upgrade to v1.7.1 or later (any current release includes the fix). This was caused by incomplete JMAP response validation that surfaced after the MCP SDK v1.x upgrade added stricter result checking.

### Calendar Not Working?

Calendar tools run over CalDAV, not JMAP. If they return "CalDAV not configured", set `FASTMAIL_CALDAV_USERNAME` and `FASTMAIL_CALDAV_PASSWORD` (see [CalDAV Calendar Support](#caldav-calendar-support)).

### Contacts Not Working?

If contacts functions return "Forbidden" errors:

1. **API Token Scope**: writes (`create_contact`/`update_contact`/`delete_contact`) need read-write contacts scope (see [Contacts write scope](#contacts-write-scope))
2. **Account Plan**: the contacts API may require certain Fastmail plans

`Contact not found` / `Calendar event not found` errors mean the ID is stale — re-list and retry.

**Solution**: Run `check_function_availability` for step-by-step setup guidance.

### Testing Your Setup

Use the built-in testing tools:
- **check_function_availability**: See what's available and get setup help
- **test_bulk_operations**: Opt-in (`FASTMAIL_ENABLE_TEST_TOOLS=1`) safe dry-run bulk operation test

For more detailed error information, check the console output when running the server.

## Privacy & Security

- API tokens are stored encrypted by Claude Desktop when installed via the MCPB and are never logged by this server.
- Error messages are scrubbed of credentials before they reach the MCP client: `Bearer`/`Basic` auth headers, Fastmail `fmu…` token shapes, and the exact configured secrets (API token, CalDAV/WebDAV passwords and usernames) are replaced with `[REDACTED]`. Server-provided error descriptions are passed through so failures stay diagnosable and may echo values from the request or response.
- Tool responses may include your email metadata/content by design (e.g., listing emails) but internal identifiers and credentials are not disclosed beyond what Fastmail returns for the requested data.
- In stdio mode, the server's own log output is limited to static startup messages. In HTTP mode it also writes one JSON line per request (method, path, status, duration) and one per refused token (with the reason, never the token or the email).
- In HTTP mode every `/mcp` request is checked against your OIDC provider, client id and email allowlist; see [HTTP mode](#http-mode-streamable-http).

### Prompt-injection safety

Email, calendar, and contact content returned by this server is untrusted input. An
assistant that reads a malicious message could be induced to call tools that send mail,
delete data, or overwrite files. Defenses in this server:

- **Tool annotations**: every tool declares MCP `annotations` (`readOnlyHint`,
  `destructiveHint`, `idempotentHint`, `openWorldHint`) so clients that honor them can
  gate or confirm risky calls.
- **Opt-in confirmation gate**: set `FASTMAIL_REQUIRE_CONFIRM` to `1`, `true`, `yes`, or
  `on` (MCPB users: toggle **Require Confirmation**). When enabled, the following tools
  require `confirm: true`; missing, false, or ambiguous values are rejected with
  `InvalidParams` before any network call:
  - `send_email`, `send_draft`, and `reply_email` when it sends (`send: false` draft
    saves do not require it)
  - `delete_email`, `bulk_delete`, `delete_contact`, `delete_calendar_event`
  - `test_bulk_operations` when `dryRun: false`
  - `save_attachment_to_webdav` and `write_file` when `overwrite: true`
  - `delete_file` (which moves to the trash folder)
  - `download_attachment` when `savePath` names an existing entry in the download directory
  - Deleting a recurring calendar event still also requires `confirmRecurring: true`.
- **Metadata-only reads**: `list_emails_metadata`, `get_email_metadata`,
  `search_emails_metadata`, `advanced_search_metadata`, and `get_thread_metadata` return
  headers without bodies/previews when the workflow does not need content.
- **Leaner email responses**: `get_email` returns text by default (HTML only with
  `includeHtml: true` or when no usable text body exists); search/list tools exclude
  Trash and Spam by default (`includeTrashSpam: true` to opt in) and report hidden
  Trash/Spam matches in `notes` when an unscoped search would otherwise be empty;
  previews strip invisible Fastmail padding characters and collapse/trim whitespace;
  null fields and internal `$x-*` keywords are omitted; results include
  `mailboxIds`/`mailboxPaths`. Unknown tool parameters are rejected.
- **Confinement**: local attachment reads/writes stay inside `FASTMAIL_DOWNLOAD_DIR`;
  WebDAV paths are relative under the configured base URL, and
  `FASTMAIL_WEBDAV_HIDDEN_PATHS` keeps chosen folders out of reach; credentials never
  travel to unconfigured hosts or through redirects. The file write tools are opt-in,
  replace a file only against a matching etag, and delete only by moving into a trash
  folder. PDFs are parsed in a worker with no network and no credentials in its environment.
- **Least exposure**: `FASTMAIL_TOOLS` exposes only the tool groups a deployment needs.
- **Recommendation**: use a least-privilege Fastmail API token, enable
  `FASTMAIL_REQUIRE_CONFIRM`, and keep your MCP client's approval prompts enabled for
  destructive tools.
