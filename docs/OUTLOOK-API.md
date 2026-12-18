# Outlook REST v2.0 — verified request shapes

Everything here was executed live against a real Microsoft 365 mailbox on
**2026-09-20** and returned the status shown. Nothing is inferred from
documentation. No credential, cookie or token is recorded in this file.

Base: `https://outlook.office.com/api/v2.0`

---

## How auth actually works

The signed-in Outlook Web tab lives on **`outlook.cloud.microsoft`** (the new
Outlook Web domain), but the `Authorization: Bearer` header it sends carries a
token whose claims are:

| claim | value |
| --- | --- |
| `aud` | `https://outlook.office.com` |
| `appid` | `9199bf20-a13f-4107-85dc-02114787ef48` ("One Outlook Web") |
| `iss` | `https://sts.windows.net/<tenant>/` |
| lifetime | `exp - iat` ≈ **25 hours** |

`scp` includes `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`,
`Contacts.ReadWrite`, `Tasks.ReadWrite`, `MailboxSettings.ReadWrite`,
`People.Read`, `User.Read.All`.

**That token authenticates plain server-side requests** to
`outlook.office.com/api/v2.0` — no browser, no bridge, no tab. This is what
makes the repo a *bootstrap* archetype rather than a full-bridge one: the
browser is needed only to mint, never to call.

There is no refresh grant we can drive (the token comes from MSAL's hidden
iframe against `login.microsoftonline.com`), so "refresh" means "capture
again".

### Token capture

`captureRequestHeader` on `authorization@outlook.cloud.microsoft` — or on
`outlook.office.com` with `OUTLOOK_WEB_HOST`, for tenants still on the legacy
host. Only that one host is declared: the bridge opens a relay tab for every
declared domain without one, and a signed-in `outlook.office.com` tab redirects
to `outlook.cloud.microsoft`, so declaring both opened a new tab per capture. Capture resolves on the **next** matching request, so the tab must
make one inside the window — a reload guarantees it.

---

## Field casing

**PascalCase.** This is the Outlook REST API, not Microsoft Graph:
`ReceivedDateTime`, `IsRead`, `BodyPreview`, `DisplayName`. A camelCase Graph
snippet returns nothing useful and does *not* error.

---

## Verified endpoints

All returned **200**:

| path | notes |
| --- | --- |
| `/me` | `Id, EmailAddress, DisplayName, Alias, MailboxGuid` |
| `/me/mailfolders` | `Id, DisplayName, ParentFolderId, ChildFolderCount, UnreadItemCount, TotalItemCount, SizeInBytes, IsHidden` |
| `/me/mailfolders/{wellKnown}` | `inbox, drafts, sentitems, deleteditems, archive, junkemail, outbox, clutter` — all eight present |
| `/me/mailfolders/{id}/messages` | folder-scoped listing. Folder-scoped `$search` was verified read-only on one Microsoft 365 tenant in December 2026 with distinct results for Inbox and Sent Items. |
| `/me/messages/{id}` (PATCH, on a draft) | draft edit, verified live 2026-11-10: the PATCH answers with the whole updated message; a `Text` body comes back as sent, an `HTML` body wrapped in `<html><head>…<body>`; `ToRecipients: []` clears the list; sent and received mail reads `IsDraft: false` |
| `/me/messages/{id}/send` (POST, no body) | send an existing draft, verified live 2026-11-10: answers 202 and delivers in the background. Straight after the 202 the draft is still readable with `IsDraft: true` (the mail arrives regardless); about 1.5 s later its id 404s and the sent copy is in Sent Items under a new id. So a read-back must wait, and must never conclude "not sent" |
| `/me/mailfolders/{id}/childfolders` (POST), `/me/mailfolders/{id}` (PATCH, DELETE), `/me/mailfolders/{id}/move` (POST `DestinationId`) | folder create, rename, delete and move, verified live 2026-11-10. `msgfolderroot` names the top level; a duplicate name answers 409 `ErrorFolderExists`; a malformed id 400 `ErrorInvalidIdMalformed`; a move keeps the folder's `Id`; a DELETE removes the folder outright (a re-read 404s and nothing lands in Deleted Items), and for a big folder it keeps emptying it on the server at about 75 messages a second after the request (13,370 took ~3 min, 63,466 ~14 min), well past the 60 s client timeout; a PATCH on a distinguished folder by id answers 400, and a DELETE on one answers 400 `ErrorDeleteDistinguishedFolder` (RSS Feeds is one, though it has no well-known name here). A folder's `TotalItemCount` excludes its subfolders, and `childfolders` omits hidden subfolders that `ChildFolderCount` still counts (Conversation History: count 1, listing empty) |
| `/me/messages` | mailbox-wide listing and search |
| `/me/messages/{id}` | single message, includes `Body` |
| `/me/messages/{id}/attachments` | `Id, Name, ContentType, Size` (+ `ContentBytes` unless `$select`ed out) |
| `/me/calendars` | calendar list |
| `/me/events` | does **not** expand recurring series |
| `/me/calendarview?startDateTime=&endDateTime=` | **does** expand recurrences — use this for "what's on my schedule" |
| `/me/contacts` | saved address book |
| `/me/people` | relevance-ranked, drawn from mail traffic |
| `/me/tasks` | Outlook tasks |
| `/me/MailboxSettings` | time zone, working hours, auto-replies (PATCH of the whole `AutomaticRepliesSetting` verified 2026-11-09 with unchanged values) |
| `/me/MailFolders/inbox/MessageRules` | inbox rules: `Id, DisplayName, Sequence, IsEnabled, HasError, IsReadOnly, Conditions, Actions` (GET, POST, PATCH and DELETE verified 2026-11-09; the path is case-insensitive; a PATCH of `Actions` replaces the whole group; `MoveToFolder` accepts an id resolved from a well-known name) |

Query options verified: `$top`, `$skip`, `$select`, `$filter`, `$orderby`,
`$search`, `$count`.

**`$search` cannot be combined with `$filter`** — and in practice not with
`$orderby` either, so the client omits both when searching.

Paging: `@odata.nextLink` is an **absolute URL** on the same origin.

### `$search` in `outlook_search_messages` (composed queries NOT yet exercised live)

Only a plain quoted phrase in `$search`, mailbox-wide and per folder, was run
live. The rest is from Microsoft's documentation, or assumed:

| behaviour | source |
| --- | --- |
| `$search` rejects `$filter` and `$orderby`; results come by date sent; at most 250; `from:`, `to:`, `cc:`, `bcc:`, `subject:`, `body:`, `participants:`, `sender:`, `attachment:`, `category:`, `has:`, `received:MM/DD/YYYY` | archived Outlook REST v2.0 reference |
| `$filter` covers `From`, `ReceivedDateTime`, `HasAttachments` and `IsRead`, and has no `contains` / `startswith` | archived Outlook REST v2.0 reference |
| `hasattachment:`, `importance:`, `kind:`, `recipients:`, `sent:`, `size:` | Microsoft Graph's `$search` page; assumed to hold here |
| `AND` / `OR` / `NOT`, parentheses, `received>=YYYY-MM-DD`, ranges `a..b`, no space after the colon | Microsoft's KQL reference; assumed to hold here (the v2.0 reference calls the syntax AQS) |
| a phrase inside `$search="…"` written `\"…\"` | community answers for Graph; assumed |
| `$skip` with `$search` | reported as refused on Graph, so it is never sent; `@odata.nextLink` is followed instead |
| `$filter` on `From` and dates across the whole mailbox (`/me/messages`) | each verified or used per folder; the combination is assumed |

No relevance order is documented for this API. How Outlook places a day's
boundary in `received>=` is not either, so the tool asks for a day more on each
side and applies the exact window to each hit's `ReceivedDateTime`.

### `Prefer` headers

Both verified live:

- `outlook.body-content-type="text"` — **measured 7,299 bytes HTML → 775 bytes
  text on one real message (9.4×)**; across a 5-message collection 37,638 →
  12,828. Also normalises a collection that otherwise mixes `HTML` and `Text`.
- `outlook.timezone="Eastern Standard Time"` — `Start.TimeZone` comes back as
  the requested zone. Takes **Windows** zone names, not IANA
  (`America/New_York` is rejected).

Multiple values combine in one comma-separated header; confirmed working.

**Not verified here:** how `calendarview` reads a `startDateTime`/`endDateTime`
with no offset. Microsoft documents it as UTC for Graph, whatever `Prefer`
says. Send `Z` or an offset to avoid the question; `outlook_list_events` does
for bare days, and passes a value that has a time through as given.

**Not verified here either:** that all-day events print as midnights in whatever
zone `Prefer` asks for.

---

## Scheduling assistant (read-only POSTs)

Verified live **2026-10-08**, both **200**. They are POSTs but change
nothing, so the client sends them through `post`, not `write`.

### `POST /me/findmeetingtimes`

```json
{
  "Attendees": [{ "Type": "Required", "EmailAddress": { "Address": "a@x" } }],
  "TimeConstraint": {
    "ActivityDomain": "Work",
    "Timeslots": [{
      "Start": { "DateTime": "2026-10-12T09:00:00", "TimeZone": "Eastern Standard Time" },
      "End":   { "DateTime": "2026-10-13T17:00:00", "TimeZone": "Eastern Standard Time" }
    }]
  },
  "MeetingDuration": "PT45M",
  "MaxCandidates": 3,
  "ReturnSuggestionReasons": true
}
```

Returns `EmptySuggestionsReason` plus `MeetingTimeSuggestions[]`, each with
`Confidence`, `OrganizerAvailability`, `SuggestionReason`,
`MeetingTimeSlot.{Start,End}` and `AttendeeAvailability[]`
(`{Availability, Attendee.EmailAddress.Address}`).

- **Slots come back in UTC** regardless of the request's `TimeZone` unless
  `Prefer: outlook.timezone="…"` is sent. With it they are in that zone.
- Listing the signed-in user as an attendee returns an **empty**
  `AttendeeAvailability`: they are the organizer, and appear only as
  `OrganizerAvailability`.
- `PT30M` and `PT45M` both accepted.

### `POST /me/calendar/getschedule`

```json
{
  "Schedules": ["a@x"],
  "StartTime": { "DateTime": "2026-10-12T09:00:00", "TimeZone": "Eastern Standard Time" },
  "EndTime":   { "DateTime": "2026-10-12T17:00:00", "TimeZone": "Eastern Standard Time" },
  "AvailabilityViewInterval": 30
}
```

Returns `value[]` of `{ScheduleId, AvailabilityView, ScheduleItems[]}`, with
items carrying `Status, Subject, Location, IsMeeting, IsRecurring, IsPrivate,
Start, End`. `AvailabilityView` is one digit per interval (`0` free,
`2` busy). The same `Prefer` timezone rule applies.

An address that does not resolve still returns 200, as an entry with
`Error: {Message: "MailRecipientNotFoundException…", ResponseCode: "5009"}`
and no items. That must not be reported as "free".

---

## Writes

Each route was confirmed to exist and be authorised by POSTing a deliberately
invalid body and receiving **400**, not 401/403/404:

| route | error on invalid body |
| --- | --- |
| `POST /me/sendmail` | `RequestBodyRead` |
| `POST /me/messages` | `UnableToDeserializePostBody` |
| `POST /me/events` | `UnableToDeserializePostBody` |
| `POST /me/contacts` | `UnableToDeserializePostBody` |

**No mail write was executed during the build** — no mail was sent and no
message was mutated (calendar exceptions below). The payload shapes the client sends are therefore
*shapes*, not round-tripped captures, and every mutating tool asks for
confirmation first — a prompt where the client supports one, otherwise a
preview plus a single-use confirmToken (`MCP_CONFIRM_MODE`).

`outlook_mark_read` verifies by re-reading `IsRead` — the field the write
actually requested — rather than trusting the status code, and reports a
warning when the value did not move.

Note `POST /me/messages/{id}/move` assigns the message a **new `Id`**; the old
one stops resolving.

### Attachments on outgoing mail (send path executed live 2026-12-01)

Added for `attachments` on send/draft/reply. On 2026-12-01
`scripts/manual-send-attachment.mjs --send` sent a mail to the signed-in user
with a 36-byte text file (the single `POST …/attachments` route) and a 4 MiB
file (the upload-session route); it arrived with both files intact. Which API
version answered `createUploadSession` (v2.0, or the beta retry) was not
logged. The remove, reply and no-Sent-Items rows below are still covered by
mocked tests only.

| step | request |
| --- | --- |
| small file (< 3 MiB) | `POST /me/messages/{draftId}/attachments` with `{"@odata.type":"#Microsoft.OutlookServices.FileAttachment","Name","ContentType","ContentBytes"}` |
| large file | `POST /me/messages/{draftId}/attachments/createUploadSession` with `{"AttachmentItem":{"AttachmentType":"File","Name","Size"}}` → `UploadUrl`; documented for Graph v1.0 and Outlook REST **beta**, not v2.0, so the client tries v2.0 and on 400/404/405 retries on `/api/beta` |
| upload ranges | `PUT {UploadUrl}` (no Authorization header: the URL carries `authtoken=`), `Content-Range: bytes a-b/total`, ranges of 3.125 MiB (a multiple of 320 KiB); 200 until the last, 201 on it |
| check | `GET /me/messages/{draftId}/attachments?$select=Id,Name,Size,ContentType` must show every file before the send |
| send | `POST /me/messages/{draftId}/send` (as verified above) |
| remove | `DELETE /me/messages/{draftId}/attachments/{attachmentId}` |
| no Sent Items copy | the draft carries `SingleValueExtendedProperties: [{"PropertyId":"Boolean 0x0E01","Value":"true"}]` (PidTagDeleteAfterSubmit) |

Still open: whether the final PUT's `Location` names the attachment (the id is
optional in the result), and whether PidTagDeleteAfterSubmit is honoured on
`/send`. The upload-session URL was accepted by the client's host check, so it
is on an Outlook host.

### Attached Outlook items (not yet exercised live)

An `ItemAttachment` (a forwarded email, event or contact) has no
`ContentBytes`. `outlook_export_messages` (with `attachments: true`) and
`outlook_get_attachment` read it as follows; mocked tests only so far.

| step | request |
| --- | --- |
| raw item | `GET …/attachments/{id}/$value` (`Accept: */*`, body capped at 50 MB) → MIME for an email (saved `.eml`), iCalendar for an event (`.ics`), vCard for a contact (`.vcf`). Documented for Graph v1.0 and Outlook REST **beta**, not v2.0, so the client tries v2.0 and on 400/404/405 retries on `/api/beta`. The format is taken from the Content-Type, or from the first bytes when it is generic |
| fallback | `GET …/attachments/{id}?$expand=Microsoft.OutlookServices.ItemAttachment/Item` → the item's JSON, saved as `.json` |

Still open: which API version answers `/$value`, and whether its bytes match
an email saved by hand from Outlook (same sha256).

### Teams meetings (executed live 2026-10-08)

Unlike the routes above, these were **round-tripped**, on two test events with
no attendees (so no invitations went out), and both were deleted afterwards:

- `POST /me/events` with `"IsOnlineMeeting": true, "OnlineMeetingProvider":
  "TeamsForBusiness"` returns the created event with `OnlineMeeting.JoinUrl`
  already populated, and Outlook sets `Location` to "Microsoft Teams Meeting".
- `PATCH /me/events/{id}` with the same two fields adds a Teams meeting to an
  existing event. The re-read shows the join link.
- `PATCH` with `Subject` and `Start`/`End` (as `DateTimeTimeZone`) persisted
  as sent.
- `DELETE /me/events/{id}` removed the event.

The Teams link is at **`OnlineMeeting.JoinUrl`**. The older `OnlineMeetingUrl`
is `""` on every Teams meeting read (73 of 73 over two weeks). An event with
no online meeting has `OnlineMeeting: {}`, `IsOnlineMeeting: false` and
`OnlineMeetingProvider: "Unknown"`. `$select=OnlineMeeting` works.

`IsOrganizer: false` marks a meeting someone else organizes. An attendee's
PATCH would change only their own copy, so `outlook_update_event` refuses it.

### Recurring series (NOT yet exercised live)

`outlook_create_event` / `outlook_update_event` send `Recurrence` as Outlook
REST v2.0's `PatternedRecurrence` — Graph's recurrence object in PascalCase,
enum values included:

```json
"Recurrence": {
  "Pattern": { "Type": "Weekly", "Interval": 2, "DaysOfWeek": ["Thursday"], "FirstDayOfWeek": "Sunday" },
  "Range": { "Type": "NoEnd", "StartDate": "2026-12-10", "RecurrenceTimeZone": "Eastern Standard Time" }
}
```

`Pattern.Type` is `Daily`, `Weekly`, `AbsoluteMonthly`, `RelativeMonthly`,
`AbsoluteYearly` or `RelativeYearly` (+ `DayOfMonth`, `Month` 1-12, `Index`
`First`…`Last` as each needs); `Range.Type` is `NoEnd`, `EndDate` (+
`EndDate`) or `Numbered` (+ `NumberOfOccurrences`). A stored series master is
read back with unused fields zero-filled and `EndDate: "0001-01-01"` on a
`NoEnd` range. Shapes are from the documented API and mock tests only; the
first live create should confirm them.

### Event settings (NOT yet exercised live)

`outlook_create_event` / `outlook_update_event` send these Event properties,
all listed as writable in the archived Outlook REST v2.0 resource reference
(PascalCase keys and enum values):

| tool input | REST property | values |
| --- | --- | --- |
| `showAs` | `ShowAs` (FreeBusyStatus) | `Free`, `WorkingElsewhere`, `Tentative`, `Busy`, `Oof` |
| `isReminderOn` | `IsReminderOn` | boolean |
| `reminderMinutesBeforeStart` | `ReminderMinutesBeforeStart` | Int32, 0–40320; sent with `IsReminderOn: true` |
| `isAllDay` | `IsAllDay` | boolean; `Start`/`End` sent as `YYYY-MM-DDT00:00:00` in the event zone |
| `sensitivity` | `Sensitivity` | `Normal`, `Personal`, `Private`, `Confidential` |
| `categories` | `Categories` | string[] (PATCH replaces the list) |
| `responseRequested` | `ResponseRequested` | boolean |

`WorkingElsewhere` is in the v2.0 reference's FreeBusyStatus but has not been
written live. Graph's `hideAttendees` is NOT in the v2.0 Event reference, so
it is not offered. On a series master these apply to every occurrence; on an
occurrence they make it an exception. All shapes are mock-tested only; the
first live write should confirm them (`IsAllDay` especially: Outlook refuses
an all-day event whose start/end are not midnight).

---

## Errors

| signal | meaning |
| --- | --- |
| `401`, **empty body**, `WWW-Authenticate: Bearer client_id="00000002-0000-0ff1-ce00-000000000000"` | token expired or revoked → re-capture |
| `400` + `error.code` | route exists, payload wrong |
| `400 RequestBroker--ParseUri` | the **path** is not a route at all (an unknown segment gives 400, not 404) |
| `404` | valid route, bad id |
| `500` on `/owa/0/service.svc` | that is OWA's internal endpoint, not this API |


---

## Microsoft 365 Copilot (separate from the REST API above)

`outlook_ask_copilot` does NOT use the Outlook REST API or its token. Copilot is
an undocumented SignalR-over-WebSocket service:

- Endpoint: `wss://substrate.office.com/m365Copilot/Chathub/{oid}@{tid}` with the
  access token in the URL query (`access_token=`), not a header.
- Token audience: `https://substrate.office.com/sydney` (scopes
  `M365Chat.Read`, `sydney.readwrite`) — a different audience than the mail
  token, obtained via MSAL with the Office web Copilot client id
  `c0ab8ce9-e9a0-42e7-b064-33d422df41f1`. It lives ~77 min and is refreshed
  silently from the MSAL cache; it is never in a header or browser storage the
  fetchproxy bridge could capture (verified live 2026-11-09).
- The side-pane scenario (`agentHost=Bizchat.Sidepane`,
  `scenario=OutlookSidepaneWorkCopilot`, agent capability `WorkSearch`) is the
  surface that grounds the turn on the signed-in mailbox.
- Protocol and auth adapted from `opencode-m365-copilot` (MIT, same owner).
