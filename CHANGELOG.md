# Changelog

All notable changes to this project are documented here. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to
[Semantic Versioning](https://semver.org/).


## [Unreleased]

### Added

- **Show as (free/busy status) on appointments.** `create-appt` and `edit-appt` take
  `--show-as {free,tentative,busy,oof,working-elsewhere}`, and `appointment` and `calendar`
  report a `show_as` field (`unknown` when Outlook doesn't say). Without the flag, `create-appt` keeps Outlook's default (free for
  an all-day event) and `edit-appt` leaves the status unchanged. (#33)
- **Comment on a meeting response.** `respond --comment TEXT` sends the text to the
  organizer in the accept, decline or tentative notice. (#34)
- **COM member-name check.** A unit test fails when `bridge.py` names a COM member that
  isn't in Outlook's type library, checked against a committed snapshot
  (`tests/data/outlook_members.json`, regenerated on Windows by
  `tests/data/snapshot_outlook_members.py`), so CI catches it without Outlook.
- **Inbox rules.** `mailtool rules list|create|run|delete` manages Outlook inbox rules over
  COM, with no Exchange PowerShell sign-in. `create` takes a sender, subject phrases, and
  except-subject phrases (different flags AND together; a repeated flag ORs, as in Outlook)
  and either moves matches to a folder, creating a missing path, or deletes them. `run`
  applies a saved rule to the mail already in a folder and reports the count before and
  after. The bridge gains `list_rules`, `create_rule`, `run_rule`, and `delete_rule`.

### Changed

- **BREAKING: failures raise instead of looking like empty results.** Bridge methods raise
  the new `MailtoolError` when an Outlook/COM operation fails, where they used to print to
  stderr and return `[]`, `False`, or `None`. A fetch by an EntryID that doesn't exist still
  returns `None`; mutators return `True` and raise on failure (including an item that
  doesn't exist). The CLI prints `{"status": "error", "message": ...}` on stdout and exits 1
  for every failure, including unexpected exceptions. `get_item_by_id` returns `None` only
  for Outlook's not-found errors and raises on any other lookup failure; folder lookups
  raise when the lookup itself fails instead of reporting "not found". An unknown `--folder` now fails instead
  of silently falling back to the Inbox, and a failed attachment add aborts the send.
- **BREAKING: one occurrence of a recurring meeting is addressable on its own.** Outlook
  gives every occurrence the series' EntryID, so `entry_id` from `calendar` used to target
  the whole series. Occurrences now list as `<series EntryID>@<start>` with a new
  `series_id` field, and `appointment`, `edit-appt`, `delete-appt` and `respond` act on
  just that occurrence. Acting on a whole series takes `--series` (`series=True`); a series
  id without it is an error. `calendar --all` help now says what it does: the next 365 days.

- **BREAKING: dates and times use `whenever`.** `whenever` is a new dependency.
  `get_free_busy` takes `start_date`/`end_date` as `"YYYY-MM-DD"` strings or whenever
  `Date`s, no longer stdlib `datetime`s, and with no `start_date` it queries from midnight
  today rather than the current time. `--start`/`--end` and due dates must be zero-padded
  (`2026-01-05 07:00:00`); the old parser also accepted `2026-1-5 7:00:00`.

- **BREAKING: `freebusy` returns busy blocks.** The raw `free_busy` digit string is replaced
  by `busy`, a list of `{start, end, status}` blocks in local wall clock (free time is the
  gaps), plus `interval_minutes`. It used to ask Outlook for one character per day, ignore
  `end_date`, and get only free/busy (0/1); it now asks for full detail (tentative, busy,
  out of office, working elsewhere) in 30-minute slots (`--interval` to change) from
  `start_date` through `end_date`, now inclusive and defaulting to `start_date`. An
  `end_date` past what Outlook returns (29 days on Exchange) is an error.

### Removed

- **MCP server.** `src/mailtool/mcp/`, the `mailtool-mcp` entry point, the `mailtool mcp`
  subcommand, and the `mcp` dependency are gone. Nothing used the server, and it carried
  known bugs (resources dropping newer email metadata, an uncapped `get_emails` batch that
  could block Outlook's COM apartment). mailtool is now the CLI and library only.

### Fixed

- **Attachments report their real MIME type and inline flag.** `content_type` and `is_inline`
  read `Attachment.ContentType` and `Attachment.IsInline`, which Outlook doesn't have, so every
  attachment came back `null` and `false`. They now read the MAPI properties
  `PR_ATTACH_MIME_TAG` and `PR_ATTACHMENT_HIDDEN`, so signature logos and pasted images show
  as inline.
- **`respond` works.** `respond_to_meeting` called `AppointmentItem.Response`, which Outlook
  doesn't have, so every accept, decline, or tentative failed. It now calls `Respond` and sends
  the returned meeting response without showing a dialog.
- **`rules list` reports delete rules as deletes.** Exchange saves a rule's delete action as
  a move to Deleted Items, so `list` (and `create --delete`'s read-back) showed `delete: false`
  with `move_to` set to Deleted Items. A move there is now reported as `delete: true`.
- **`freebusy` with no `--email` reports your SMTP address.** It used to report
  `CurrentUser.Address`, which on Exchange is an internal `/o=ExchangeLabs/...` DN.
- **Appointment times are saved as given.** `create-appt` and `edit-appt` saved times off by
  the UTC offset: `--start "2026-11-14 07:00:00"` on a Central-time machine made a 1 PM
  appointment, because pywin32 converts a naive datetime from local time before Outlook
  reads it as local time. All dates and times now go through one conversion at the COM
  boundary, which also covers task due dates and the free/busy start date. Dates and times
  are handled with `whenever` internally (a new dependency).
- A malformed entry ID (a string that isn't an Outlook EntryID at all) returns `None` like
  any other unknown ID. Outlook reports it as `E_INVALIDARG`, which `get_item_by_id` was
  raising as `MailtoolError`.

## [0.12.0] - 2026-08-18

 Triage follow-up release: every fix below was found by running an agent-driven
 150-email inbox triage against the live MCP server, then verified with unit
 tests plus live Outlook smoke tests.

### Fixed

- **`search_emails` LIKE filters actually work.** `Items.Restrict` uses Jet
  syntax, which has no LIKE operator — every documented example such as
  `"[Subject] LIKE '%project%'"` raised a COM error that was swallowed and
  returned an empty list (indistinguishable from "no matches"). Filters
  containing LIKE are now translated wholesale to DASL (`@SQL=`) with a
  verified field map (Subject, SenderName, SenderEmailAddress, ReceivedTime,
  Unread, HasAttachments, MessageClass, Body, To, CC, Importance), SQL LIKE
  wildcard semantics, `[Unread]` literals inverted to `httpmail:read`
  semantics, and remaining TRUE/FALSE normalized to 1/0. Bonus: the documented
  `[HasAttachments] = TRUE` example also works now (it was rejected in Jet on
  the tested Outlook build). Unknown fields in LIKE filters raise a clear
  `ValueError` instead of matching nothing.
- **Restrict failures are no longer silent.** `search_emails` raises
  `RuntimeError` (surfaced by the MCP tool / CLI) when Outlook rejects a
  filter. The CLI `search` and `calendar` commands print a JSON error and exit 1.
- **`list_calendar_events` date windows were locale-broken.** Jet date
  literals are parsed per the user's Windows locale: on a Dutch-locale system
  `"09/01/2026 12:00"` silently parsed as 9 January, so windows whose end date
  had a day component <= 12 returned empty (e.g. `days=14` and `days=45`
  returned 0 events while `days=7`/`days=30` worked). The filter now uses
  DASL `urn:schemas:calendar:dtstart/dtend` with ISO `YYYY-MM-DD HH:MM`
  literals, which are locale-independent (verified: monotonic event counts
  across 7/14/30/45/60-day windows).
- **Calendar iteration order corrected.** The old code applied a second
  `Restrict` AFTER setting `IncludeRecurrences`/`Sort`, which drops recurrence
  expansion on the re-derived collection. Now: Sort → IncludeRecurrences → a
  single combined Restrict (Microsoft-documented order).

### Changed

- **`list_calendar_events(all_events=True)` is now bounded** (from now through
  +365 days, at most `CALENDAR_MAX_ITEMS = 2000` iterations). The previous
  unbounded expansion of every recurring series blocked Outlook's
  single-threaded COM apartment for minutes, which wedged the entire MCP
  server — every other tool call (even `get_inbox_stats`) timed out until the
  process was killed. `days` is clamped to [1, 365].
- Python-level re-check in `list_calendar_events` uses overlap semantics
  (matching the COM filter) instead of requiring the start to fall inside the
  window, so multi-day events straddling the window edge are kept.

### Added

- `translate_filter` / `DASL_FIELD_MAP` / `DASL_MAIL_ONLY_FILTER` /
  `CALENDAR_ALL_EVENTS_MAX_DAYS` / `CALENDAR_MAX_ITEMS` module constants and
  helpers (unit-testable without Outlook).

### Tests

- New `tests/test_filters.py` (28 unit tests, no Outlook): DASL translation
  (wildcards, field map, Unread inversion, boolean normalization, unknown
  fields), search_emails filter composition + error surfacing, and calendar
  single-Restrict / horizon / cap / overlap behaviour via fake COM items.

 triage-driven release. Every change below was motivated by stress-testing the MCP
server against a 166-email inbox cleanup and is verified by unit tests plus a live
read-only smoke test against Outlook.

### Fixed

- **`get_email` no longer fails on non-mail inbox items.** `list_emails` /
  `list_unread_emails` / `search_emails` previously returned meeting notifications
  (`IPM.Schedule.Meeting.*`), shares (`IPM.Sharing`), and post items alongside real
  mail, and `get_email` then raised `OutlookNotFoundError` on them ("Email not found").
  Listings now scope to `IPM.Note` (and subtypes) at the COM level by default; `get_email`
  on a non-mail item returns a populated `EmailDetails` with its `message_class` set so
  callers can branch instead of catching errors. Pass `include_non_mail=True` to opt back
  in to the old behaviour on `list_emails` / `search_emails` / `search_emails_by_sender`.
- **Sender SMTP resolution hardened for cached Exchange mode.** `resolve_smtp_address`
  now falls back to `PropertyAccessor` → `PidTagSenderSmtpAddress` (0x5D01001F) and a
  regex salvage before returning the raw Exchange DN, so internal senders no longer come
  back as `/O=EXCHANGELABS/...` strings when `GetExchangeUser()` returns `None`.

### Added

- **Richer email metadata.** `EmailSummary` and `EmailDetails` now carry `to`, `cc`,
  `sent_time`, `conversation_id`, `conversation_topic`, and `message_class`. `EmailDetails`
  additionally carries `bcc`, `attachments` (list of new `AttachmentInfo`:
  filename/size/display_name/content_type/is_inline), and `body_top` (the new-message
  portion of the body with quoted reply chains and signatures stripped).
- **`get_emails(entry_ids, include_body=True)`** tool + `bridge.get_email_bodies(...)`
  for bulk fetching (avoids the N+1 round-trip of calling `get_email` per item).
- **`get_inbox_stats(folder)`** tool + `bridge.get_inbox_stats(...)` returning cheap
  `{folder, total, unread}` counts via `Restrict` + `Count` (no item iteration).
- `body_top` cleaning helper, SMTP salvage regex, and the `IPM.Note` MessageClass filter
  are exposed as unit-testable module constants / static methods, and `import mailtool.bridge`
  no longer hard-requires `pywin32` (defensive import) so pure helpers test on any platform.
- `@pytest.mark.unit` marker registered in `pytest.ini`.

### Changed

- Refactored the four duplicated email dict builders in `bridge.py` into a single
  `_mail_item_to_dict(item, *, include_body=False)` helper that reads every field via
  `_safe_get_attr`, so one bad field on one item can no longer drop the whole listing.
- `search_emails` docstring now documents date-range and `HasAttachments` filter examples.

### Tests

- Added `tests/test_enhancements.py` (unit, no Outlook): body cleaning, SMTP regex,
  MessageClass filter constant, model defaults, `_mail_item_to_dict` with a fake COM item,
  and the new `get_emails` / `get_inbox_stats` / non-mail `get_email` tools via mocks.
- Updated `tests/mcp/test_tools.py` and `tests/mcp/test_models.py` for the new
  `include_non_mail` kwarg and the expanded model serializations.

## [0.10.0] - prior

- MCP SDK v2 / FastMCP migration baseline (see `CLAUDE.md` for the historical notes).
