# mailtool

A Python library and CLI for reading and acting on Outlook (classic) email, calendar, and
tasks through Windows COM automation. It runs on Windows, next to a running Outlook, and is
called from WSL2 through Windows interop (`mailtool.exe`).

## Install

On Windows, with [uv](https://github.com/astral-sh/uv):

```powershell
uv tool install git+https://github.com/NodeJSmith/mailtool
```

Outlook must be installed, running, and signed in. From WSL2, call it as `mailtool.exe`.

## Usage

Every command prints JSON; exit code 1 means the operation failed.

```bash
mailtool emails --limit 5                 # recent inbox emails
mailtool email --id <entry_id>            # one email with body
mailtool calendar --days 7                # upcoming events (recurrences expanded, capped)
mailtool tasks                            # active tasks
mailtool send --to a@example.com --subject Hi --body Hello
mailtool rules create --name "Copy notices" --from Orion-Data-Copy-Hub@orion.com \
  --subject "Large Copy Notice" --move-to 'Inbox\Alerts\CDCT'
mailtool rules run --name "Copy notices"   # apply it to mail already in the Inbox
mailtool --help                           # full command list
```

Commands: `emails`, `email`, `send`, `reply`, `forward`, `mark`, `move`, `delete-email`,
`calendar`, `appointment`, `create-appt`, `edit-appt`, `delete-appt`, `respond`,
`freebusy`, `tasks`, `task`, `create-task`, `edit-task`, `delete-task`,
`rules list|create|run|delete`.

In `rules create`, different flags combine with AND, and a repeated flag (`--subject A
--subject B`) matches either value, since Outlook rules can't require two subject phrases.

Each event `calendar` lists has an `entry_id` that targets just that event. For a recurring
meeting that's one occurrence (`<series id>@<start>`), and `series_id` names the whole
series. `edit-appt`, `delete-appt` and `respond` change one occurrence by default; changing
a whole series takes `--series`, and passing a series id without it is an error.

`create-appt --show-as oof` (or `free`, `tentative`, `busy`, `working-elsewhere`) sets how
the event shows on your calendar, and `edit-appt --show-as` changes it; `appointment` and
`calendar` report it as `show_as`. An all-day event is free unless you say otherwise.
`respond --comment "..."` includes a message to the organizer with the response.

As a library:

```python
from mailtool.bridge import OutlookBridge

bridge = OutlookBridge()
for email in bridge.list_emails(limit=5):
    print(email["subject"], email["sender"])
```

## Development

```bash
uv sync
uv run pytest            # live-Outlook tests skip unless on Windows with Outlook
uv run ruff check .
uv run ruff format .
```

See [CLAUDE.md](CLAUDE.md) for architecture notes and design decisions.

## About this fork

This started as a fork of [utsmok/mailtool](https://github.com/utsmok/mailtool) and is
maintained for my own use. It isn't published to PyPI (the `mailtool` package there is the
upstream project's), and the upstream MCP server has been removed, leaving the CLI and
library only.
