"""The dicts OutlookBridge returns, which the CLI prints as JSON.

These are the output contract: callers (the CLI's JSON consumers, skills, digests) read
these keys, so renaming or dropping one is a breaking change.
"""

from typing import Literal, NotRequired, TypedDict


class Attachment(TypedDict):
    filename: str
    size: int
    display_name: str
    content_type: str | None
    is_inline: bool


class Email(TypedDict):
    entry_id: str
    subject: str
    sender: str
    sender_name: str
    received_time: str | None
    sent_time: str | None
    unread: bool
    has_attachments: bool
    message_class: str
    to: str
    cc: str
    conversation_id: str | None
    conversation_topic: str | None
    # Present only when the body was requested (get_email_body, get_email_bodies).
    body: NotRequired[str]
    html_body: NotRequired[str]
    body_top: NotRequired[str]
    bcc: NotRequired[str]
    attachments: NotRequired[list[Attachment]]


class Folder(TypedDict):
    name: str
    id: str
    parent_name: str | None
    parent_id: str | None
    number_of_items: int
    path: str
    depth: int
    account: str | None


class InboxStats(TypedDict):
    folder: str
    total: int
    unread: int


class CalendarEvent(TypedDict):
    entry_id: str
    series_id: str | None
    subject: str
    start: str | None
    end: str | None
    location: str
    organizer: str | None
    all_day: bool
    required_attendees: str
    optional_attendees: str
    response_status: str
    meeting_status: str
    response_requested: bool


class Appointment(CalendarEvent):
    body: str


class Task(TypedDict):
    entry_id: str
    subject: str
    body: str
    due_date: str | None
    status: int | None
    priority: int | None
    complete: bool
    percent_complete: int


class FreeBusyBlock(TypedDict):
    start: str
    end: str
    status: str


class FreeBusy(TypedDict):
    email: str
    start_date: str
    end_date: str
    interval_minutes: int
    busy: list[FreeBusyBlock]
    resolved: Literal[True]


class FreeBusyUnresolved(TypedDict):
    email: str
    start_date: str
    end_date: str
    error: str
    resolved: Literal[False]


# "from" is a Python keyword, so Rule uses the functional TypedDict syntax.
Rule = TypedDict(
    "Rule",
    {
        "name": str,
        "enabled": bool,
        "order": int,
        "local_only": bool,
        "from": list[str],
        "subject": list[str],
        "except_subject": list[str],
        "move_to": str | None,
        "delete": bool,
        # Set by create_rule when move_to had to be created.
        "created_folder": NotRequired[str],
    },
)


class RuleRun(TypedDict):
    name: str
    folder: str
    items_before: int
    items_after: int
