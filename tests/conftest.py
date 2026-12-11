"""
Pytest configuration and fixtures for mailtool Outlook bridge tests

This module provides shared fixtures and test utilities for testing the Outlook bridge.
Integration tests use real Outlook data - no mocking. Any test that depends on the
`bridge` fixture, directly or through another fixture, is marked `windows` and skipped
where pywin32 isn't available, so `pytest` runs green on Linux and in CI.
"""

import importlib.util
import sys
import time
import uuid

import pytest

from mailtool import cli
from mailtool.bridge import (
    DATE_PATTERN,
    WALL_CLOCK_PATTERN,
    OutlookBridge,
    now_wall_clock,
)

# Prefix for all test-created items (enables easy identification and cleanup)
TEST_PREFIX = "[TEST] "

# How long to wait for Outlook warmup (in seconds)
WARMUP_TIMEOUT = 30
WARMUP_ATTEMPTS = 5
WARMUP_DELAY = 0.5

LIVE_OUTLOOK_AVAILABLE = (
    sys.platform == "win32" and importlib.util.find_spec("win32com") is not None
)


def shifted(wall, **delta):
    """`wall` moved by `delta`.

    whenever refuses to shift a PlainDateTime by hours or minutes unless told
    to, because across a DST change the result isn't that many real hours
    later. Tests only need wall-clock offsets, so that's fine here.
    """
    return wall.add(**delta, naive_arithmetic_ok=True)


def from_now(**delta):
    """The local wall-clock time `delta` from now."""
    return shifted(now_wall_clock(), **delta)


def pytest_collection_modifyitems(config, items):
    """Mark every test that needs the live `bridge` fixture, and skip it off Windows."""
    skip = pytest.mark.skip(reason="needs Windows with pywin32 and a running Outlook")
    for item in items:
        if "bridge" not in getattr(item, "fixturenames", ()):
            continue
        item.add_marker(pytest.mark.windows)
        if not LIVE_OUTLOOK_AVAILABLE:
            item.add_marker(skip)


@pytest.fixture(scope="session")
def bridge():
    """
    Session-scoped Outlook bridge instance.
    Created once and reused across all tests for speed.
    Includes warmup period to ensure Outlook is responsive.
    """
    print("\n" + "=" * 70)
    print("INITIALIZING OUTLOOK BRIDGE (Session-scoped)")
    print("=" * 70)

    # Create bridge instance
    bridge_instance = OutlookBridge()
    print("✓ Bridge instance created")

    # Warmup: Ensure Outlook is fully responsive
    print("Warming up Outlook connection...")

    for attempt in range(WARMUP_ATTEMPTS):
        try:
            # Try a quick operation to verify connection
            inbox = bridge_instance.get_inbox()
            if inbox is not None:
                # Force a COM call by accessing Items
                _ = inbox.Items.Count
                print(f"✓ Outlook ready after {attempt + 1} attempt(s)")
                break
        except Exception as e:
            if attempt < WARMUP_ATTEMPTS - 1:
                print(f"  Attempt {attempt + 1} failed: {e}, retrying...")
                time.sleep(WARMUP_DELAY)
            else:
                print(f"✗ Outlook warmup failed after {WARMUP_ATTEMPTS} attempts")
                raise

    print("=" * 70 + "\n")
    yield bridge_instance

    # No explicit cleanup needed - bridge is just a COM reference
    print("\n" + "=" * 70)
    print("TEARDOWN: Bridge session complete")
    print("=" * 70)


@pytest.fixture
def test_timestamp():
    """
    Unique timestamp for each test.
    Useful for creating uniquely-named test items.
    """
    return f"{int(time.time())}_{uuid.uuid4().hex[:8]}"


def delete_by_subject_prefix(folder, prefix):
    """Delete every item in `folder` whose subject starts with `prefix`.

    Outlook filters by subject (DASL LIKE) before Python sees anything, so the cost is
    the number of matches rather than the folder size. Iterating a whole calendar item
    by item over COM blocks Outlook's single UI thread for as long as it takes. The
    matches are copied to a list before deleting, because deleting while iterating a
    live Items collection skips items.
    """
    if folder is None:
        return 0
    query = f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '{prefix}%'"
    matches = list(folder.Items.Restrict(query))
    for item in matches:
        item.Delete()
    return len(matches)


@pytest.fixture
def cleanup_helpers(bridge):
    """
    Provides helper functions for test cleanup.

    Returns a dict with cleanup functions:
    - delete_drafts_by_prefix(prefix): Delete all draft emails with subject prefix
    - delete_inbox_by_prefix(prefix): Delete all Inbox emails with subject prefix
    - delete_calendar_by_prefix(prefix): Delete all calendar items with subject prefix
    - delete_tasks_by_prefix(prefix): Delete all tasks with subject prefix
    """
    return {
        "delete_drafts_by_prefix": lambda prefix: delete_by_subject_prefix(
            bridge.get_folder_by_name("Drafts"), prefix
        ),
        "delete_inbox_by_prefix": lambda prefix: delete_by_subject_prefix(
            bridge.get_inbox(), prefix
        ),
        "delete_calendar_by_prefix": lambda prefix: delete_by_subject_prefix(
            bridge.get_calendar(), prefix
        ),
        "delete_tasks_by_prefix": lambda prefix: delete_by_subject_prefix(
            bridge.get_tasks(), prefix
        ),
    }

    # Automatic cleanup of test artifacts is handled by individual tests
    # This fixture just provides the helpers


@pytest.fixture
def sample_email_data(bridge, cleanup_helpers):
    """
    Creates a sample draft email for testing.
    Automatically cleans up after the test.
    """
    test_unique = f"{int(time.time())}_{uuid.uuid4().hex[:8]}"
    subject = f"{TEST_PREFIX}Sample Email {test_unique}"
    body = f"This is a test email created at {time.ctime()}.\n\nTest ID: {test_unique}"

    entry_id = bridge.send_email(
        to="test@example.com", subject=subject, body=body, save_draft=True
    )

    yield {
        "entry_id": entry_id,
        "subject": subject,
        "body": body,
        "test_id": test_unique,
    }

    # Cleanup
    cleanup_helpers["delete_drafts_by_prefix"](TEST_PREFIX)


@pytest.fixture
def sample_calendar_data(bridge, cleanup_helpers):
    """
    Creates a sample calendar event for testing.
    Automatically cleans up after the test.
    """
    test_unique = f"{int(time.time())}_{uuid.uuid4().hex[:8]}"
    subject = f"{TEST_PREFIX}Sample Event {test_unique}"

    start = from_now(hours=1)
    end = shifted(start, minutes=30)

    entry_id = bridge.create_appointment(
        subject=subject,
        start=start.format(WALL_CLOCK_PATTERN),
        end=end.format(WALL_CLOCK_PATTERN),
        location="Test Location",
        body="Test event body",
    )

    yield {"entry_id": entry_id, "subject": subject, "start": start, "end": end}

    # Cleanup
    cleanup_helpers["delete_calendar_by_prefix"](TEST_PREFIX)


@pytest.fixture
def sample_task_data(bridge, cleanup_helpers):
    """
    Creates a sample task for testing.
    Automatically cleans up after the test.
    """
    test_unique = f"{int(time.time())}_{uuid.uuid4().hex[:8]}"
    subject = f"{TEST_PREFIX}Sample Task {test_unique}"

    due_date = from_now(days=7).date().format(DATE_PATTERN)

    entry_id = bridge.create_task(
        subject=subject, body="Test task body", due_date=due_date
    )

    yield {"entry_id": entry_id, "subject": subject, "due_date": due_date}

    # Cleanup
    cleanup_helpers["delete_tasks_by_prefix"](TEST_PREFIX)


def assert_valid_entry_id(entry_id):
    """Helper to verify an EntryID looks valid"""
    assert entry_id is not None
    assert isinstance(entry_id, str)
    assert len(entry_id) > 10  # EntryIDs are typically long strings


def assert_email_structure(email):
    """Helper to verify email data has expected structure"""
    assert email is not None
    assert isinstance(email, dict)
    # May contain any of these fields depending on the call
    expected_fields = ["entry_id", "subject", "sender", "sender_name"]
    assert any(field in email for field in expected_fields)


def assert_calendar_structure(event):
    """Helper to verify calendar event has expected structure"""
    assert event is not None
    assert isinstance(event, dict)
    assert "entry_id" in event
    assert "subject" in event
    assert "start" in event


def assert_task_structure(task):
    """Helper to verify task has expected structure"""
    assert task is not None
    assert isinstance(task, dict)
    assert "entry_id" in task
    assert "subject" in task


class FakeCliBridge:
    """Bridge double for cli.main: only the methods named in `behaviors` exist."""

    def __init__(self, behaviors):
        self.behaviors = behaviors

    def __getattr__(self, name):
        behaviors = self.__dict__.get("behaviors", {})
        if name not in behaviors:
            raise AttributeError(name)
        return behaviors[name]


@pytest.fixture
def run_cli(monkeypatch, capsys):
    monkeypatch.setattr(cli, "_check_platform", lambda: None)
    monkeypatch.setattr(cli, "_check_pywin32", lambda: None)

    def run(argv, real_bridge=None, **behaviors):
        bridge = real_bridge or FakeCliBridge(behaviors)
        monkeypatch.setattr(cli, "OutlookBridge", lambda: bridge)
        monkeypatch.setattr(sys, "argv", ["mailtool", *argv])
        code = 0
        try:
            cli.main()
        except SystemExit as e:
            code = e.code
        captured = capsys.readouterr()
        return code, captured.out, captured.err

    return run
