"""
Unit tests for an appointment's free/busy status ("Show as") and for a comment
sent with a meeting response. Pure-Python (fake COM objects).

The fake appointments declare no BusyStatus, so a fake with none set stands for
an appointment whose status the code under test never wrote, and reads back
as unreadable.
"""

import json

import pytest

from mailtool.bridge import OL_APPT_NOT_RECURRING, MailtoolError

from .test_fail_loudly import FakeItem, FakeOutlook, make_bridge
from .test_occurrences import (
    MON_COM,
    SERIES_ID,
    TUE,
    FakeAppointment,
    occurrence_id,
    series_bridge,
)

pytestmark = pytest.mark.unit

ALL_DAY_START = "2026-12-24 00:00:00"
ALL_DAY_END = "2026-12-25 00:00:00"

# OlBusyStatus codes, spelled out so the tests pin Outlook's values.
OL_FREE, OL_TENTATIVE, OL_BUSY, OL_OUT_OF_OFFICE, OL_WORKING_ELSEWHERE = range(5)


def busy_status(item):
    """The BusyStatus written to a fake, or None if nothing wrote one."""
    return vars(item).get("BusyStatus")


def single_appointment(busy=None):
    """A non-recurring fake appointment, showing `busy` when given."""
    single = FakeAppointment(MON_COM, state=OL_APPT_NOT_RECURRING)
    if busy is not None:
        setattr(single, "BusyStatus", busy)  # noqa: B010 - the fake doesn't declare it
    return single


def read_appointment(bridge):
    appt = bridge.get_appointment(SERIES_ID)
    assert appt is not None
    return appt


def bridge_creating(appointment):
    """A bridge whose create_appointment fills in `appointment`."""
    bridge = make_bridge()
    bridge.outlook = FakeOutlook(appointment)
    bridge.get_calendar = lambda: None
    return bridge


class TestCreateShowAs:
    def test_sets_busy_status(self):
        appointment = FakeItem()

        bridge_creating(appointment).create_appointment(
            "Out of Office", ALL_DAY_START, ALL_DAY_END, all_day=True, show_as="oof"
        )

        assert busy_status(appointment) == OL_OUT_OF_OFFICE

    def test_without_show_as_leaves_outlooks_default(self):
        appointment = FakeItem()

        bridge_creating(appointment).create_appointment(
            "s", ALL_DAY_START, ALL_DAY_END, all_day=True
        )

        assert busy_status(appointment) is None

    def test_unknown_status_raises_before_touching_outlook(self):
        appointment = FakeItem()

        with pytest.raises(MailtoolError, match="free, tentative, busy, oof"):
            bridge_creating(appointment).create_appointment(
                "s", ALL_DAY_START, ALL_DAY_END, show_as="away"
            )

        assert vars(appointment).keys() == vars(FakeItem()).keys()


class TestEditShowAs:
    def test_occurrence_changes_only_that_occurrence(self):
        bridge, series = series_bridge()

        bridge.edit_appointment(occurrence_id(SERIES_ID, TUE), show_as="busy")

        assert busy_status(series.tue) == OL_BUSY
        assert series.tue.calls == ["Save"]
        assert busy_status(series) is None
        assert busy_status(series.mon) is None

    def test_series_flag_changes_the_series(self):
        bridge, series = series_bridge()

        bridge.edit_appointment(SERIES_ID, show_as="tentative", series=True)

        assert busy_status(series) == OL_TENTATIVE
        assert busy_status(series.tue) is None

    def test_without_show_as_leaves_it_unchanged(self):
        single = single_appointment(busy=OL_OUT_OF_OFFICE)
        bridge = make_bridge(items={SERIES_ID: single})

        bridge.edit_appointment(SERIES_ID, subject="renamed")

        assert busy_status(single) == OL_OUT_OF_OFFICE


class TestReadShowAs:
    @pytest.mark.parametrize(
        ("code", "label"),
        [
            (OL_FREE, "free"),
            (OL_OUT_OF_OFFICE, "oof"),
            (OL_WORKING_ELSEWHERE, "working-elsewhere"),
        ],
    )
    def test_appointment_reports_show_as(self, code, label):
        bridge = make_bridge(items={SERIES_ID: single_appointment(busy=code)})

        assert read_appointment(bridge)["show_as"] == label

    def test_unreadable_status_is_unknown(self):
        bridge = make_bridge(items={SERIES_ID: single_appointment()})

        assert read_appointment(bridge)["show_as"] == "unknown"


class TestRespondComment:
    def test_comment_becomes_the_reply_body(self):
        bridge, series = series_bridge()

        bridge.respond_to_meeting(
            occurrence_id(SERIES_ID, TUE), "decline", comment="Out for an appointment"
        )

        assert series.tue.reply.sent_body == "Out for an appointment"
        assert series.tue.calls == [("Respond", 4, True), "SendReply"]
        assert series.calls == []

    def test_no_comment_leaves_the_reply_body_empty(self):
        bridge, series = series_bridge()

        bridge.respond_to_meeting(occurrence_id(SERIES_ID, TUE), "accept")

        assert series.tue.reply.sent_body == ""


class TestCli:
    def test_create_appt_passes_show_as(self, run_cli):
        calls = {}

        def create_appointment(*_args, **kwargs):
            calls.update(kwargs)
            return "new-id"

        code, out, _ = run_cli(
            [
                "create-appt",
                "--subject",
                "OOO",
                "--start",
                ALL_DAY_START,
                "--end",
                ALL_DAY_END,
                "--all-day",
                "--show-as",
                "oof",
            ],
            create_appointment=create_appointment,
        )

        assert code == 0
        assert calls == {"show_as": "oof"}
        assert json.loads(out)["entry_id"] == "new-id"

    def test_respond_passes_comment(self, run_cli):
        calls = {}

        def respond_to_meeting(entry_id, response, **kwargs):
            calls.update(entry_id=entry_id, response=response, **kwargs)

        code, out, _ = run_cli(
            ["respond", "--id", "x", "--response", "decline", "--comment", "Out today"],
            respond_to_meeting=respond_to_meeting,
        )

        assert code == 0
        assert calls == {
            "entry_id": "x",
            "response": "decline",
            "series": False,
            "comment": "Out today",
        }
        assert json.loads(out)["status"] == "success"

    def test_unknown_show_as_lists_the_valid_values(self, run_cli):
        code, out, err = run_cli(["edit-appt", "--id", "x", "--show-as", "away"])

        assert code == 2
        assert out == ""
        assert "invalid choice: 'away'" in err
        assert "working-elsewhere" in err
