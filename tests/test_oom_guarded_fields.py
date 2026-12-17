"""Regression tests for Object Model Guard handling in calendar formatting.

Outlook's Object Model Guard blocks *address information* reads
(``Organizer``/``RequiredAttendees``/``OptionalAttendees``) when no admin policy
auto-approves them. A denied read raises ``com_error(-2147467259, 'Unspecified
error')``; an unanswered prompt blocks the COM thread indefinitely.

Both failure modes used to abort/empty ``list_events``, which made the HR absence
sync believe no event existed and re-create every vacation day as a duplicate.
"""

from __future__ import annotations

from typing import Any, Never

import pytest

from outlook_desktop_mcp.backends.win import formatting


class _GuardBlocked:
    """COM property that raises the way Object Model Guard denial does."""

    def __init__(self) -> None:
        self.message = "Unspecified error"

    def __str__(self) -> str:  # pragma: no cover - repr convenience
        return "com_error(-2147467259, 'Unspecified error')"

    def raise_it(self) -> Never:
        raise RuntimeError(str(self))


class FakeAppointment:
    """Minimal AppointmentItem stand-in (no COM)."""

    EntryID = "EID-1"
    Subject = "Urlaub JR"
    Start = "2026-07-31 00:00:00+00:00"
    End = "2026-08-01 00:00:00+00:00"
    Duration = 1440
    Location = ""
    IsRecurring = False
    AllDayEvent = True
    BusyStatus = 3
    MeetingStatus = 0

    @property
    def Organizer(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")

    @property
    def RequiredAttendees(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")

    @property
    def OptionalAttendees(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")


@pytest.fixture(autouse=True)
def _clean_env(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("OUTLOOK_MCP_ADDRESS_FIELDS", raising=False)


def test_guarded_fields_default_off_avoids_blocked_reads() -> None:
    """Default: protected fields are never read, so a prompt cannot block us."""
    summary = formatting.format_event_summary(FakeAppointment())
    assert summary["organizer"] == ""
    assert summary["required_attendees"] == ""
    assert summary["optional_attendees"] == ""


def test_core_fields_survive_blocked_address_fields() -> None:
    """The identity of the event must survive a guard-blocked field."""
    summary = formatting.format_event_summary(FakeAppointment())
    assert summary["subject"] == "Urlaub JR"
    assert summary["start"].startswith("2026-07-31")
    assert summary["entry_id"] == "EID-1"


def test_guarded_falls_back_when_opt_in_read_is_denied(monkeypatch: pytest.MonkeyPatch) -> None:
    """With the opt-in flag set, a denied read degrades to the default."""
    monkeypatch.setenv("OUTLOOK_MCP_ADDRESS_FIELDS", "1")
    summary = formatting.format_event_summary(FakeAppointment())
    assert summary["organizer"] == ""
    assert summary["required_attendees"] == ""


def test_guarded_returns_value_when_read_is_allowed(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_ADDRESS_FIELDS", "1")

    class Allowed(FakeAppointment):
        Organizer = "Jan Reimes"
        RequiredAttendees = "Max Havenith"
        OptionalAttendees = ""

    summary = formatting.format_event_summary(Allowed())
    assert summary["organizer"] == "Jan Reimes"
    assert summary["required_attendees"] == "Max Havenith"


def test_address_info_flag_parsing(monkeypatch: pytest.MonkeyPatch) -> None:
    for value in ("1", "true", "TRUE", "yes", " Yes "):
        monkeypatch.setenv("OUTLOOK_MCP_ADDRESS_FIELDS", value)
        assert formatting._address_info_enabled() is True
    for value in ("", "0", "false", "no"):
        monkeypatch.setenv("OUTLOOK_MCP_ADDRESS_FIELDS", value)
        assert formatting._address_info_enabled() is False


def test_guarded_does_not_swallow_non_callable_errors() -> None:
    """A genuinely broken getter still yields the default, never a crash."""
    assert formatting._guarded(lambda: 1 / 0, "fallback") == "fallback"


class FakeMail:
    """Minimal MailItem stand-in whose address fields raise OOM errors."""

    EntryID = "MAIL-1"
    Subject = "Quarterly report"
    ReceivedTime = "2026-07-31 08:00:00+00:00"
    UnRead = False
    Body = "Hello"

    @property
    def Attachments(self) -> Any:
        class _A:
            Count = 0

        return _A()

    @property
    def SenderEmailAddress(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")

    @property
    def SenderName(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")

    @property
    def To(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")

    @property
    def CC(self) -> Never:
        raise RuntimeError("com_error(-2147467259, 'Unspecified error')")


def test_email_address_fields_skipped_by_default() -> None:
    summary = formatting.format_email_summary(FakeMail())
    assert summary["subject"] == "Quarterly report"
    assert summary["sender"] == ""
    assert summary["sender_name"] == ""

    full = formatting.format_email_full(FakeMail())
    assert full["to"] == ""
    assert full["cc"] == ""
    assert full["body"] == "Hello"


def test_email_address_fields_returned_when_allowed(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_ADDRESS_FIELDS", "1")

    class Allowed(FakeMail):
        SenderEmailAddress = "sender@example.com"
        SenderName = "Sender Name"
        To = "recipient@example.com"
        CC = "cc@example.com"

    full = formatting.format_email_full(Allowed())
    assert full["sender"] == "sender@example.com"
    assert full["to"] == "recipient@example.com"
    assert full["cc"] == "cc@example.com"


def test_task_unset_dates_use_year_sentinel() -> None:
    class FakeTask:
        EntryID = "TASK-1"
        Subject = "Prepare slides"
        Status = 0
        PercentComplete = 0
        DueDate = "01/01/4501"
        StartDate = "4501-01-01 00:00:00+00:00"
        Importance = 1
        Complete = False
        Categories = ""
        Owner = ""

    summary = formatting.format_task_summary(FakeTask())
    assert summary["due_date"] is None
    assert summary["start_date"] is None

    FakeTask.DueDate = "2026-08-15 00:00:00+00:00"
    summary = formatting.format_task_summary(FakeTask())
    assert summary["due_date"].startswith("2026-08-15")
