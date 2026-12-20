"""Unit tests for Mannheim catalog HTML parsing, schedule expansion, and conflict edge cases."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import fetch_catalog as fc


def test_parse_weekly_fortnightly_and_block_schedules():
    weekly = fc.parse_schedule_slot(
        {"day_pattern": "Monday (weekly)", "dates": "15.02.2027 – 01.03.2027", "time": "12:00 – 13:30", "room": "SN 169"}
    )
    assert weekly is not None
    assert weekly["dates"] == ["2027-02-15", "2027-02-22", "2027-03-01"]
    assert weekly["recurrence"] == "weekly"

    fortnightly = fc.parse_schedule_slot(
        {"day_pattern": "Thursday (fortnightly)", "dates": "18.02.2027 – 18.03.2027", "time": "15:30 – 17:00", "room": ""}
    )
    assert fortnightly is not None
    assert fortnightly["dates"] == ["2027-02-18", "2027-03-04", "2027-03-18"]

    block_sat = fc.parse_schedule_slot(
        {"day_pattern": "Friday (block date + sat)", "dates": "19.02.2027 – 22.02.2027", "time": "09:00 – 17:00", "room": ""}
    )
    assert block_sat is not None
    # Skips Sunday 2027-02-21, keeps Fri/Sat/Mon
    assert block_sat["dates"] == ["2027-02-19", "2027-02-20", "2027-02-22"]


def test_warning_symbol_and_tba_card():
    sample_html = """
    <div class="tx-uma-portal-event" data-event-id="999001" data-lang="en">
      <div class="tx-uma-portal-event-title">Quantitative Methods Seminar<span class="tx-uma-portal-event-title-info">info</span></div>
      <div class="row"><div class="column"><strong>ECTS:</strong></div><div class="column">6</div></div>
      <div class="row"><div class="column"><strong>Language of instruction:</strong></div><div class="column">English</div></div>
      <div class="row"><div class="column"><strong>Course suitable for:</strong></div><div class="column">Bachelor students</div></div>
    </div>
    """
    course = fc.parse_card(sample_html, "Economics", "All", "https://example.org/econ")
    assert course["id"] == "999001"
    assert course["ects"] == 6.0
    assert course["level"] == "Bachelor"
    assert course["schedule_tba"] is True

    warn_slot = fc.parse_schedule_slot(
        {"day_pattern": "⚠ Friday (weekly)", "dates": "19.02.2027 – 26.02.2027", "time": "10:15 – 11:45", "room": "O 129"}
    )
    assert warn_slot is not None
    assert warn_slot["warning"] is True
    assert warn_slot["weekday"] == 4


def test_single_date_conflict_detection():
    # Recurring weekly class clashes on exactly ONE date with a single-date workshop
    recurring = fc.parse_schedule_slot(
        {"day_pattern": "Friday (weekly)", "dates": "19.02.2027 – 12.03.2027", "time": "10:15 – 11:45", "room": ""}
    )
    workshop = fc.parse_schedule_slot(
        {"day_pattern": "Friday (single date)", "dates": "05.03.2027", "time": "09:00 – 12:00", "room": ""}
    )
    assert recurring is not None and workshop is not None
    overlap_dates = set(recurring["dates"]) & set(workshop["dates"])
    assert overlap_dates == {"2027-03-05"}
