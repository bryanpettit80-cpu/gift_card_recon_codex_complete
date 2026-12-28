import csv
import json
from datetime import date, timedelta
from decimal import Decimal

import pytest
from openpyxl import load_workbook

from gift_card_recon.auto_run import run_weekly_reconciliations
from test_auto_run import create_activity, create_micros_week, make_layout


CHRISTMAS = date(2026, 12, 25)
WEEK_END = date(2026, 12, 27)


def _store_inputs(paths, store, label, week_end):
    activity = paths["input"] / label / "activity" / "weekly.xlsx"
    week_begin = week_end - timedelta(days=6)
    create_activity(
        activity, store=store, begin=week_begin, end=week_end,
        issue=Decimal("10.00"), payment=Decimal("20.00"),
    )
    micros = create_micros_week(
        paths["operations"], store=store, week_start=week_begin,
        issue=Decimal("10.00"), payment=Decimal("20.00"),
        omit_dates={week_end - timedelta(days=2)},
    )
    return activity, micros


def test_confirmed_closure_scoped_to_store_and_preserved_in_archive(tmp_path):
    paths = make_layout(tmp_path, stores=("9354 Richmond", "9355 Virginia Beach"))
    richmond, _ = _store_inputs(paths, "9354", "9354 Richmond", WEEK_END)
    virginia_beach, _ = _store_inputs(paths, "9355", "9355 Virginia Beach", WEEK_END)
    original = richmond.read_bytes()
    args = {
        "operations_root": paths["operations"], "input_root": paths["input"], "output_dir": paths["output"],
        "expected_week_end": WEEK_END, "confirmed_closed_dates": {"9354": frozenset({CHRISTMAS})},
    }

    completed, blocked = run_weekly_reconciliations(**args)

    assert completed.store == "9354"
    assert completed.status == "created", completed.message
    assert completed.close_status == "PASS"
    assert blocked.store == "9355"
    assert blocked.status == "skipped"
    assert "2026-12-25 is missing from DLYSYSTT.TXT" in blocked.message
    assert virginia_beach.is_file()
    manifest = json.loads((completed.archive_path / "weekly_manifest.json").read_text(encoding="utf-8"))
    assert manifest["confirmed_closed_dates"] == [CHRISTMAS.isoformat()]
    with (completed.archive_path / "pos" / "weekly_pos_tender_evidence.csv").open(encoding="utf-8") as stream:
        by_date = {row["business_date"]: row for row in csv.DictReader(stream)}
    christmas = by_date[CHRISTMAS.isoformat()]
    assert christmas["coverage_status"] == "accepted scheduled closure"
    assert christmas["confirmed_closure"] == "true"
    assert christmas["activity_magnitude"] == "0.00"
    assert christmas["tender_gift_card_payment"] == "0.00"

    richmond.write_bytes(original)
    [duplicate] = run_weekly_reconciliations(**args, stores=["9354"])
    assert duplicate.status == "duplicate", duplicate.message
    assert duplicate.result_id == completed.result_id


@pytest.mark.parametrize("condition", ["activity", "offsetting-tender", "missing-tender", "wrong-date"])
def test_dated_closure_does_not_override_missing_or_nonzero_evidence(tmp_path, condition):
    paths = make_layout(tmp_path)
    week_end = WEEK_END - timedelta(days=7) if condition == "wrong-date" else WEEK_END
    activity, micros = _store_inputs(paths, "9355", "9355 Virginia Beach", week_end)
    tender = micros / "TENDER_DETAIL.TXT"
    if condition == "activity":
        workbook = load_workbook(activity)
        workbook.active["D5"] = CHRISTMAS.isoformat()
        workbook.save(activity)
        workbook.close()
    elif condition == "offsetting-tender":
        with tender.open("a", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow([CHRISTMAS.isoformat(), "10.00", "", "Gift Card Payment"])
            writer.writerow([CHRISTMAS.isoformat(), "-10.00", "", "Gift Card Payment"])
    elif condition == "missing-tender":
        tender.unlink()

    [report] = run_weekly_reconciliations(
        operations_root=paths["operations"], input_root=paths["input"], output_dir=paths["output"],
        stores=["9355"], expected_week_end=week_end, confirmed_closed_dates={"9355": frozenset({CHRISTMAS})},
    )

    expected_message = {
        "activity": "activity 10.00",
        "offsetting-tender": "2026-12-25 is missing from DLYSYSTT.TXT",
        "missing-tender": "TENDER_DETAIL.TXT",
        "wrong-date": "2026-12-18 is missing from DLYSYSTT.TXT",
    }
    assert report.status == "skipped"
    assert expected_message[condition] in report.message
    assert activity.is_file()
    assert not paths["output"].exists()
