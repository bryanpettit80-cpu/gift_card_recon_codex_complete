import json
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from gift_card_recon.auto_run import main
from test_auto_run import create_activity, create_micros_week, make_layout


WEEK_END = date(2026, 7, 5)


def test_expected_week_reports_missing_store_and_preserves_review(tmp_path, capsys):
    paths = make_layout(tmp_path)
    manual_activity = paths["input"] / "9355 Virginia Beach" / "activity" / "manual.xlsx"
    create_activity(
        manual_activity, store="9355", begin=WEEK_END - timedelta(days=13),
        end=WEEK_END - timedelta(days=7), issue=Decimal("10.00"), payment=Decimal("20.00"),
    )
    staged_root = tmp_path / "mail"
    staged_activity = staged_root / "9355 Virginia Beach" / "activity" / "weekly.xlsx"
    (staged_root / "9354 Richmond" / "activity").mkdir(parents=True)
    create_activity(
        staged_activity, store="9355", begin=WEEK_END - timedelta(days=6),
        end=WEEK_END, issue=Decimal("10.00"), payment=Decimal("20.00"),
    )
    staged_bytes = staged_activity.read_bytes()
    create_micros_week(
        paths["operations"], store="9355", week_start=WEEK_END - timedelta(days=6),
        issue=Decimal("10.00"), payment=Decimal("40.00"),
    )

    status = main([
        "--operations-root", str(paths["operations"]), "--input-root", str(staged_root),
        "--expected-week-end", WEEK_END.isoformat(), "--json",
    ])

    results = {item["store"]: item for item in json.loads(capsys.readouterr().out)}
    assert status == 1
    assert set(results) == {"9354", "9355"}
    assert results["9354"]["status"] == "missing"
    assert results["9355"]["status"] == "created"
    assert results["9355"]["close_status"] == "REVIEW"
    assert all(item["period_end"] == WEEK_END.isoformat() for item in results.values())
    assert Path(results["9355"]["output_path"]).is_file()
    assert manual_activity.is_file()

    staged_activity.write_bytes(staged_bytes)
    status = main([
        "--operations-root", str(paths["operations"]), "--input-root", str(staged_root),
        "--store", "9355", "--expected-week-end", WEEK_END.isoformat(), "--json",
    ])

    [duplicate] = json.loads(capsys.readouterr().out)
    assert status == 0
    assert duplicate["status"] == "duplicate"
    for field in ("result_id", "close_status", "archive_path"):
        assert duplicate[field] == results["9355"][field]


@pytest.mark.parametrize("problem", ["week", "span", "store", "no-store", "micros"])
def test_expected_week_blocks_unverified_inputs(tmp_path, capsys, problem):
    paths = make_layout(tmp_path)
    activity = paths["input"] / "9355 Virginia Beach" / "activity" / "07.05.2026 9355.xlsx"
    report_end = WEEK_END - timedelta(days=7) if problem == "week" else WEEK_END
    report_begin = report_end - timedelta(days=13 if problem == "span" else 6)
    create_activity(
        activity, store="9354" if problem == "store" else "9355",
        begin=report_begin, end=report_end,
        issue=Decimal("10.00"), payment=Decimal("20.00"),
    )
    if problem == "no-store":
        workbook = load_workbook(activity)
        workbook.active["A3"] = None
        workbook.save(activity)
        workbook.close()
    create_micros_week(
        paths["operations"], store="9355", week_start=report_end - timedelta(days=6),
        issue=Decimal("10.00"), payment=Decimal("20.00"),
        omit_dates={WEEK_END - timedelta(days=3)} if problem == "micros" else None,
    )

    status = main([
        "--operations-root", str(paths["operations"]), "--store", "9355",
        "--expected-week-end", WEEK_END.isoformat(), "--json",
    ])

    [result] = json.loads(capsys.readouterr().out)
    assert status == 1
    assert result["status"] == "skipped"
    assert result["period_end"] == WEEK_END.isoformat()
    expected_reason = {
        "week": "expected the week ending 2026-07-05",
        "span": "expected a Monday-Sunday seven-day report",
        "store": "expected 9355",
        "no-store": "store identifier",
        "micros": "2026-07-02",
    }
    assert expected_reason[problem] in result["message"]
    assert activity.is_file()
    assert not paths["output"].exists()


def test_expected_week_requires_iso_sunday(tmp_path, capsys):
    with pytest.raises(SystemExit) as result:
        main(["--operations-root", str(tmp_path), "--expected-week-end", "2026-07-06", "--json"])

    assert result.value.code == 2
    assert "Sunday in YYYY-MM-DD format" in capsys.readouterr().err
