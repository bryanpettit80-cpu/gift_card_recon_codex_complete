from dataclasses import replace
from datetime import date
from decimal import Decimal
import json

from pypdf import PdfReader
import pytest

from gift_card_recon.pilot_evidence import write_darden_variance_package, write_prepared_darden_variance_package
from gift_card_recon.store_config import get_operations_store_config
from gift_card_recon.weekly_service import prepare_weekly_reconciliation
from test_weekly_corrections import execute, package, setup_week


DAY = date(2026, 7, 5)


def _prepared(tmp_path, *, pos_payment):
    paths, activity_path = setup_week(tmp_path, pos_payment=pos_payment)
    return prepare_weekly_reconciliation(
        store="9355", activity_path=activity_path, config=get_operations_store_config("9355", operations_root=paths["operations"]),
        expected_week_end=DAY,
    )


def _journal(path, *lines):
    path.write_text(
        "store,business_date,check_number,tender,amount,time_eastern,activity_transaction_no,authorization_code,card_last4\n"
        + "\n".join(lines) + "\n", encoding="utf-8",
    )
    return path


def _pdf_text(path):
    return "\n".join(page.extract_text() for page in PdfReader(path).pages)


def test_cent_variance_writes_draft_with_verified_arithmetic_and_source_gap(tmp_path):
    prepared = _prepared(tmp_path, pos_payment="20.01")
    output = tmp_path / "draft"
    result = write_prepared_darden_variance_package(prepared=prepared, output_dir=output)
    assert result.unmatched_dates == (DAY,)
    data = json.loads(result.evidence_path.read_text())
    assert data["source"] == "validated dry run, no report published"
    assert data["weekly_controls"]["payment_difference"] == "0.01"
    assert data["variance_dates"][0]["check_review"]["status"] == "check_detail_unavailable"
    assert result.report_path.suffix == ".pdf"
    assert "2026-07-05" in _pdf_text(result.report_path)


def test_balanced_week_creates_no_package_but_offsetting_dates_still_report(tmp_path):
    prepared = _prepared(tmp_path, pos_payment="20.00")
    output = tmp_path / "draft"
    assert write_prepared_darden_variance_package(prepared=prepared, output_dir=output) is None
    assert not output.exists()
    earlier = date(2026, 7, 4)
    overrides = {earlier: Decimal("1.00"), DAY: Decimal("19.00")}
    daily = tuple(replace(row, pos_gift_card_payment=overrides.get(row.business_date, row.pos_gift_card_payment))
                  for row in prepared.micros.daily_pos)
    micros = replace(prepared.micros, daily_pos=daily, daily_tender={earlier: Decimal("1.00"), DAY: Decimal("19.00")})
    result = write_prepared_darden_variance_package(prepared=replace(prepared, micros=micros), output_dir=output)
    data = json.loads(result.evidence_path.read_text())
    assert data["weekly_controls"]["payment_difference"] == "0.00"
    assert [(item["business_date"], item["payment_difference"]) for item in data["variance_dates"]] == [("2026-07-04", "1.00"), ("2026-07-05", "-1.00")]


def test_net_void_week_retains_weekly_sign_exception_when_daily_amounts_tie(tmp_path):
    prepared = _prepared(tmp_path, pos_payment="-20.00")
    activation, redemption = prepared.activity.rows
    reversal = replace(redemption, request_code_listing="Void of Redemption", amount=Decimal("20.00"))
    prepared = replace(prepared, activity=replace(prepared.activity, rows=[activation, reversal]))
    result = write_prepared_darden_variance_package(prepared=prepared, output_dir=tmp_path / "draft")
    data = json.loads(result.evidence_path.read_text())
    assert data["weekly_controls"]["payment_difference"] == "-40.00"
    assert not data["variance_dates"]
    assert "requires a sign review" in _pdf_text(result.report_path)


def test_unique_reference_links_check_and_excludes_unrelated_rows_and_card_fields(tmp_path):
    prepared = _prepared(tmp_path, pos_payment="27.92")
    journal = _journal(tmp_path / "journal.csv",
        "9355,2026-07-05,1970,Gift Card Payment,27.92,19:16,2,222222,",
        "9354,2026-07-05,9501,Gift Card Payment,27.92,19:16,2,222222,",
        "9355,2026-07-04,9502,Gift Card Payment,27.92,19:16,2,222222,",
        "9355,2026-07-05,9503,VISA,300.00,19:16,,,4000000000000000",
    )
    result = write_prepared_darden_variance_package(prepared=prepared, output_dir=tmp_path / "draft", check_detail_path=journal)
    data = json.loads(result.evidence_path.read_text())
    review = data["variance_dates"][0]["check_review"]
    assert result.status == "check_detail_linked"
    assert result.unmatched_dates == ()
    assert review["linked_exceptions"] == [{"check_number": "1970", "tender": "Gift Card Payment", "amount": "27.92",
        "time_eastern": "19:16:00", "activity_payment": "20.00", "difference": "7.92"}]
    for document in (_pdf_text(result.report_path), result.evidence_path.read_text(encoding="utf-8")):
        assert not any(value in document for value in ("9501", "9502", "9503", "222222", "4000000000000000"))


def test_same_amount_leaves_multiple_candidates_and_partial_journal_stays_unverified(tmp_path):
    prepared = _prepared(tmp_path, pos_payment="40.00")
    journal = _journal(tmp_path / "journal.csv",
        "9355,2026-07-05,10,G C Payment,20.00,18:51,,,",
        "9355,2026-07-05,11,G C Payment,20.00,19:16,,,",
    )
    output = tmp_path / "draft"
    result = write_prepared_darden_variance_package(prepared=prepared, output_dir=output, check_detail_path=journal)
    data = json.loads(result.evidence_path.read_text())
    review = data["variance_dates"][0]["check_review"]
    assert review["status"] == "multiple_candidates"
    assert review["amount_counts"] == [{"amount": "20.00", "pos_checks": 2, "activity_lines": 1, "difference": "20.00"}]
    assert [row["check_number"] for row in review["candidate_checks"]] == ["10", "11"]
    _journal(journal, "9355,2026-07-05,10,G C Payment,20.00,18:51,,,")
    result = write_prepared_darden_variance_package(prepared=prepared, output_dir=output, check_detail_path=journal)
    review = json.loads(result.evidence_path.read_text())["variance_dates"][0]["check_review"]
    assert review["status"] == "check_detail_does_not_tie"
    assert "candidate_checks" not in review


def test_archive_pins_store_period_and_publication_identity_and_verifies_evidence(tmp_path):
    paths, _ = setup_week(tmp_path, pos_payment="20.01")
    publication = execute(paths)
    kwargs = dict(store="9355", period="2026-W27", result_id=publication.result_id,
                  archive_path=package(paths), output_dir=tmp_path / "draft")
    result = write_darden_variance_package(**kwargs)
    data = json.loads(result.evidence_path.read_text())
    assert data["source_reference"] == publication.result_id
    assert data["weekly_controls"]["payment_difference"] == "0.01"
    with pytest.raises(ValueError, match="does not match"):
        write_darden_variance_package(**(kwargs | {"result_id": "superseded"}))
    with (kwargs["archive_path"] / "pos" / "weekly_pos_tender_evidence.csv").open("a", encoding="utf-8") as stream:
        stream.write("tampered\n")
    with pytest.raises(ValueError, match="verification"):
        write_darden_variance_package(**kwargs)
