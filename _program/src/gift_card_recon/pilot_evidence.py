"""Prepare review-only Darden evidence from verified weekly Gift Card controls."""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, time, timedelta
from decimal import Decimal
import csv
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from textwrap import wrap

from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from gift_card_recon.models import ActivityFileData, ActivityRow
from gift_card_recon.parsers import parse_activity_file
from gift_card_recon.reconcile import rollup_daily
from gift_card_recon.source_validation import validate_activity_evidence
from gift_card_recon.store_config import get_store_config
from gift_card_recon.utils import money, sha256_file, to_decimal
from gift_card_recon.weekly_service import (
    WeeklyPreparation,
    _daily_controls,
    _package_artifact_path,
    _verify_manifest_controls,
    _verify_staged_package,
    iso_week_period,
    weekly_preparation_identity,
)


ZERO = Decimal("0.00")
CHECK_FIELDS = {"store", "business_date", "check_number", "tender", "amount"}
MAX_REVIEW_CHECKS = 20
DIFFERENCE_FIELDS = ("issue_difference", "payment_difference", "pos_tender_difference")


@dataclass(frozen=True)
class DardenVariancePackage:
    report_path: Path
    evidence_path: Path
    status: str
    unmatched_dates: tuple[date, ...]


@dataclass(frozen=True)
class _CheckTender:
    check_number: str
    tender: str
    amount: Decimal
    time_et: str
    activity_transaction_no: str
    authorization_code: str
    card_last4: str

    def for_review(self) -> dict[str, str]:
        return {
            "check_number": self.check_number,
            "tender": self.tender,
            "amount": _amount(self.amount),
            "time_eastern": self.time_et,
        }


def write_darden_variance_package(
    *, store: str, period: str, result_id: str, archive_path: Path,
    output_dir: Path, tender_detail_path: Path | None = None,
    check_detail_path: Path | None = None,
) -> DardenVariancePackage | None:
    """Build a local draft from the receipt and hash-verified archive artifacts."""
    manifest = json.loads((archive_path / "weekly_manifest.json").read_text(encoding="utf-8"))
    if (manifest["store"], manifest["period"], manifest.get("result_id")) != (store, period, result_id):
        raise ValueError("The archived weekly result does not match the requested gift-card result.")
    _verify_staged_package(archive_path, manifest)
    activity_path = _package_artifact_path(archive_path, manifest["artifacts"]["archived_activity"], "archived_activity")
    activity = parse_activity_file(activity_path)
    start = date.fromisoformat(manifest["week"]["start"])
    end = date.fromisoformat(manifest["week"]["end"])
    validate_activity_evidence([activity], store=store, period_start=start, period_end=end, expected_week_endings=[end])
    _verify_manifest_controls(archive_path, manifest, activity)
    if tender_detail_path is not None:
        fingerprint = manifest["source_files"]["micros_tender_detail"]
        if not tender_detail_path.is_file() or sha256_file(tender_detail_path) != fingerprint["sha256"]:
            raise ValueError("The supplied aggregate Micros tender export differs from the published source.")
    return _write_package(
        activity=activity, store=store, period=period, reference=result_id, source="verified weekly publication",
        daily_controls=manifest["daily_pos_tender"], output_dir=output_dir, check_detail_path=check_detail_path,
    )


def write_prepared_darden_variance_package(
    *, prepared: WeeklyPreparation, output_dir: Path, check_detail_path: Path | None = None,
) -> DardenVariancePackage | None:
    """Use already-validated dry-run inputs without publishing a reconciliation."""
    return _write_package(
        activity=prepared.activity, store=prepared.result.store, period=prepared.result.period,
        reference=weekly_preparation_identity(prepared), source="validated dry run, no report published",
        daily_controls=_daily_controls(prepared.activity, prepared.micros), output_dir=output_dir,
        check_detail_path=check_detail_path,
    )


def _write_package(
    *, activity: ActivityFileData, store: str, period: str, reference: str, source: str,
    daily_controls: list[dict], output_dir: Path, check_detail_path: Path | None,
) -> DardenVariancePackage | None:
    config = get_store_config(store)
    start, end = activity.report_begin, activity.report_end
    if start is None or end is None or activity.store != store or period != iso_week_period(end):
        raise ValueError("Gift-card evidence requires a confirmed store and reporting week.")
    days = tuple(start + timedelta(days=offset) for offset in range(7))
    if end != days[-1] or [row["business_date"] for row in daily_controls] != [day.isoformat() for day in days]:
        raise ValueError("Gift-card evidence requires seven matching daily control records.")

    by_day = {row.business_date: row for row in rollup_daily(activity.rows, set())}
    totals = dict.fromkeys(("activity_issue", "pos_issue", "activity_payment", "pos_payment", "tender_payment"), ZERO)
    differences = []
    for day, control in zip(days, daily_controls, strict=True):
        activity_day = by_day.get(day)
        values = {
            "activity_issue": activity_day.net_activations if activity_day else ZERO,
            "pos_issue": money(control["pos_gift_card_issue"]),
            "activity_payment": -activity_day.net_redemptions if activity_day else ZERO,
            "pos_payment": money(control["pos_gift_card_payment"]),
            "tender_payment": money(control["tender_gift_card_payment"]),
        }
        for key, value in values.items():
            totals[key] += value
        compared = _compare(values)
        if any(compared[key] != "0.00" for key in DIFFERENCE_FIELDS):
            differences.append({"business_date": day.isoformat(), **compared})
    totals["activity_payment"] = abs(totals["activity_payment"])
    weekly = _compare(totals)
    if not differences and all(weekly[key] == "0.00" for key in DIFFERENCE_FIELDS):
        return None

    journals = _read_check_detail(check_detail_path, store, days, config.gift_card_payment_tenders)
    activity_payment = defaultdict(list)
    for row in activity.rows:
        if row.amount and (row.is_redemption or row.is_void_redemption):
            activity_payment[row.business_date].append(row)

    unmatched = []
    for difference in differences:
        day = date.fromisoformat(difference["business_date"])
        difference["check_review"] = _review_day(difference, journals.get(day, []), activity_payment[day])
        if difference["check_review"]["status"] != "reference_linked":
            unmatched.append(day)

    status = "needs_check_review" if unmatched or not differences else "check_detail_linked"
    payload = {
        "schema_version": 1, "store": store, "location": config.location_name,
        "period": period, "from_date": start.isoformat(), "through_date": end.isoformat(),
        "source": source, "source_reference": reference, "status": status,
        "weekly_controls": weekly, "variance_dates": differences,
    }
    name = f"Darden_Gift_Card_Variance_{store}_{period}"
    report_path = output_dir / f"{name}.pdf"
    evidence_path = output_dir / f"{name}.json"
    output_dir.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".darden-draft-", dir=output_dir) as pending:
        report_temp, evidence_temp = (Path(pending) / path.name for path in (report_path, evidence_path))
        _write_pdf(report_temp, payload)
        evidence_temp.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
        evidence_temp.replace(evidence_path)
        report_temp.replace(report_path)
    return DardenVariancePackage(report_path, evidence_path, status, tuple(unmatched))


def _amount(value: Decimal) -> str:
    return f"{value if value else ZERO:.2f}"


def _compare(values: dict[str, Decimal]) -> dict[str, str]:
    return {
        **{key: _amount(value) for key, value in values.items()},
        "issue_difference": _amount(values["pos_issue"] - values["activity_issue"]),
        "payment_difference": _amount(values["pos_payment"] - values["activity_payment"]),
        "pos_tender_difference": _amount(values["pos_payment"] - values["tender_payment"]),
    }


def _tender_key(value: str) -> str:
    return " ".join(value.strip().casefold().split())


def _read_check_detail(
    path: Path | None, store: str, days: tuple[date, ...], tender_names: frozenset[str],
) -> dict[date, list[_CheckTender]]:
    if path is None:
        return {}
    allowed = {_tender_key(name): name for name in tender_names}
    by_day = defaultdict(list)
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        fields = reader.fieldnames or []
        if len(fields) != len(set(fields)) or not CHECK_FIELDS.issubset(fields):
            raise ValueError("The closed-check input requires store, business_date, check_number, tender, and amount CSV columns.")
        for line, row in enumerate(reader, start=2):
            if row["store"] != store or _tender_key(row["tender"] or "") not in allowed:
                continue
            try:
                day = date.fromisoformat(row["business_date"])
                if day not in days:
                    continue
                number = row["check_number"].strip()
                amount = to_decimal(row["amount"])
                if not re.fullmatch(r"\d{1,8}", number, flags=re.ASCII) or amount is None or amount != money(amount):
                    raise ValueError
                if not amount:
                    continue
                raw_time = (row.get("time_eastern") or "").strip()
                if raw_time and not re.fullmatch(r"\d{2}:\d{2}(?::\d{2})?", raw_time, flags=re.ASCII):
                    raise ValueError
                check_time = time.fromisoformat(raw_time).isoformat(timespec="seconds") if raw_time else "unavailable"
            except (TypeError, AttributeError, ValueError) as exc:
                raise ValueError(f"Invalid closed-check journal row {line}; verify date, check number, amount, and Eastern time.") from exc
            by_day[day].append(_CheckTender(
                number, allowed[_tender_key(row["tender"])], amount, check_time,
                (row.get("activity_transaction_no") or "").strip(), (row.get("authorization_code") or "").strip(),
                (row.get("card_last4") or "").strip(),
            ))
    return by_day


def _has_shared_reference(check: _CheckTender, activity: ActivityRow) -> bool:
    references = [(check.activity_transaction_no, activity.transaction_no), (check.authorization_code, activity.authorization_code)]
    comparable = [(left, str(right).strip()) for left, right in references if left and right is not None and str(right).strip()]
    if check.card_last4 and (not re.fullmatch(r"\d{4}", check.card_last4, flags=re.ASCII) or not activity.card_no.endswith(check.card_last4)):
        return False
    return bool(comparable) and all(left == right for left, right in comparable)


def _review_day(difference: dict[str, str], checks: list[_CheckTender], activity_rows: list[ActivityRow]) -> dict:
    tender_amount = Decimal(difference["tender_payment"])
    activity_amount = Decimal(difference["activity_payment"])
    gap = tender_amount - activity_amount
    if not gap:
        return {"status": "no_redemption_gap", "note": "Review the issue or POS-to-tender exception with the corresponding store journal and processor records."}
    if not checks:
        return {"status": "check_detail_unavailable", "note": "Obtain the store's MICROS Closed Check or Journal records for this business date. The daily tender export has no check numbers or times."}
    if sum((check.amount for check in checks), ZERO) != tender_amount:
        return {"status": "check_detail_does_not_tie", "note": "The available check lines do not tie to the full daily gift-card tender. Obtain a complete store/date export before naming candidates."}

    reference_matches = [[j for j, row in enumerate(activity_rows) if _has_shared_reference(check, row)] for check in checks]
    reference_counts = Counter(j for matches in reference_matches for j in matches)
    linked = {i: matches[0] for i, matches in enumerate(reference_matches) if len(matches) == 1 and reference_counts[matches[0]] == 1}
    linked_exceptions = [
        {**checks[i].for_review(), "activity_payment": _amount(-activity_rows[j].amount),
         "difference": _amount(checks[i].amount + activity_rows[j].amount)}
        for i, j in linked.items() if checks[i].amount + activity_rows[j].amount
    ]

    remaining_checks = [check for i, check in enumerate(checks) if i not in linked]
    remaining_rows = [row for j, row in enumerate(activity_rows) if j not in linked.values()]
    pos_counts = Counter(check.amount for check in remaining_checks)
    activity_counts = Counter(-row.amount for row in remaining_rows)
    candidate_amounts = {amount for amount in pos_counts.keys() | activity_counts.keys() if pos_counts[amount] != activity_counts[amount]}
    candidate_checks = [check.for_review() for check in remaining_checks if check.amount in candidate_amounts]
    counts = [
        {"amount": _amount(amount), "pos_checks": pos_counts[amount], "activity_lines": activity_counts[amount],
         "difference": _amount((pos_counts[amount] - activity_counts[amount]) * amount)}
        for amount in sorted(candidate_amounts)
    ]
    if len(candidate_checks) + len(linked_exceptions) > MAX_REVIEW_CHECKS or len(counts) > MAX_REVIEW_CHECKS:
        return {"status": "multiple_candidates", "note": "Too many competing check or amount differences to present as an external review set. Narrow the journal using processor references."}

    if counts:
        status = "multiple_candidates" if len(candidate_checks) > 1 else "possible_candidate" if candidate_checks else "no_candidate"
        note = "Counts and matching amounts are review leads. Confirm the check and posting in the processor using time or transaction references."
    elif linked_exceptions and not Decimal(difference["issue_difference"]) and not Decimal(difference["pos_tender_difference"]):
        status = "reference_linked"
        note = "Check and activity lines share an exact transaction or authorization reference. Confirm the posting and outstanding amount before taking action."
    else:
        status = "needs_other_controls_review"
        note = "Any linked payment evidence is shown. The issue or POS-to-tender exception requires its own journal and processor review."
    return {"status": status, "note": note, "linked_exceptions": linked_exceptions,
            "amount_counts": counts, "candidate_checks": candidate_checks}


def _control_lines(row: dict) -> list[str]:
    return [
        f"Issues: POS ${row['pos_issue']} - activity ${row['activity_issue']} = ${row['issue_difference']}",
        f"Payments: POS ${row['pos_payment']} - activity ${row['activity_payment']} = ${row['payment_difference']}",
        f"MICROS controls: POS ${row['pos_payment']} - tender ${row['tender_payment']} = ${row['pos_tender_difference']}",
    ]


def _review_lines(review: dict) -> list[str]:
    lines = wrap(review["note"], 90)
    for item in review.get("linked_exceptions", []):
        lines.append(f"Linked check {item['check_number']} at {item['time_eastern']} Eastern, {item['tender']}")
        lines.append(f"  POS ${item['amount']} - linked activity ${item['activity_payment']} = ${item['difference']}")
    for item in review.get("amount_counts", []):
        lines.append(f"${item['amount']} x ({item['pos_checks']} POS lines - {item['activity_lines']} activity lines) = ${item['difference']}.")
    for item in review.get("candidate_checks", []):
        lines.append(f"Candidate check {item['check_number']} at {item['time_eastern']} Eastern, {item['tender']}, ${item['amount']}")
    return lines


def _pdf_text(text: str, *, y: int, size: int = 10, bold: bool = False) -> bytes:
    font = "F2" if bold else "F1"
    value = text.encode("cp1252", errors="replace").hex().upper()
    return f"BT /{font} {size} Tf 1 0 0 1 46 {y} Tm <{value}> Tj ET\n".encode("ascii")


def _write_pdf(path: Path, payload: dict) -> None:
    writer = PdfWriter()
    writer.add_metadata({"/Title": "Gift card variance review"})
    fonts = DictionaryObject({
        NameObject(alias): DictionaryObject({
            NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject(font), NameObject("/Encoding"): NameObject("/WinAnsiEncoding"),
        })
        for alias, font in (("/F1", "/Helvetica"), ("/F2", "/Helvetica-Bold"))
    })
    rows = [(line, False) for line in wrap(
        f"Prepared for review from {payload['source']}. Amounts in USD. Confirm processor posting and the outstanding amount before any adjustment.", 90
    )]
    rows.extend([("", False), ("Week totals", True), *((value, False) for value in _control_lines(payload["weekly_controls"]))])
    if not payload["variance_dates"]:
        rows.extend((line, False) for line in wrap(
            "Daily amounts tie. The weekly payment control uses the magnitude of net activity redemptions and requires a sign review for this net-void week.", 90
        ))
    for day in payload["variance_dates"]:
        rows.extend([("", False), (day["business_date"], True)])
        rows.extend((value, False) for value in _control_lines(day) + _review_lines(day["check_review"]))

    per_page = 44
    pages = (len(rows) + per_page - 1) // per_page
    for offset in range(0, len(rows), per_page):
        page = writer.add_blank_page(width=612, height=792)
        page[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): fonts})
        header = f"{payload['location']} | Store {payload['store']} | {payload['from_date']} to {payload['through_date']}"
        commands = [b"0.09 0.19 0.29 rg\n", _pdf_text("Gift card variance review", y=746, size=21, bold=True),
                    _pdf_text(header, y=725), b"0.59 0.67 0.74 RG 46 711 m 566 711 l S\n"]
        commands.extend(_pdf_text(line, y=688 - i * 14, bold=bold) for i, (line, bold) in enumerate(rows[offset:offset + per_page]))
        commands.append(_pdf_text(f"Page {offset // per_page + 1} of {pages}", y=42))
        stream = DecodedStreamObject()
        stream.set_data(b"".join(commands))
        page[NameObject("/Contents")] = writer._add_object(stream)
    writer.write(path)
