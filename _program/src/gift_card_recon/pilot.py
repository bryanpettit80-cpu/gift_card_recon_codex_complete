"""Monday Gift Card intake, publication, and delivery on the operator workstation."""

from __future__ import annotations

import argparse
import json
import os
import tempfile
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta, timezone
from hashlib import sha256
from pathlib import Path

from gift_card_recon.auto_run import parse_expected_week_end, run_weekly_reconciliations
from gift_card_recon.business_identity import activity_identity
from gift_card_recon.coordinator import assess_weekly_readiness
from gift_card_recon.pilot_evidence import write_darden_variance_package, write_prepared_darden_variance_package
from gift_card_recon.pilot_mail import MAX_DELIVERY_BYTES, open_pilot_mail
from gift_card_recon.publication import writer_lock
from gift_card_recon.store_config import STORE_CONFIGS, get_operations_store_config
from gift_card_recon.weekly_service import (
    _package_artifact_path, _prepare_activity_evidence, iso_week_period, prepare_weekly_reconciliation,
)


@dataclass
class StoreOutcome:
    status: str
    message: str
    result_id: str | None = None
    workbook: str | None = None
    evidence: list[str] = field(default_factory=list)
    mail_read_errors: int = 0
    evidence_error: bool = False


def _atomic_write(path: Path, data: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix="pilot-", delete=False) as stream:
        temporary = Path(stream.name)
        try:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        except BaseException:
            stream.close()
            temporary.unlink(missing_ok=True)
            raise
    try:
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def _write_json(path: Path, payload: dict) -> None:
    _atomic_write(path, (json.dumps(payload, indent=2, sort_keys=True) + "\n").encode("utf-8"))


def _confirmed_closed_dates(week_root: Path, week: date) -> dict[str, frozenset[date]]:
    path = week_root / "confirmed-closures.json"
    if not path.is_file():
        return {}
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(payload, dict) or payload.get("week_end") != week.isoformat():
        raise ValueError("Closure confirmation does not match the requested reporting week.")
    entries = payload.get("closures")
    if not isinstance(entries, list) or not entries:
        raise ValueError("Closure confirmation must list the approved stores and dates.")
    result: dict[str, set[date]] = {}
    for entry in entries:
        if not isinstance(entry, dict):
            raise ValueError("Each closure must be an object.")
        store = entry.get("store")
        confirmed_by = entry.get("confirmed_by")
        if not isinstance(store, str) or store not in STORE_CONFIGS or not isinstance(confirmed_by, str) or not confirmed_by.strip():
            raise ValueError("Each closure needs a known store and the source of confirmation.")
        try:
            raw_date = entry["business_date"]
            closed = date.fromisoformat(raw_date)
        except (KeyError, TypeError, ValueError) as exc:
            raise ValueError("Each closure needs an ISO business date.") from exc
        if closed.isoformat() != raw_date or not 0 <= (week - closed).days < 7:
            raise ValueError("A confirmed closure must fall within its exact reporting week.")
        dates = result.setdefault(store, set())
        if closed in dates:
            raise ValueError("A confirmed store and closure date may be recorded only once.")
        dates.add(closed)
    return {store: frozenset(dates) for store, dates in result.items()}


def _activity_filename(store: str, week: date) -> str:
    return f"{week:%m.%d.%Y} {store} Gift Card Activity.xls"


def _collect_store(mail, store: str, week: date, scratch: Path, activity_dir: Path,
                   durable: Path | None) -> tuple[int, bool]:
    attachments = mail.find_activity(store, week)
    if not attachments:
        return 0, False
    scratch.mkdir(parents=True)
    candidates = {}
    for attachment in attachments:
        digest = sha256(attachment.content).hexdigest()
        if digest not in candidates:
            candidate = scratch / digest / _activity_filename(store, week)
            _atomic_write(candidate, attachment.content)
            activity, _, _ = _prepare_activity_evidence(
                store=store, activity_path=candidate, expected_week_end=week,
            )
            candidates[digest] = (candidate, activity_identity(activity))
    if len({identity for _, identity in candidates.values()}) != 1:
        raise ValueError("Darden delivered conflicting Activity files for this store and week.")

    _, (selected, _) = next(iter(candidates.items()))
    _atomic_write(activity_dir / selected.name, selected.read_bytes())
    if durable is None:
        return 0, True

    for digest, (candidate, _) in candidates.items():
        original = durable / digest / candidate.name
        if original.exists() and sha256(original.read_bytes()).hexdigest() != digest:
            raise ValueError("The saved Darden intake copy failed verification.")
        if not original.exists():
            _atomic_write(original, candidate.read_bytes())
        if sha256(original.read_bytes()).hexdigest() != digest:
            raise ValueError("The saved Darden intake copy failed verification.")
    _write_json(durable / "accepted-mail.json", {
        "week_end": week.isoformat(),
        "store": store,
        "messages": [{"message_id": item.message_id, "attachment_id": item.attachment_id,
                      "sha256": sha256(item.content).hexdigest()} for item in attachments],
    })
    read_errors = 0
    for item in attachments:
        if item.unread:
            try:
                mail.mark_read(item)
            except (OSError, RuntimeError, ValueError):
                read_errors += 1
    return read_errors, True


def _collect_and_run(*, mail, week: date, operations: Path, dropbox: Path,
                     root: Path, scratch: Path, execute: bool,
                     confirmed_closed_dates: dict[str, frozenset[date]]) -> dict[str, StoreOutcome]:
    outcomes = {}
    input_root = scratch / "weekly-intake"
    for store in STORE_CONFIGS:
        try:
            marks, accepted = _collect_store(
                mail, store, week, scratch / "candidates" / store, input_root / store / "activity",
                root / "intake" / store if execute else None,
            )
            if accepted:
                outcomes[store] = StoreOutcome("STAGED", "Activity verified.", mail_read_errors=marks)
            else:
                outcomes[store] = StoreOutcome("WAITING", "The expected Darden Activity email is missing.")
        except (OSError, RuntimeError, ValueError) as exc:
            outcomes[store] = StoreOutcome("HELD", str(exc))

    archive = operations / "04 Archive" / "Weekly Reconciliation"
    for store, outcome in outcomes.items():
        if outcome.status != "STAGED":
            continue
        try:
            config = get_operations_store_config(
                store, operations_root=operations, dropbox_root=dropbox,
                confirmed_closed_dates=confirmed_closed_dates.get(store, frozenset()),
            )
            prepared = prepare_weekly_reconciliation(
                store=store, activity_path=input_root / store / "activity" / _activity_filename(store, week),
                config=config, expected_week_end=week,
            )
            readiness = assess_weekly_readiness(
                operations_root=operations, input_root=input_root, stores=[store],
                dropbox_root=dropbox, expected_week_end=week,
                confirmed_closed_dates=confirmed_closed_dates,
            )[0]
            outcome.status = readiness.disposition
            outcome.message = " ".join(readiness.reasons) or "Darden Activity and MICROS coverage verified."
            if not readiness.ready:
                continue
            journal = root / "closed-checks" / f"{store}.csv"
            journal_path = journal if journal.is_file() else None
            if not execute:
                package = write_prepared_darden_variance_package(
                    prepared=prepared, output_dir=scratch / "dry-evidence" / store, check_detail_path=journal_path,
                )
                if package is not None:
                    outcome.message += f" Dry-run evidence rendered: {package.status}."
                continue
            report = run_weekly_reconciliations(
                input_root=input_root, operations_root=operations, dropbox_root=dropbox,
                archive_root=archive, output_dir=operations / "03 Finished Reports" / "Weekly",
                stores=[store], expected_week_end=week, confirmed_closed_dates=confirmed_closed_dates,
            )[0]
            if report.status not in {"created", "duplicate"} or not report.result_id or not report.output_path:
                outcome.status = "HELD"
                outcome.message = report.message
                continue
            period = iso_week_period(week)
            store_folder = f"{store} {config.location_name}"
            archive_path = report.archive_path or archive / store_folder / str(week.isocalendar().year) / period
            manifest = json.loads((archive_path / "weekly_manifest.json").read_text(encoding="utf-8"))
            if manifest.get("result_id") != report.result_id:
                raise ValueError("The published weekly archive did not match the result receipt.")
            outcome.status = manifest["status"]
            outcome.message = " ".join(readiness.reasons) or "Report verified in the weekly archive."
            outcome.result_id = report.result_id
            outcome.workbook = str(report.output_path)
            package = write_darden_variance_package(
                store=store, period=period, result_id=report.result_id, archive_path=archive_path,
                output_dir=root / "evidence" / store / report.result_id,
                check_detail_path=journal_path,
            )
            if package is not None:
                outcome.evidence = [str(package.report_path), str(package.evidence_path)]
                outcome.message += f" Check evidence: {package.status}."
        except (OSError, RuntimeError, ValueError, KeyError) as exc:
            if outcome.workbook:
                outcome.evidence_error = True
                outcome.message += f" Evidence package needs attention: {exc}"
            else:
                outcome.status = "HELD"
                outcome.message = str(exc)
    return outcomes


def _snapshot_workbook(operations: Path, week: date, store: str, outcome: StoreOutcome, scratch: Path) -> Path:
    period = iso_week_period(week)
    archive = (operations / "04 Archive" / "Weekly Reconciliation" / f"{store} {STORE_CONFIGS[store].location_name}"
               / str(week.isocalendar().year) / period)
    manifest = json.loads((archive / "weekly_manifest.json").read_text(encoding="utf-8"))
    expected = (store, period, week.isoformat(), outcome.result_id, outcome.status)
    if not outcome.result_id or (manifest["store"], manifest["period"], manifest["week"]["end"],
                                 manifest["result_id"], manifest["status"]) != expected:
        raise ValueError(f"The workbook archive does not match the published result for store {store}.")
    record = manifest["artifacts"]["archived_workbook"]
    source = _package_artifact_path(archive, record, "archived_workbook")
    name = f"Gift_Card_Reconciliation_{store}_{period}.xlsx"
    size = record["size_bytes"]
    if source.name != name or not isinstance(size, int) or not 0 < size <= MAX_DELIVERY_BYTES:
        raise ValueError(f"The archived workbook is not an eligible attachment for store {store}.")
    with source.open("rb") as stream:
        content = stream.read(size + 1)
    if len(content) != size or sha256(content).hexdigest() != record["sha256"]:
        raise ValueError(f"The archived workbook failed attachment verification for store {store}.")
    destination = scratch / name
    destination.write_bytes(content)
    return destination


def _deliver_once(mail, week: date, outcomes: dict[str, StoreOutcome], week_root: Path, *, operations: Path) -> str:
    receipt = week_root / "delivery-aol-workbooks.json"
    key = f"gift-card-weekly-aol-workbooks-{week.isoformat()}"
    existing = json.loads(receipt.read_text(encoding="utf-8")) if receipt.is_file() else None
    if existing and existing.get("state") == "sent":
        return "already_sent"
    found = mail.find_delivery(key)
    if found:
        _write_json(receipt, {"state": "sent", "message_id": found})
        return "verified_in_sent_mail"
    if existing:
        return "held_prior_send_uncertain"

    with tempfile.TemporaryDirectory(prefix="mail-attachments-", dir=week_root) as temporary:
        lines = [f"Gift Card Reconciliation for the week ending {week.isoformat()}", ""]
        deliverables = []
        for store, outcome in sorted(outcomes.items()):
            lines.append(f"{store} {STORE_CONFIGS[store].location_name}: {outcome.status}")
            lines.append(outcome.message)
            if outcome.workbook:
                workbook = _snapshot_workbook(operations, week, store, outcome, Path(temporary))
                deliverables.append(workbook)
                lines.append(f"Excel workbook attached: {workbook.name}")
            if outcome.evidence:
                deliverables.append(Path(outcome.evidence[0]))
                lines.append("A redacted evidence summary is attached for review before forwarding to Darden.")
            if outcome.mail_read_errors:
                lines.append(f"Could not confirm read status for {outcome.mail_read_errors} accepted source message(s).")
            lines.append("")

        if sum(path.stat().st_size for path in deliverables) > MAX_DELIVERY_BYTES:
            raise ValueError("The verified weekly attachments exceed the email size limit.")
        _write_json(receipt, {"state": "pending_confirmation", "delivery_key": key})
        message_id = mail.send_delivery(key, f"Gift Card Reconciliation | Week ending {week.isoformat()}",
                                       "\n".join(lines), attachments=tuple(deliverables))
    if not message_id:
        raise RuntimeError("Gmail did not confirm delivery. Reconcile Sent before retrying.")
    _write_json(receipt, {"state": "sent", "message_id": message_id})
    return "sent"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--week-ending", required=True, type=parse_expected_week_end)
    parser.add_argument("--operations-root", required=True, type=Path)
    parser.add_argument("--dropbox-root", required=True, type=Path)
    parser.add_argument("--state-root", required=True, type=Path)
    parser.add_argument("--execute", action="store_true")
    parser.add_argument("--deliver", action="store_true")
    parser.add_argument("--defer-held-delivery", action="store_true", help="Retry held stores before sending the digest.")
    parser.add_argument("--verify-delivery", action="store_true", help="Check delivery account access without sending.")
    args = parser.parse_args(argv)
    if args.deliver and not args.execute:
        parser.error("--deliver requires --execute; the dry run never sends mail.")
    if args.defer_held_delivery and not args.deliver:
        parser.error("--defer-held-delivery requires --deliver.")
    if args.verify_delivery and args.execute:
        parser.error("--verify-delivery is a dry-run check.")
    if not args.operations_root.is_dir() or not args.dropbox_root.is_dir():
        parser.error("The configured operations and Dropbox roots must exist.")
    state = args.state_root.resolve()
    week_root = state / "weeks" / args.week_ending.isoformat()
    with writer_lock(state / "lock"):
        confirmed_closed_dates = _confirmed_closed_dates(week_root, args.week_ending)
        mail = open_pilot_mail(allow_mark_read=args.execute, allow_send=args.deliver or args.verify_delivery)
        with tempfile.TemporaryDirectory(prefix="working-", dir=state) as scratch:
            outcomes = _collect_and_run(
                mail=mail, week=args.week_ending, operations=args.operations_root,
                dropbox=args.dropbox_root, root=week_root, scratch=Path(scratch), execute=args.execute,
                confirmed_closed_dates=confirmed_closed_dates,
            )
        record = {"week_end": args.week_ending.isoformat(), "finished_at": datetime.now(timezone.utc).isoformat(),
                  "mode": "execute" if args.execute else "dry_run",
                  "operations_root": str(args.operations_root.resolve()),
                  "dropbox_root": str(args.dropbox_root.resolve()),
                  "confirmed_closures": {store: [day.isoformat() for day in sorted(days)]
                                         for store, days in confirmed_closed_dates.items()},
                  "stores": {store: asdict(outcome) for store, outcome in outcomes.items()},
                  "delivery": "disabled", "delivery_destination": "aol"}
        status_file = week_root / ("last-run.json" if args.execute else "dry-run.json")
        if args.verify_delivery:
            try:
                mail.validate_delivery()
                record["delivery_access"] = "verified"
            except (OSError, RuntimeError, ValueError) as exc:
                record["delivery_access"] = "held"
                record["delivery_error"] = str(exc)
        _write_json(status_file, record)
        successful = {"PASS", "REVIEW", "DUPLICATE"}
        incomplete = any(outcome.status not in successful or outcome.mail_read_errors or outcome.evidence_error
                         for outcome in outcomes.values())
        if args.deliver and args.defer_held_delivery and incomplete:
            record["delivery"] = "waiting_for_monday_retry"
            _write_json(status_file, record)
        elif args.deliver:
            try:
                record["delivery"] = _deliver_once(mail, args.week_ending, outcomes, week_root,
                                                   operations=args.operations_root)
            except (OSError, RuntimeError, ValueError, KeyError) as exc:
                record["delivery"] = "failed_or_unconfirmed"
                record["delivery_error"] = str(exc)
            _write_json(status_file, record)
        print(json.dumps(record, indent=2))
    return int(incomplete
               or record.get("delivery_access") == "held"
               or record["delivery"] in {"failed_or_unconfirmed", "held_prior_send_uncertain"})


if __name__ == "__main__":
    raise SystemExit(main())
