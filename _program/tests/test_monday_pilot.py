import json
from datetime import date
from hashlib import sha256
from types import SimpleNamespace

import pytest

from gift_card_recon import pilot


WEEK = date(2026, 12, 20)


def source(message_id, content, unread=True):
    return SimpleNamespace(message_id=message_id, attachment_id="part:1", content=content, unread=unread)


class Mail:
    def __init__(self, candidates=(), *, uncertain=False):
        self.candidates = candidates
        self.marked = []
        self.sent = []
        self.uncertain = uncertain

    def find_activity(self, store, week):
        assert store == "9354" and week == WEEK
        return self.candidates

    def mark_read(self, attachment):
        self.marked.append(attachment.message_id)

    def find_delivery(self, key):
        return None

    def send_delivery(self, key, subject, body, attachments):
        self.sent.append((key, subject, body, tuple((path.name, path.read_bytes()) for path in attachments)))
        if self.uncertain:
            raise RuntimeError("Response unavailable after submission.")
        return "gmail-receipt"


def test_dry_intake_uses_exact_week_and_leaves_messages_unread(tmp_path, monkeypatch):
    item = source("source1", b"source-workbook")
    mail = Mail([item])

    def validate(*, store, activity_path, expected_week_end):
        assert store == "9354" and expected_week_end == WEEK
        return activity_path.read_bytes(), None, None

    monkeypatch.setattr(pilot, "_prepare_activity_evidence", validate)
    monkeypatch.setattr(pilot, "activity_identity", lambda content: sha256(content).hexdigest())
    result = pilot._collect_store(mail, "9354", WEEK, tmp_path / "scratch", tmp_path / "working", None)

    assert result == (0, True)
    assert mail.marked == []
    assert (tmp_path / "working" / "12.20.2026 9354 Gift Card Activity.xls").read_bytes() == item.content


def test_only_validated_unread_mail_is_marked_after_durable_copy(tmp_path, monkeypatch):
    first = source("source1", b"source-workbook")
    duplicate = source("source2", first.content, unread=False)
    mail = Mail([first, duplicate])
    saved = tmp_path / "saved"
    monkeypatch.setattr(pilot, "_prepare_activity_evidence", lambda **kw: (kw["activity_path"].read_bytes(), None, None))
    monkeypatch.setattr(pilot, "activity_identity", lambda content: sha256(content).hexdigest())

    def mark(item):
        assert list(saved.glob("**/*.xls"))[0].read_bytes() == item.content
        assert (saved / "accepted-mail.json").is_file()
        mail.marked.append(item.message_id)

    monkeypatch.setattr(mail, "mark_read", mark)
    result = pilot._collect_store(mail, "9354", WEEK, tmp_path / "scratch", tmp_path / "working", saved)

    assert result == (0, True)
    assert mail.marked == ["source1"]


def test_conflicting_activity_is_held_without_read_changes(tmp_path, monkeypatch):
    mail = Mail([source("source1", b"original"), source("source2", b"correction")])
    monkeypatch.setattr(pilot, "_prepare_activity_evidence", lambda **kw: (kw["activity_path"].read_bytes(), None, None))
    monkeypatch.setattr(pilot, "activity_identity", lambda content: sha256(content).hexdigest())

    with pytest.raises(ValueError, match="conflicting Activity files"):
        pilot._collect_store(mail, "9354", WEEK, tmp_path / "scratch", tmp_path / "working", tmp_path / "saved")

    assert mail.marked == []
    assert not (tmp_path / "saved").exists()


def archive_workbook(operations, store, location, outcome, content):
    package = operations / "04 Archive" / "Weekly Reconciliation" / f"{store} {location}" / "2026" / "2026-W51"
    name = f"Gift_Card_Reconciliation_{store}_2026-W51.xlsx"
    path = package / "report" / name
    path.parent.mkdir(parents=True)
    path.write_bytes(content)
    (package / "weekly_manifest.json").write_text(json.dumps({
        "store": store, "period": "2026-W51", "week": {"end": WEEK.isoformat()},
        "status": outcome.status, "result_id": outcome.result_id,
        "artifacts": {"archived_workbook": {
            "relative_path": f"report/{name}", "size_bytes": len(content), "sha256": sha256(content).hexdigest(),
        }},
    }), encoding="utf-8")
    return path


def test_digest_attaches_both_verified_published_workbooks_and_the_evidence_pdf(tmp_path):
    mail = Mail()
    evidence = tmp_path / "evidence.pdf"
    evidence.write_bytes(b"evidence")
    edited = tmp_path / "edited.xlsx"
    edited.write_bytes(b"edited after publication")
    richmond = pilot.StoreOutcome("REVIEW", "Payment variance.", result_id="richmond",
                                  workbook=str(edited), evidence=[str(evidence)])
    virginia_beach = pilot.StoreOutcome("PASS", "Verified.", result_id="vb", workbook="Virginia Beach workbook")
    richmond_archive = archive_workbook(tmp_path, "9354", "Richmond", richmond, b"published Richmond workbook")
    vb_archive = archive_workbook(tmp_path, "9355", "Virginia Beach", virginia_beach, b"published VB workbook")
    results = {"9354": richmond, "9355": virginia_beach}

    assert pilot._deliver_once(mail, WEEK, results, tmp_path, operations=tmp_path) == "sent"
    assert pilot._deliver_once(mail, WEEK, results, tmp_path, operations=tmp_path) == "already_sent"
    [(_, _, body, attachments)] = mail.sent
    assert dict(attachments) == {
        richmond_archive.name: richmond_archive.read_bytes(),
        vb_archive.name: vb_archive.read_bytes(),
        evidence.name: evidence.read_bytes(),
    }
    assert "Excel workbook attached" in body
    assert "Dropbox" not in body
    assert str(edited) not in body


def test_workbook_changed_after_publication_holds_send(tmp_path):
    mail = Mail()
    richmond = pilot.StoreOutcome("PASS", "Verified.", result_id="richmond", workbook="original.xlsx")
    archive = archive_workbook(tmp_path, "9354", "Richmond", richmond, b"published workbook")
    archive.write_bytes(b"tampered workbook.")

    with pytest.raises(ValueError, match="failed attachment verification"):
        pilot._deliver_once(mail, WEEK, {"9354": richmond}, tmp_path, operations=tmp_path)

    assert mail.sent == []
    assert not (tmp_path / "delivery-aol-workbooks.json").exists()


def test_uncertain_digest_is_not_sent_twice(tmp_path):
    mail = Mail(uncertain=True)
    outcomes = {"9354": pilot.StoreOutcome("WAITING", "Missing Darden Activity email.")}
    with pytest.raises(RuntimeError, match="Response unavailable"):
        pilot._deliver_once(mail, WEEK, outcomes, tmp_path, operations=tmp_path)

    assert pilot._deliver_once(mail, WEEK, outcomes, tmp_path, operations=tmp_path) == "held_prior_send_uncertain"
    assert len(mail.sent) == 1


def test_workbook_delivery_has_a_separate_receipt_from_the_earlier_link_digest(tmp_path):
    prior_delivery = tmp_path / "delivery-aol.json"
    prior_delivery.write_text('{"state": "sent", "message_id": "old-aol-link-delivery"}', encoding="utf-8")
    mail = Mail()
    result = {"9354": pilot.StoreOutcome("PASS", "Verified report.")}

    assert pilot._deliver_once(mail, WEEK, result, tmp_path, operations=tmp_path) == "sent"
    assert mail.sent[0][0] == "gift-card-weekly-aol-workbooks-2026-12-20"
    assert (tmp_path / "delivery-aol-workbooks.json").is_file()
    assert json.loads(prior_delivery.read_text(encoding="utf-8"))["message_id"] == "old-aol-link-delivery"


def test_confirmed_closures_are_bound_to_the_recorded_week_and_store(tmp_path):
    evidence = tmp_path / "confirmed-closures.json"
    document = {"week_end": WEEK.isoformat(), "closures": [
        {"store": "9354", "business_date": "2026-12-18", "confirmed_by": "operator"},
    ]}
    evidence.write_text(json.dumps(document), encoding="utf-8")
    assert pilot._confirmed_closed_dates(tmp_path, WEEK) == {"9354": frozenset({date(2026, 12, 18)})}
    document["closures"][0]["business_date"] = "2026-12-21"
    evidence.write_text(json.dumps(document), encoding="utf-8")
    with pytest.raises(ValueError, match="exact reporting week"):
        pilot._confirmed_closed_dates(tmp_path, WEEK)
