import base64
import hashlib
import subprocess
from datetime import date
from email import policy
from email.parser import BytesParser
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from gift_card_recon import pilot_mail as mail


PERIOD = date(2026, 12, 27)
ADDRESS = "owner@example.com"
AOL = "owner@aol.com"
ACTIVITY = mail.OLE_HEADER + b"synthetic workbook"
SUBJECT = "Gift Card Activity For Restaurant Number 9354 for 12/21/2026 - 12/27/2026"
FILENAME = "12.27.2026 9354 Gift Card Activity.xls"


def activity_message(*, sender="RPA Bot <rpabot@darden.com>", subject=SUBJECT, filename=FILENAME):
    return {
        "id": "mail1", "labelIds": ["INBOX", "UNREAD"],
        "payload": {
            "headers": [{"name": "Subject", "value": subject}, {"name": "From", "value": sender}],
            "parts": [{"filename": filename, "partId": "1",
                       "body": {"size": len(ACTIVITY), "attachmentId": "attachment1"}}],
        },
    }


@pytest.mark.parametrize("wrong", [
    {"sender": "RPA Bot <rpabot@example.com>"},
    {"sender": "RPA Bot <rpabot@darden.com>, Other <other@example.com>"},
    {"subject": "Re: " + SUBJECT},
    {"subject": SUBJECT.replace("9354", "9355")},
    {"subject": SUBJECT.replace("12/27", "12/20")},
])
def test_exact_source_headers_required_before_attachment_download(wrong):
    service = MagicMock()
    messages = service.users().messages()
    messages.get.return_value.execute.return_value = activity_message(**wrong)

    assert mail._get_activity(service, "mail1", "9354", PERIOD) is None
    messages.attachments.assert_not_called()


def test_source_search_checks_identity_and_pagination():
    service = MagicMock()
    messages = service.users().messages()
    messages.list.return_value.execute.side_effect = [
        {"messages": [{"id": "mail1"}], "nextPageToken": "next"},
        {"messages": [{"id": "mail1"}]},
    ]
    messages.get.return_value.execute.return_value = activity_message()
    get_attachment = messages.attachments().get
    get_attachment.return_value.execute.return_value = {"data": mail._encode(ACTIVITY)}

    assert mail._find_activity(service, "9354", PERIOD) == [{
        "message_id": "mail1", "attachment_id": "part:1", "filename": FILENAME,
        "content": mail._encode(ACTIVITY), "unread": True,
    }]
    get_attachment.assert_called_once_with(userId="me", messageId="mail1", id="attachment1")
    assert SUBJECT in messages.list.call_args.kwargs["q"]
    assert FILENAME in messages.list.call_args.kwargs["q"]
    assert messages.list.call_args.kwargs["pageToken"] == "next"


def test_persisted_attachment_identity_uses_part_across_rotating_gmail_tokens():
    service = MagicMock()
    messages = service.users().messages()
    first = activity_message()
    second = activity_message()
    second["payload"]["parts"][0]["body"]["attachmentId"] = "new-token"
    messages.get.return_value.execute.side_effect = [first, second]
    messages.attachments().get.return_value.execute.return_value = {"data": mail._encode(ACTIVITY)}

    a, _ = mail._get_activity(service, "mail1", "9354", PERIOD)
    b, _ = mail._get_activity(service, "mail1", "9354", PERIOD)
    assert a == b
    assert messages.attachments().get.call_args.kwargs["id"] == "new-token"


def test_wrong_attachment_filename_and_non_excel_bytes_are_rejected():
    service = MagicMock()
    messages = service.users().messages()
    read_message = messages.get.return_value.execute
    read_message.return_value = activity_message(filename="../" + FILENAME)
    with pytest.raises(mail.PilotMailError, match="expected .xls"):
        mail._get_activity(service, "mail1", "9354", PERIOD)

    read_message.return_value = activity_message()
    messages.attachments().get.return_value.execute.return_value = {"data": mail._encode(b"x" * len(ACTIVITY))}
    with pytest.raises(mail.PilotMailError, match="intact Excel"):
        mail._get_activity(service, "mail1", "9354", PERIOD)


def test_dry_run_transport_cannot_mutate_mail(monkeypatch):
    client = mail.GiftCardPilotMail(Path("not-accessed.exe"))
    request = MagicMock()
    monkeypatch.setattr(client, "_request", request)
    attachment = mail.MailAttachment("9354", PERIOD, "mail1", "att1", FILENAME, ACTIVITY, True)

    with pytest.raises(mail.PilotMailError, match="cannot mark"):
        client.mark_read(attachment)
    with pytest.raises(mail.PilotMailError, match="cannot send"):
        client.send_delivery("weekly-9354", SUBJECT, "body")
    request.assert_not_called()


def test_mark_read_accepts_only_unread_candidate_and_submits_exact_hash(monkeypatch):
    client = mail.GiftCardPilotMail(Path("not-accessed.exe"), allow_mark_read=True)
    request = MagicMock()
    monkeypatch.setattr(client, "_request", request)
    client.mark_read(mail.MailAttachment("9354", PERIOD, "read", "att0", FILENAME, ACTIVITY, False))
    client.mark_read(mail.MailAttachment("9354", PERIOD, "unread", "att1", FILENAME, ACTIVITY, True))

    request.assert_called_once_with("mark_read", store="9354", period="2026-12-27", message_id="unread",
                                    attachment_id="att1", digest=hashlib.sha256(ACTIVITY).hexdigest())


def test_sender_has_one_verified_recipient_and_will_not_replay(tmp_path):
    service = MagicMock()
    messages = service.users().messages()
    messages.list.return_value.execute.return_value = {}
    messages.send.return_value.execute.return_value = {"id": "sent-id"}
    attachments = {
        "Richmond.xlsx": ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", b"richmond"),
        "Virginia Beach.xlsx": ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", b"virginia beach"),
        "summary.pdf": ("application/pdf", b"pdf evidence"),
        "summary.html": ("text/html", b"<p>Synthetic report</p>"),
    }
    for name, (_, content) in attachments.items():
        (tmp_path / name).write_bytes(content)
    files = mail._delivery_files(tmp_path / name for name in attachments)

    assert mail._send_delivery(service, ADDRESS, AOL, "run-1", "Gift Card summary", "Report attached", files) == "sent-id"
    sent = messages.send.call_args.kwargs
    wire_message = BytesParser(policy=policy.default).parsebytes(base64.urlsafe_b64decode(sent["body"]["raw"]))
    assert sent["userId"] == "me"
    assert wire_message["From"] == ADDRESS
    assert wire_message["To"] == AOL
    assert wire_message["Cc"] is None and wire_message["Bcc"] is None
    assert wire_message["Message-ID"] == mail._delivery_identity("run-1", ADDRESS, AOL)[0]
    assert {part.get_filename(): (part.get_content_type(), part.get_payload(decode=True))
            for part in wire_message.iter_attachments()} == attachments
    messages.send.return_value.execute.assert_called_once_with(num_retries=0)


def test_verified_sent_item_suppresses_duplicate_send():
    service = MagicMock()
    messages = service.users().messages()
    rfc_id, digest = mail._delivery_identity("run-1", ADDRESS, AOL)
    messages.list.return_value.execute.return_value = {"messages": [{"id": "sent-id"}]}
    messages.get.return_value.execute.return_value = {
        "id": "sent-id", "labelIds": ["SENT"],
        "payload": {"headers": [{"name": k, "value": v} for k, v in {
            "From": ADDRESS, "To": AOL, "Message-ID": rfc_id, "X-Gift-Card-Delivery-Key": digest,
        }.items()]},
    }

    assert mail._send_delivery(service, ADDRESS, AOL, "run-1", "Gift Card summary", "Report attached", []) == "sent-id"
    messages.send.assert_not_called()


def test_delivery_identity_and_sent_lookup_require_exact_aol_recipient():
    service = MagicMock()
    messages = service.users().messages()
    rfc_id, digest = mail._delivery_identity("run-1", ADDRESS, AOL)
    assert (rfc_id, digest) != mail._delivery_identity("run-1", ADDRESS, ADDRESS)
    messages.list.return_value.execute.return_value = {"messages": [{"id": "sent-id"}]}
    messages.get.return_value.execute.return_value = {
        "id": "sent-id", "labelIds": ["SENT"],
        "payload": {"headers": [{"name": k, "value": v} for k, v in {
            "From": ADDRESS, "To": ADDRESS, "Message-ID": rfc_id, "X-Gift-Card-Delivery-Key": digest,
        }.items()]},
    }

    with pytest.raises(mail.PilotMailError, match="could not be verified"):
        mail._find_delivery(service, ADDRESS, AOL, "run-1")


@pytest.mark.parametrize("key_prefix, other_prefix", [
    ("gift-card-weekly-aol-", "gift-card-weekly-aol-workbooks-"),
    ("gift-card-weekly-aol-workbooks-", "gift-card-weekly-aol-"),
])
def test_weekly_sent_search_uses_verified_digest_when_gmail_rewrites_message_id(key_prefix, other_prefix):
    service = MagicMock()
    messages = service.users().messages()
    key = key_prefix + "2026-12-27"
    _, digest = mail._delivery_identity(key, ADDRESS, AOL)
    _, other_digest = mail._delivery_identity(other_prefix + "2026-12-27", ADDRESS, AOL)
    assert digest != other_digest
    actual_id = "<provider+assigned=123@mail.gmail.com>"
    subject = "Gift Card Reconciliation | Week ending 2026-12-27"
    messages.list.return_value.execute.side_effect = [
        {}, {"messages": [{"id": "other-same-subject"}, {"id": "sent-id"}]},
    ]
    expected = {"From": ADDRESS, "To": AOL, "Message-ID": actual_id, "Subject": subject,
                "X-Gift-Card-Delivery-Key": digest}
    messages.get.return_value.execute.side_effect = [
        {"id": "other-same-subject", "labelIds": ["SENT"], "payload": {"headers": [
            {"name": "Subject", "value": subject}, {"name": "To", "value": AOL},
            {"name": "From", "value": ADDRESS}, {"name": "Message-ID", "value": "<other@mail.gmail.com>"},
            {"name": "X-Gift-Card-Delivery-Key", "value": other_digest},
        ]}},
        {"id": "sent-id", "labelIds": ["SENT"], "payload": {"headers": [
            {"name": name, "value": value} for name, value in expected.items()
        ]}},
    ]

    sent = mail._find_sent_delivery(service, ADDRESS, AOL, key)
    assert sent == mail._SentDelivery("sent-id", actual_id, digest)
    assert f'to:{AOL} subject:"Gift Card Reconciliation" subject:"Week ending 2026-12-27"' in (
        messages.list.call_args.kwargs["q"]
    )


@pytest.mark.parametrize("key", ["gift-card-weekly-aol-2026-12-27", "gift-card-weekly-aol-workbooks-2026-12-27"])
def test_two_deliveries_with_same_verified_digest_block_replay(key):
    service = MagicMock()
    messages = service.users().messages()
    _, digest = mail._delivery_identity(key, ADDRESS, AOL)
    subject = "Gift Card Reconciliation | Week ending 2026-12-27"
    messages.list.return_value.execute.side_effect = [
        {"messages": [{"id": "id1"}]}, {"messages": [{"id": "id1"}, {"id": "id2"}]},
    ]
    messages.get.return_value.execute.side_effect = [
        {"id": message_id, "labelIds": ["SENT"], "payload": {"headers": [
            {"name": name, "value": value} for name, value in {
                "From": ADDRESS, "To": AOL, "Message-ID": f"<{message_id}@mail.gmail.com>",
                "Subject": subject, "X-Gift-Card-Delivery-Key": digest,
            }.items()
        ]}}
        for message_id in ("id1", "id2")
    ]

    with pytest.raises(mail.PilotMailError, match="More than one Sent item"):
        mail._send_delivery(service, ADDRESS, AOL, key, subject, "body", [])
    messages.send.assert_not_called()


def test_configured_aol_mailbox_must_be_one_authorized_address():
    config = {"aol": {"email": "Owner@AOL.COM", "imap_server": "imap.aol.com", "imap_port": 993}}
    assert mail._aol_recipient(config) == AOL
    config["aol"]["email"] += ", another@aol.com"
    with pytest.raises(mail.PilotMailError, match="identity could not be verified"):
        mail._aol_recipient(config)


def test_aol_receipt_looks_up_exact_message_in_recent_inbox_with_header_reads():
    client = MagicMock()
    client.select_folder.return_value = SimpleNamespace(uidnext=1042)
    client.search_uid_range.return_value = [1038, 1041]
    _, digest = mail._delivery_identity("run-1", ADDRESS, AOL)
    rfc_id = "<provider+assigned=123@mail.gmail.com>"
    sent = mail._SentDelivery("sent-id", rfc_id, digest)
    client.fetch_header_values_many.side_effect = [
        {1038: ["<unrelated@example.com>"], 1041: [rfc_id]},
        {1041: [ADDRESS]}, {1041: [AOL]}, {1041: []}, {1041: []}, {1041: [digest]},
    ]

    assert mail._find_aol_delivery(client, ADDRESS, AOL, sent)
    client.select_folder.assert_called_once_with("INBOX")
    client.search_uid_range.assert_called_once_with(42, 1041)
    client.conn.assert_not_called()


def test_bridge_timeout_does_not_return_provider_output(monkeypatch):
    client = mail.GiftCardPilotMail(Path("not-accessed.exe"))
    run = MagicMock(side_effect=subprocess.TimeoutExpired(["untrusted"], 10, output="sensitive body"))
    monkeypatch.setattr(mail.subprocess, "run", run)

    with pytest.raises(mail.PilotMailError, match="did not return a verified response") as error:
        client.find_delivery("run-1")
    assert "sensitive body" not in str(error.value)
    assert run.call_args.args[0][1:3] == ["-I", "-B"]
