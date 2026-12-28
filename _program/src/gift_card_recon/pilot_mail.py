"""Mail transport for the local Gift Card pilot and its existing AOL bridge."""

from __future__ import annotations

import base64
import binascii
import hashlib
import json
import os
import re
import subprocess
import sys
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from datetime import date, timedelta
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import getaddresses
from pathlib import Path
from typing import Any


VENDOR = "rpabot@darden.com"
STORES = {"9354", "9355"}
OLE_HEADER = bytes.fromhex("d0cf11e0a1b11ae1")
MAX_SOURCE_BYTES = 4 * 1024 * 1024
MAX_DELIVERY_BYTES = 16 * 1024 * 1024
MAX_CANDIDATES = 20
AOL_RECEIPT_UID_WINDOW = 1000
DELIVERY_MIME_TYPES = {
    ".html": ("text", "html"),
    ".pdf": ("application", "pdf"),
    ".xlsx": ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
}


class PilotMailError(RuntimeError):
    """The operation cannot safely establish the mail result."""


@dataclass(frozen=True)
class MailAttachment:
    store: str
    period: date
    message_id: str
    attachment_id: str
    filename: str
    content: bytes
    unread: bool


@dataclass(frozen=True)
class _SentDelivery:
    message_id: str
    rfc_id: str
    digest: str


class GiftCardPilotMail:
    """Invoke mail operations with the pinned dependencies of the active bridge."""

    def __init__(self, bridge_python: Path, *, allow_mark_read: bool = False, allow_send: bool = False) -> None:
        self._python = bridge_python
        self._allow_mark_read = allow_mark_read
        self._allow_send = allow_send

    def find_activity(self, store: str, period: date) -> list[MailAttachment]:
        _activity_names(store, period)
        items = self._request("find_activity", store=store, period=period.isoformat())
        return [
            MailAttachment(store, period, item["message_id"], item["attachment_id"], item["filename"],
                           _decode(item["content"], MAX_SOURCE_BYTES), item["unread"])
            for item in items
        ]

    def mark_read(self, attachment: MailAttachment) -> None:
        """Run after the caller has durably staged this exact attachment."""
        if not self._allow_mark_read:
            raise PilotMailError("This pilot session cannot mark source messages read.")
        if attachment.unread:
            self._request("mark_read", store=attachment.store, period=attachment.period.isoformat(),
                          message_id=attachment.message_id, attachment_id=attachment.attachment_id,
                          digest=hashlib.sha256(attachment.content).hexdigest())

    def validate_delivery(self) -> None:
        """Verify the Gmail sender, AOL destination and Sent lookup through reads."""
        self._request("validate_delivery")

    def find_delivery(self, delivery_key: str) -> str | None:
        return self._request("find_delivery", delivery_key=_validate_delivery_key(delivery_key))

    def find_aol_delivery(self, delivery_key: str) -> bool:
        """Check recent AOL Inbox headers without changing flags."""
        return self._request("find_aol_delivery", delivery_key=_validate_delivery_key(delivery_key))

    def send_delivery(self, delivery_key: str, subject: str, body: str, attachments: Iterable[Path] = ()) -> str:
        if not self._allow_send:
            raise PilotMailError("This pilot session cannot send report emails.")
        return self._request("send_delivery", delivery_key=_validate_delivery_key(delivery_key),
                             subject=subject, body=body, files=_delivery_files(attachments))

    def _request(self, operation: str, **data: Any) -> Any:
        try:
            result = subprocess.run(
                [str(self._python), "-I", "-B", str(Path(__file__).resolve()), operation],
                input=json.dumps(data), text=True, encoding="utf-8", capture_output=True,
                timeout=180, check=False,
            )
            response = json.loads(result.stdout)
        except (OSError, subprocess.TimeoutExpired, ValueError) as exc:
            raise PilotMailError(f"Mail operation {operation} did not return a verified response.") from exc
        if isinstance(response, dict) and "error" in response:
            raise PilotMailError(response["error"])
        if result.returncode != 0 or not isinstance(response, dict) or "value" not in response:
            raise PilotMailError(f"Mail operation {operation} failed.")
        return response["value"]


def open_pilot_mail(*, allow_mark_read: bool = False, allow_send: bool = False) -> GiftCardPilotMail:
    sync_home = os.environ.get("AOL_GMAIL_SYNC_HOME")
    local_appdata = os.environ.get("LOCALAPPDATA")
    if not sync_home and not local_appdata:
        raise PilotMailError("The local AOL bridge runtime is unavailable.")
    root = Path(sync_home) if sync_home else Path(local_appdata) / "AolToGmailSync"
    try:
        pointer = json.loads((root / "current-release.json").read_text(encoding="utf-8-sig"))
        release_id = pointer["release_id"]
        wheel_digest = pointer["wheel_sha256"]
        if (pointer["schema_version"] != 1 or not re.fullmatch(r"release-[a-f0-9]{20}", release_id)
                or not re.fullmatch(r"[a-f0-9]{64}", wheel_digest)):
            raise ValueError("Invalid release selector")
        release = root / "releases" / release_id
        ready = json.loads((release / "ready.json").read_text(encoding="utf-8-sig"))
        if ready["release_id"] != release_id or ready["wheel_sha256"] != wheel_digest:
            raise ValueError("Release receipt does not match the selector")
        python = release / "venv" / "Scripts" / "python.exe"
        if not python.is_file():
            raise ValueError("Release Python not installed")
    except (OSError, ValueError, TypeError, KeyError) as exc:
        raise PilotMailError("The active AOL bridge release could not be verified.") from exc
    return GiftCardPilotMail(python, allow_mark_read=allow_mark_read, allow_send=allow_send)


def _activity_names(store: str, period: date) -> tuple[str, str]:
    if store not in STORES or period.weekday() != 6:
        raise PilotMailError("Gift Card activities require store 9354 or 9355 and a Sunday week ending.")
    start = period - timedelta(days=6)
    subject = f"Gift Card Activity For Restaurant Number {store} for {start:%m/%d/%Y} - {period:%m/%d/%Y}"
    return subject, f"{period:%m.%d.%Y} {store} Gift Card Activity.xls"


def _decode(value: str, max_size: int) -> bytes:
    if not isinstance(value, str) or len(value) > (max_size + 2) // 3 * 4:
        raise PilotMailError("Mail data exceeds the expected size limit.")
    try:
        content = base64.b64decode(value + "=" * (-len(value) % 4), altchars=b"-_", validate=True)
    except (ValueError, binascii.Error) as exc:
        raise PilotMailError("Mail returned an invalid attachment encoding.") from exc
    if not content or len(content) > max_size:
        raise PilotMailError("Mail returned an invalid attachment size.")
    return content


def _encode(content: bytes) -> str:
    return base64.urlsafe_b64encode(content).decode("ascii")


def _list_ids(service: Any, query: str) -> Iterator[str]:
    page = None
    seen = set()
    pages = set()
    while True:
        response = service.users().messages().list(userId="me", q=query, maxResults=MAX_CANDIDATES,
                                                   pageToken=page, includeSpamTrash=False).execute(num_retries=2)
        for item in response.get("messages", ()):
            message_id = item["id"]
            if message_id not in seen:
                seen.add(message_id)
                if len(seen) > MAX_CANDIDATES:
                    raise PilotMailError("Mail search exceeded the expected candidate limit.")
                yield message_id
        next_page = response.get("nextPageToken")
        if not next_page:
            return
        if next_page in pages or len(pages) >= MAX_CANDIDATES or not response.get("messages"):
            raise PilotMailError("Mail search returned incomplete pagination.")
        pages.add(next_page)
        page = next_page


def _header(payload: dict, name: str) -> str:
    values = [entry["value"] for entry in payload.get("headers", ()) if entry["name"].lower() == name.lower()]
    return values[0] if len(values) == 1 else ""


def _has_one_address(header: str, address: str) -> bool:
    try:
        addresses = getaddresses([header])
    except ValueError:
        return False
    return len(addresses) == 1 and addresses[0][1].casefold() == address.casefold()


def _parts(part: dict) -> Iterator[dict]:
    yield part
    for child in part.get("parts", ()):
        yield from _parts(child)


def _get_activity(service: Any, message_id: str, store: str, period: date) -> tuple[dict, dict] | None:
    subject, name = _activity_names(store, period)
    messages = service.users().messages()
    message = messages.get(userId="me", id=message_id, format="full",
                           fields="id,labelIds,payload").execute(num_retries=2)
    payload = message.get("payload", {})
    labels = message.get("labelIds", ())
    if (message.get("id") != message_id or {"SPAM", "TRASH", "DRAFT", "SENT"}.intersection(labels)
            or not _has_one_address(_header(payload, "From"), VENDOR) or _header(payload, "Subject") != subject):
        return None
    attachments = [part for part in _parts(payload) if str(part.get("filename", "")).lower().endswith(".xls")]
    if len(attachments) != 1 or attachments[0]["filename"] != name:
        raise PilotMailError("An exact vendor message did not contain exactly one expected .xls attachment.")
    part = attachments[0]
    part_id = part.get("partId")
    if not isinstance(part_id, str):
        raise PilotMailError("Gmail did not provide a MIME part identity for the Activity attachment.")
    body = part.get("body", {})
    size = body.get("size", 0)
    if not isinstance(size, int) or not len(OLE_HEADER) < size <= MAX_SOURCE_BYTES:
        raise PilotMailError("The weekly Activity attachment has an invalid size.")
    attachment_id = body.get("attachmentId")
    raw = (messages.attachments().get(userId="me", messageId=message_id, id=attachment_id)
           .execute(num_retries=2) if attachment_id else body)
    content = _decode(raw.get("data"), MAX_SOURCE_BYTES)
    if size != len(content) or not content.startswith(OLE_HEADER):
        raise PilotMailError("The weekly Activity attachment is not the expected intact Excel .xls file.")
    # Gmail attachment download tokens can change when the same message is fetched again.
    item = {"message_id": message_id, "attachment_id": "part:" + part_id,
            "filename": name, "content": _encode(content), "unread": "UNREAD" in labels}
    return item, payload


def _find_activity(service: Any, store: str, period: date) -> list[dict]:
    subject, name = _activity_names(store, period)
    query = f'from:{VENDOR} subject:"{subject}" has:attachment filename:"{name}" -in:trash -in:spam'
    matches = []
    for message_id in _list_ids(service, query):
        activity = _get_activity(service, message_id, store, period)
        if activity:
            matches.append(activity[0])
    return matches


def _profile(service: Any) -> str:
    result = service.users().getProfile(userId="me", fields="emailAddress").execute(num_retries=2)
    address = result.get("emailAddress", "")
    if not re.fullmatch(r"[A-Za-z0-9._+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", address):
        raise PilotMailError("The authorized Gmail mailbox identity could not be verified.")
    return address.casefold()


def _aol_recipient(config: dict) -> str:
    address = config["aol"].get("email", "")
    if (not isinstance(address, str) or not re.fullmatch(r"[A-Za-z0-9._+\-]+@aol\.com", address, re.IGNORECASE)
            or config["aol"].get("imap_server", "").casefold() != "imap.aol.com"
            or config["aol"].get("imap_port") != 993):
        raise PilotMailError("The authorized AOL Inbox identity could not be verified.")
    return address.casefold()


def _validate_delivery_key(delivery_key: str) -> str:
    if not isinstance(delivery_key, str) or not 1 <= len(delivery_key) <= 1000:
        raise PilotMailError("The report delivery key is missing or invalid.")
    return delivery_key


def _delivery_identity(delivery_key: str, sender: str, recipient: str) -> tuple[str, str]:
    identity = json.dumps([_validate_delivery_key(delivery_key), sender.casefold(), recipient.casefold()])
    digest = hashlib.sha256(identity.encode()).hexdigest()
    return f"<gift-card-pilot-{digest}@{sender.split('@', 1)[1]}>", digest


def _find_sent_delivery(service: Any, sender: str, recipient: str, delivery_key: str) -> _SentDelivery | None:
    rfc_id, digest = _delivery_identity(delivery_key, sender, recipient)
    ids = set(_list_ids(service, f"in:sent rfc822msgid:{rfc_id}"))
    week = re.fullmatch(r"gift-card-weekly-aol-(?:workbooks-)?(\d{4}-\d{2}-\d{2})", delivery_key)
    subject = None
    if week:
        week_end = week[1]
        subject = f"Gift Card Reconciliation | Week ending {week_end}"
        # Gmail can replace the RFC Message-ID on delivery. The digest and
        # exact route still distinguish the report from other weekly subjects.
        ids.update(_list_ids(service, f'in:sent to:{recipient} subject:"Gift Card Reconciliation" '
                                     f'subject:"Week ending {week_end}"'))
    matches = []
    for message_id in sorted(ids):
        result = service.users().messages().get(
            userId="me", id=message_id, format="metadata", fields="id,labelIds,payload(headers)",
            metadataHeaders=["Message-ID", "From", "To", "Cc", "Bcc", "X-Gift-Card-Delivery-Key", "Subject"],
        ).execute(num_retries=2)
        headers = result.get("payload", {})
        actual_id = _header(headers, "Message-ID")
        delivery_headers = [entry["value"] for entry in headers.get("headers", ())
                            if entry["name"].casefold() == "x-gift-card-delivery-key"]
        if digest not in delivery_headers and actual_id != rfc_id:
            continue
        if (result.get("id") == message_id and "SENT" in result.get("labelIds", ())
                and delivery_headers == [digest] and (subject is None or _header(headers, "Subject") == subject)
                and re.fullmatch(r"<[A-Za-z0-9.!#$%&'*+\-/=?^_`{|}~]+@[A-Za-z0-9.-]+>", actual_id)
                and _has_one_address(_header(headers, "From"), sender)
                and _has_one_address(_header(headers, "To"), recipient)
                and not any(entry["name"].casefold() in {"cc", "bcc"} for entry in headers.get("headers", ()))):
            matches.append(_SentDelivery(message_id, actual_id, digest))
        else:
            raise PilotMailError("The Sent item for this delivery key could not be verified.")
    if len(matches) > 1:
        raise PilotMailError("More than one Sent item has the report delivery identity.")
    return matches[0] if matches else None


def _find_delivery(service: Any, sender: str, recipient: str, delivery_key: str) -> str | None:
    sent = _find_sent_delivery(service, sender, recipient, delivery_key)
    return sent.message_id if sent else None


def _aol_client(config: dict, recipient: str) -> Any:
    from aol_gmail_sync.bridge.imap_aol import AolImapClient
    from aol_gmail_sync.shared.secrets import decrypt_secret

    aol = config["aol"]
    return AolImapClient(aol["imap_server"], aol["imap_port"], recipient, decrypt_secret(aol["app_password_encrypted"]))


def _find_aol_delivery(client: Any, sender: str, recipient: str, sent: _SentDelivery) -> bool:
    inbox = client.select_folder("INBOX")
    if inbox.uidnext is None:
        raise PilotMailError("AOL did not provide a verified Inbox UID range.")
    if inbox.uidnext <= 1:
        return False
    uids = client.search_uid_range(max(1, inbox.uidnext - AOL_RECEIPT_UID_WINDOW), inbox.uidnext - 1)
    message_ids = client.fetch_header_values_many(uids, "Message-ID")
    if set(message_ids) != set(uids):
        raise PilotMailError("AOL returned incomplete headers for the recent Inbox search.")
    matches = [uid for uid, values in message_ids.items() if values == [sent.rfc_id]]
    if not matches:
        return False
    if len(matches) != 1:
        raise PilotMailError("More than one recent AOL Inbox message has the report delivery identity.")
    uid = matches[0]
    fields = {name: client.fetch_header_values_many([uid], name).get(uid, [])
              for name in ("From", "To", "Cc", "Bcc", "X-Gift-Card-Delivery-Key")}
    if (len(fields["From"]) != 1 or not _has_one_address(fields["From"][0], sender)
            or len(fields["To"]) != 1 or not _has_one_address(fields["To"][0], recipient)
            or fields["Cc"] or fields["Bcc"] or fields["X-Gift-Card-Delivery-Key"] != [sent.digest]):
        raise PilotMailError("The AOL Inbox item for this delivery key could not be verified.")
    return True


def _delivery_files(paths: Iterable[Path]) -> list[dict]:
    files = []
    remaining = MAX_DELIVERY_BYTES
    for path in map(Path, paths):
        if path.suffix.lower() not in DELIVERY_MIME_TYPES or not 0 < path.stat().st_size <= remaining:
            raise PilotMailError("Report attachments must be HTML, PDF, or XLSX files within the delivery size limit.")
        with path.open("rb") as handle:
            content = handle.read(remaining + 1)
        if not 0 < len(content) <= remaining:
            raise PilotMailError("Report attachments changed size or exceed the delivery limit.")
        remaining -= len(content)
        files.append({"name": path.name, "content": _encode(content)})
    return files


def _send_delivery(service: Any, sender: str, recipient: str, delivery_key: str, subject: str,
                   body: str, files: list[dict]) -> str:
    already_sent = _find_delivery(service, sender, recipient, delivery_key)
    if already_sent:
        return already_sent
    rfc_id, digest = _delivery_identity(delivery_key, sender, recipient)
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = sender
    message["To"] = recipient
    message["Subject"] = subject
    message["Message-ID"] = rfc_id
    message["X-Gift-Card-Delivery-Key"] = digest
    message.set_content(body)
    remaining = MAX_DELIVERY_BYTES
    for item in files:
        name = item["name"]
        suffix = Path(name).suffix.lower()
        if suffix not in DELIVERY_MIME_TYPES or not re.fullmatch(r"[^\\/\x00-\x1f\x7f]+", name):
            raise PilotMailError("A report attachment has an invalid type or filename.")
        content = _decode(item["content"], remaining)
        remaining -= len(content)
        maintype, subtype = DELIVERY_MIME_TYPES[suffix]
        message.add_attachment(content, maintype=maintype, subtype=subtype, filename=name)
    sent = service.users().messages().send(userId="me", body={"raw": _encode(message.as_bytes())}).execute(num_retries=0)
    if not sent.get("id"):
        raise PilotMailError("Gmail did not confirm the report send. Check Sent before any retry.")
    return sent["id"]


def _mark_read(reader: Any, writer: Any, config: dict, state_path: Path, *, store: str, period: date,
               message_id: str, attachment_id: str, digest: str) -> None:
    from aol_gmail_sync.bridge.imap_aol import AolImapClient
    from aol_gmail_sync.bridge.reader_contract import open_state_checks
    from aol_gmail_sync.shared.secrets import decrypt_secret

    match = _get_activity(reader.service, message_id, store, period)
    if not match:
        raise PilotMailError("The staged source message no longer matches the exact vendor report.")
    item, gmail_headers = match
    if item["attachment_id"] != attachment_id or hashlib.sha256(_decode(item["content"], MAX_SOURCE_BYTES)).hexdigest() != digest:
        raise PilotMailError("The mail attachment no longer matches the staged bytes.")
    with_state = open_state_checks(state_path)
    try:
        row = with_state.lookup_by_gmail_ids([message_id]).get(message_id)
    finally:
        with_state.close()
    original_id = _header(gmail_headers, "Message-ID").strip()
    if (row is None or row.status != "imported" or row.folder.casefold() != "inbox" or not original_id
            or row.message_id != original_id or _header(gmail_headers, "X-AOL-Gmail-Sync") != "true"
            or _header(gmail_headers, "X-AOL-Original-Folder").casefold() != row.folder.casefold()
            or _header(gmail_headers, "X-AOL-Original-UIDVALIDITY") != row.uidvalidity
            or _header(gmail_headers, "X-AOL-Original-UID") != str(row.uid)):
        raise PilotMailError("The exact Gmail message could not be matched to its authoritative AOL Inbox entry.")
    aol = config["aol"]
    secret = decrypt_secret(aol["app_password_encrypted"])
    subject, filename = _activity_names(store, period)
    with AolImapClient(aol["imap_server"], int(aol["imap_port"]), aol["email"], secret) as client:
        if client.select_folder("INBOX").uidvalidity != row.uidvalidity:
            raise PilotMailError("AOL reported a different Inbox UID namespace. Source flags were not changed.")
        raw, flags = client.fetch_message_with_flags(row.uid)
        message = BytesParser(policy=policy.default).parsebytes(raw)
        attachments = [part for part in message.iter_attachments() if part.get_filename() == filename]
        if (str(message.get("Message-ID", "")).strip() != original_id or str(message.get("Subject", "")) != subject
                or not _has_one_address(str(message.get("From", "")), VENDOR) or len(attachments) != 1
                or hashlib.sha256(attachments[0].get_payload(decode=True) or b"").hexdigest() != digest):
            raise PilotMailError("AOL source email no longer matches the exact staged report.")
        if "\\Seen" not in flags:
            conn = client.conn
            # The bridge otherwise calls IMAP CLOSE on exit. After a writable
            # selection, logout must not expunge unrelated deleted messages.
            client._write_selected = True
            result, _ = conn.select("INBOX", readonly=False)
            _, uidvalidity = conn.response("UIDVALIDITY")
            if result != "OK" or uidvalidity != [row.uidvalidity.encode("ascii")]:
                raise PilotMailError("AOL write selection did not preserve the verified Inbox UID namespace.")
            result, _ = conn.uid("STORE", str(row.uid), "+FLAGS.SILENT", r"(\Seen)")
            if result != "OK" or "\\Seen" not in client.fetch_flags_many([row.uid]).get(row.uid, set()):
                raise PilotMailError("AOL read status could not be verified.")
    if "UNREAD" in writer.get_message_label_ids(message_id):
        writer.set_unread(message_id, False)
    if "UNREAD" in writer.get_message_label_ids(message_id):
        raise PilotMailError("Gmail read status could not be verified.")


def _run(operation: str, data: dict) -> Any:
    from aol_gmail_sync.bridge.gmail_api import CLEANUP_SCOPES, GmailImporter, token_has_scopes
    from aol_gmail_sync.bridge.reader_contract import open_gmail_read_access
    from aol_gmail_sync.shared.config import load_config, resolved_paths

    config = load_config()
    paths = resolved_paths(config)
    reader = open_gmail_read_access(paths["gmail_credentials"], paths["gmail_reader_token"])
    if operation == "find_activity":
        return _find_activity(reader.service, data["store"], date.fromisoformat(data["period"]))
    sender = _profile(reader.service)
    if operation == "find_delivery":
        return _find_delivery(reader.service, sender, _aol_recipient(config), data["delivery_key"])
    if operation == "find_aol_delivery":
        recipient = _aol_recipient(config)
        sent = _find_sent_delivery(reader.service, sender, recipient, data["delivery_key"])
        if sent is None:
            return False
        with _aol_client(config, recipient) as client:
            return _find_aol_delivery(client, sender, recipient, sent)
    if operation not in {"validate_delivery", "mark_read", "send_delivery"}:
        raise PilotMailError("Unknown Gift Card mail operation.")
    if not token_has_scopes(paths["gmail_token"], CLEANUP_SCOPES):
        raise PilotMailError("The existing Gmail bridge token lacks the authorized modify scope.")
    writer = GmailImporter(paths["gmail_credentials"], paths["gmail_token"], scopes=CLEANUP_SCOPES,
                           request_timeout_seconds=30, mutation_retries=0)
    if _profile(writer.service) != sender:
        raise PilotMailError("The Gmail reader and writer authorize different mailbox identities.")
    if operation == "mark_read":
        data["period"] = date.fromisoformat(data["period"])
        return _mark_read(reader, writer, config, paths["state"], **data)
    recipient = _aol_recipient(config)
    with _aol_client(config, recipient) as client:
        client.select_folder("INBOX")
    if operation == "validate_delivery":
        _find_delivery(writer.service, sender, recipient, "weekly-gift-card-pilot-authorization-check")
        return None
    return _send_delivery(writer.service, sender, recipient, **data)


if __name__ == "__main__":
    try:
        response = {"value": _run(sys.argv[1], json.load(sys.stdin))}
    except PilotMailError as exc:
        response = {"error": str(exc)}
    except Exception as exc:
        # Provider exceptions may contain request details or attachment bytes.
        response = {"error": f"The mail operation could not be verified ({type(exc).__name__})."}
    print(json.dumps(response))
