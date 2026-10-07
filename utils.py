import os
import re
import sqlite3
import hashlib
import json
import tempfile
from pathlib import Path
from datetime import datetime, timezone
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import format_datetime, formataddr, parseaddr, parsedate_to_datetime

BASE_DIR = os.path.expanduser("~/email_backup")
DB_PATH  = os.path.join(BASE_DIR, "backup.db")
EXPORT_EXTENSION = ".eml"


def init_db():
    os.makedirs(BASE_DIR, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.execute("""
        CREATE TABLE IF NOT EXISTS emails (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            hash         TEXT UNIQUE,
            date         TEXT,
            sender       TEXT,
            subject      TEXT,
            filepath     TEXT,
            backed_up_at TEXT
        )
    """)
    _ensure_archive_schema(con)
    con.commit()
    return con


def email_hash(date_str, sender, subject):
    key = f"{date_str}|{sender}|{subject}"
    return hashlib.sha256(key.encode()).hexdigest()


def is_backed_up(con, hash_val):
    row = con.execute("SELECT 1 FROM emails WHERE hash = ?", (hash_val,)).fetchone()
    return row is not None


def get_backup_filepath(con, hash_val):
    row = con.execute("SELECT filepath FROM emails WHERE hash = ?", (hash_val,)).fetchone()
    return row[0] if row else None


def record_backup(con, hash_val, date_str, sender, subject, filepath):
    con.execute(
        "INSERT INTO emails (hash, date, sender, subject, filepath, backed_up_at) VALUES (?,?,?,?,?,?)",
        (hash_val, date_str, sender, subject, filepath, datetime.now().isoformat())
    )
    con.commit()


def update_backup_filepath(con, hash_val, date_str, sender, subject, filepath):
    con.execute(
        """
        UPDATE emails
        SET date = ?, sender = ?, subject = ?, filepath = ?, backed_up_at = ?
        WHERE hash = ?
        """,
        (date_str, sender, subject, filepath, datetime.now().isoformat(), hash_val)
    )
    con.commit()


def get_stats(year=None, month=None, show_top_senders=False):
    con = sqlite3.connect(DB_PATH)
    filters, params = [], []

    if year:
        filters.append("strftime('%Y', date) = ?")
        params.append(str(year))
    if month:
        filters.append("strftime('%m', date) = ?")
        params.append(f"{int(month):02d}")

    where = f"WHERE {' AND '.join(filters)}" if filters else ""

    total = con.execute(f"SELECT COUNT(*) FROM emails {where}", params).fetchone()[0]

    by_month = con.execute(f"""
        SELECT strftime('%Y-%m', date) as month, COUNT(*) as count
        FROM emails {where}
        GROUP BY month ORDER BY month DESC
    """, params).fetchall()

    top_senders = []
    if show_top_senders:
        top_senders = con.execute(f"""
            SELECT sender, COUNT(*) as count
            FROM emails {where}
            GROUP BY sender ORDER BY count DESC LIMIT 10
        """, params).fetchall()

    con.close()

    print(f"\n{'─' * 50}")
    print(f"  Backup statistics" + (f" — {year or ''}/{month or ''}".rstrip("/") if year or month else ""))
    print(f"{'─' * 50}")
    print(f"  Total emails backed up: {total}")

    print(f"\n  By month:")
    for m, count in by_month:
        print(f"    {m}  {count} emails")

    if show_top_senders:
        print(f"\n  Top senders:")
        for sender, count in top_senders:
            print(f"    {count:>4}  {sender}")
    print(f"{'─' * 50}\n")


def safe_filename(text, max_length=60):
    text = re.sub(r'[\\/*?:"<>|\n\r]', "", text)
    text = text.strip()[:max_length]
    # Keep room for the timestamp/hash on filesystems with a 255-byte limit.
    while len(text.encode("utf-8")) > 180:
        text = text[:-1]
    return text


def parse_date(date_str):
    """Parse an explicit message date; never invent a date for an unknown value."""
    if isinstance(date_str, datetime):
        return date_str
    if not isinstance(date_str, str) or not date_str.strip():
        raise ValueError("Email has no usable date")
    value = date_str.strip()
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        pass
    for fmt in [
        "%A, %B %d, %Y at %I:%M:%S %p",
        "%A, %B %d, %Y at %I:%M %p",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
    ]:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    try:
        return parsedate_to_datetime(value)
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError("Email has an unrecognized date") from exc


def sender_header(sender):
    name, addr = parseaddr(sender or "")
    if addr:
        return formataddr((name or addr, addr))
    return (sender or "").strip() or "(unknown sender)"


def _text_eml(date_str, sender, subject, body, dt):
    msg = EmailMessage()
    msg["Date"] = format_datetime(dt)
    msg["From"] = sender_header(sender)
    msg["Subject"] = (subject or "(no subject)").strip()
    msg["X-Backout-Original-Date"] = str(date_str)
    msg.set_content(body or "")
    return msg.as_bytes(policy=policy.SMTP)


def write_eml(filepath, date_str, sender, subject, body, dt):
    """Write a new text export exclusively; callers cannot overwrite old backups."""
    raw = _text_eml(date_str, sender, subject, body, dt)
    with open(filepath, "xb") as handle:
        handle.write(raw)
        handle.flush()
        os.fsync(handle.fileno())


def _ensure_archive_schema(con):
    # Additional tables leave the original emails table and all old files intact.
    con.execute("""
        CREATE TABLE IF NOT EXISTS email_archive (
            email_id INTEGER PRIMARY KEY REFERENCES emails(id),
            raw_sha256 TEXT NOT NULL UNIQUE,
            kind TEXT NOT NULL,
            message_id TEXT,
            body_sha256 TEXT,
            attachment_count INTEGER NOT NULL DEFAULT 0
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS email_sources (
            source TEXT NOT NULL,
            source_id TEXT NOT NULL,
            email_id INTEGER NOT NULL REFERENCES emails(id),
            PRIMARY KEY (source, source_id)
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS email_files (
            filepath TEXT PRIMARY KEY,
            email_id INTEGER NOT NULL REFERENCES emails(id),
            raw_sha256 TEXT,
            kind TEXT NOT NULL,
            recorded_at TEXT NOT NULL
        )
    """)


def _normalized_body(body):
    # Only normalize transport newlines, and the terminal newline added by old
    # exports. Interior whitespace and text must still match exactly.
    return body.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def _plain_body(message):
    part = message.get_body(preferencelist=("plain",))
    if part is None:
        return None
    try:
        content = part.get_content()
    except (LookupError, UnicodeError, ValueError):
        return None
    return _normalized_body(content) if isinstance(content, str) else None


def _utc_instant(dt):
    # A legacy date without an offset was written in this Mac's local timezone.
    return dt.astimezone(timezone.utc)


def _sender_address(sender):
    return parseaddr(sender or "")[1].casefold()


def _file_matches(path, digest):
    try:
        with open(path, "rb") as handle:
            return hashlib.sha256(handle.read()).hexdigest() == digest
    except (OSError, TypeError):
        return False


def _legacy_details(path):
    """Read recognizable old Backout exports only, never arbitrary text files."""
    try:
        raw = Path(path).read_bytes()
        if str(path).lower().endswith(".eml"):
            message = BytesParser(policy=policy.default).parsebytes(raw)
            # Old synthesized Date headers may hide minute-only precision.
            date = message.get("X-Backout-Original-Date") or message.get("Date")
            if not date or not re.search(r"\d{1,2}:\d{2}:\d{2}", str(date)):
                return None
            body = _plain_body(message)
            return parse_date(str(date)), str(message.get("From", "")), str(message.get("Subject", "")), body
        if str(path).lower().endswith(".txt"):
            text = raw.decode("utf-8")
            # Recognize the original Backout text layout exactly. The separator
            # and labels keep arbitrary files from being mistaken for exports.
            match = re.match(r"DATE:    (.*?)\r?\nFROM:    (.*?)\r?\nSUBJECT: (.*?)\r?\n─{60}\r?\n\r?\n(.*)\Z", text, re.S)
            if match and re.search(r"\d{1,2}:\d{2}:\d{2}", match[1]):
                return parse_date(match[1]), match[2], match[3], _normalized_body(match[4])
    except (OSError, ValueError, UnicodeError, TypeError):
        pass
    return None


def _legacy_candidate(con, dt, sender, subject, body):
    if body is None or not _sender_address(sender):
        return None
    # Body/date evidence comes from the original file, not the old weak hash.
    rows = con.execute("""
        SELECT e.id, e.filepath FROM emails e
        LEFT JOIN email_archive a ON a.email_id = e.id
        WHERE e.subject = ? AND (a.email_id IS NULL OR a.kind = 'text')
    """, (subject,)).fetchall()
    matches = []
    for row in rows:
        details = _legacy_details(row[1])
        if not details:
            continue
        old_dt, old_sender, old_subject, old_body = details
        if (_utc_instant(old_dt) == _utc_instant(dt)
                and _sender_address(old_sender) == _sender_address(sender)
                and old_subject == subject and old_body == body):
            matches.append(row)
    return matches[0] if len(matches) == 1 else None


def _write_archive_bytes(raw, dt, subject, digest):
    folder = os.path.join(BASE_DIR, dt.strftime("%Y"), dt.strftime("%m"))
    os.makedirs(folder, exist_ok=True)
    safe_subject = safe_filename(subject or "(no subject)") or "no subject"
    base = f"{dt.strftime('%Y-%m-%d_%H%M%S')}_{safe_subject}_{digest[:12]}"
    fd, temporary = tempfile.mkstemp(prefix=".backout-", suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(raw)
            handle.flush()
            os.fsync(handle.fileno())
        counter = 1
        while True:
            suffix = "" if counter == 1 else f"_{counter}"
            filepath = os.path.abspath(os.path.join(folder, base + suffix + ".eml"))
            try:
                # An atomic, exclusive publication of already-complete bytes.
                os.link(temporary, filepath)
                return filepath
            except FileExistsError:
                counter += 1
    finally:
        os.unlink(temporary)


def _validated_message(raw, date_hint=None):
    if not isinstance(raw, bytes) or not raw.strip():
        raise ValueError("Email source must be nonempty bytes")
    if not re.search(br"\r?\n\r?\n|\r\r", raw):
        raise ValueError("Email source is missing the header/body separator")
    message = BytesParser(policy=policy.default).parsebytes(raw)
    if not any(message.get(header) for header in ("From", "To", "Subject", "Message-ID")):
        raise ValueError("Email source has no recognizable message headers")
    if any(type(defect).__name__ in {
            "StartBoundaryNotFoundDefect", "CloseBoundaryNotFoundDefect",
            "MultipartInvariantViolationDefect"}
            for part in message.walk() for defect in part.defects):
        raise ValueError("Email MIME is incomplete; an attachment boundary is missing")
    try:
        dt = parse_date(str(message.get("Date", "")))
    except ValueError:
        dt = parse_date(date_hint)
    return message, dt


def _attachment_count(message):
    return sum(1 for part in message.walk()
               if part.get_content_disposition() == "attachment" or part.get_filename())


def validate_mime_email(raw, *, date_hint=None):
    """Validate MIME without reading or writing any backup file or database."""
    message, dt = _validated_message(raw, date_hint)
    return {"date": dt, "sender": str(message.get("From", "(unknown sender)")),
            "subject": str(message.get("Subject", "(no subject)")),
            "message_id": str(message.get("Message-ID", "")),
            "attachments": _attachment_count(message)}


def _save_archive(raw, con, *, source, source_id, date_hint, kind, stable_hash=None):
    message, dt = _validated_message(raw, date_hint)
    sender = str(message.get("From", "(unknown sender)"))
    subject = str(message.get("Subject", "(no subject)"))
    digest = hashlib.sha256(raw).hexdigest()
    identity_hash = stable_hash or "mime-sha256:" + digest
    body = _plain_body(message)
    body_digest = hashlib.sha256(body.encode("utf-8")).hexdigest() if body is not None else None
    attachment_count = _attachment_count(message)
    if source_id is not None and (not str(source_id) or not source):
        raise ValueError("Source identity must include nonempty source and source_id")
    source_id = str(source_id) if source_id is not None else None
    close_after = con is None
    if con is None:
        con = init_db()
    written_path = None
    try:
        _ensure_archive_schema(con)
        with con:
            # Serializes identity lookup and publication across concurrent runs.
            con.execute("BEGIN IMMEDIATE")
            row = con.execute("""
                SELECT e.id, e.filepath, a.raw_sha256 FROM emails e
                LEFT JOIN email_archive a ON a.email_id = e.id
                WHERE a.raw_sha256 = ? OR e.hash = ? LIMIT 1
            """, (digest, identity_hash)).fetchone()
            # Provider IDs are recorded for provenance and retries, but an ID
            # alone cannot prove unchanged content. Changed bytes are preserved.
            if row and row[2] and _file_matches(row[1], row[2]):
                if source_id is not None:
                    con.execute("INSERT OR REPLACE INTO email_sources VALUES (?, ?, ?)", (source, source_id, row[0]))
                return {"status": "already", "path": row[1], "id": row[0], "attachments": attachment_count}
            existing = row[:2] if row else None
            status = "recovered" if existing else "saved"
            if existing is None:
                existing = _legacy_candidate(con, dt, sender, subject, body)
                if existing:
                    status = "upgraded"
            written_path = _write_archive_bytes(raw, dt, subject, digest)
            now = datetime.now(timezone.utc).isoformat()
            if existing:
                email_id, old_path = existing
                if old_path:
                    con.execute("INSERT OR IGNORE INTO email_files VALUES (?, ?, ?, ?, ?)",
                                (old_path, email_id, row[2] if row else None, "previous", now))
                con.execute("UPDATE emails SET filepath = ?, backed_up_at = ? WHERE id = ?",
                            (written_path, now, email_id))
            else:
                cursor = con.execute("""
                    INSERT INTO emails (hash, date, sender, subject, filepath, backed_up_at)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (identity_hash, dt.strftime("%Y-%m-%d %H:%M:%S"), sender, subject, written_path, now))
                email_id = cursor.lastrowid
            con.execute("""
                INSERT OR REPLACE INTO email_archive
                (email_id, raw_sha256, kind, message_id, body_sha256, attachment_count)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (email_id, digest, kind, str(message.get("Message-ID", "")), body_digest, attachment_count))
            con.execute("INSERT OR IGNORE INTO email_files VALUES (?, ?, ?, ?, ?)",
                        (written_path, email_id, digest, kind, now))
            if source_id is not None:
                con.execute("INSERT OR REPLACE INTO email_sources VALUES (?, ?, ?)", (source, source_id, email_id))
        return {"status": status, "path": written_path, "id": email_id, "attachments": attachment_count}
    except Exception:
        if written_path:
            try:
                os.unlink(written_path)
            except OSError:
                pass
        raise
    finally:
        if close_after:
            con.close()


def save_mime_email(raw, con=None, *, source="outlook", source_id=None, date_hint=None):
    """Archive original MIME bytes, including attachments, without replacing files.

    Returns a dict with status (saved/already/upgraded/recovered), path, id, and
    attachment count. Failed writes raise and leave no successful DB record.
    A provider identity must be scoped to its mailbox/profile by the caller.
    """
    return _save_archive(raw, con, source=source, source_id=source_id,
                         date_hint=date_hint, kind="mime")


def save_email(date_str, sender, subject, body, con=None):
    """Compatibility text export; its identity includes seconds and body content."""
    dt = parse_date(date_str)
    date_key = str(date_str) if isinstance(date_str, str) else dt.isoformat()
    stable_key = json.dumps([_utc_instant(dt).isoformat(), _sender_address(sender) or sender,
                             subject or "(no subject)", _normalized_body(body or "")], ensure_ascii=False)
    digest = "text-sha256:" + hashlib.sha256(stable_key.encode("utf-8")).hexdigest()
    raw = _text_eml(date_key, sender, subject, body, dt)
    result = _save_archive(raw, con, source="text-export", source_id=None,
                           date_hint=dt, kind="text", stable_hash=digest)
    return result["status"] != "already"
