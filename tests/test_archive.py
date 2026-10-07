import hashlib
import os
import sqlite3
import tempfile
import unittest
from datetime import datetime
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from pathlib import Path
from unittest.mock import patch

import utils


class ArchiveTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.base = self.temp.name
        self.base_patch = patch.object(utils, "BASE_DIR", self.base)
        self.db_patch = patch.object(utils, "DB_PATH", os.path.join(self.base, "backup.db"))
        self.base_patch.start()
        self.db_patch.start()
        self.con = utils.init_db()

    def tearDown(self):
        self.con.close()
        self.db_patch.stop()
        self.base_patch.stop()
        self.temp.cleanup()

    def mime(self, body="A test message.\n", subject="Same subject", message_id="<a@example.test>", attachment=False, date="Wed, 07 Oct 2026 10:20:30 -0400"):
        message = EmailMessage()
        message["From"] = "Test Sender <test@example.test>"
        message["To"] = "recipient@example.test"
        message["Subject"] = subject
        if date:
            message["Date"] = date
        message["Message-ID"] = message_id
        message.set_content(body)
        if attachment:
            message.add_attachment(b"\x00\xffattachment\r\n", maintype="application", subtype="octet-stream", filename="data.bin")
        return message.as_bytes(policy=policy.SMTP)

    def count(self):
        return self.con.execute("SELECT COUNT(*) FROM emails").fetchone()[0]

    def legacy(self, filename, body="A test message.\n", date="Wednesday, October 07, 2026 at 10:20:30 AM", text=False):
        path = Path(self.base, filename)
        sender = "Test Sender <test@example.test>"
        subject = "Same subject"
        if text:
            path.write_text(f"DATE:    {date}\nFROM:    {sender}\nSUBJECT: {subject}\n" + "─" * 60 + "\n\n" + body.strip() + "\n")
        else:
            utils.write_eml(path, date, sender, subject, body, utils.parse_date(date))
        self.con.execute("INSERT INTO emails (hash, date, sender, subject, filepath) VALUES (?, ?, ?, ?, ?)",
                         (filename, "2026-10-07 10:20", sender, subject, str(path)))
        self.con.commit()
        return path

    def test_mime_roundtrip_preserves_headers_and_attachment_bytes(self):
        raw = self.mime(attachment=True)
        result = utils.save_mime_email(raw, self.con)
        self.assertEqual(result["status"], "saved")
        self.assertEqual(result["attachments"], 1)
        self.assertEqual(Path(result["path"]).read_bytes(), raw)
        parsed = BytesParser(policy=policy.default).parsebytes(Path(result["path"]).read_bytes())
        self.assertEqual(next(parsed.iter_attachments()).get_payload(decode=True), b"\x00\xffattachment\r\n")
        self.assertEqual(parsed["Message-ID"], "<a@example.test>")

    def test_mixed_outlook_line_endings_are_preserved(self):
        raw = self.mime(attachment=True)
        header, body = raw.split(b"\r\n\r\n", 1)
        mixed = header.replace(b"\r\n", b"\r") + b"\r\r" + body
        result = utils.save_mime_email(mixed, self.con)
        self.assertEqual(result["attachments"], 1)
        self.assertEqual(Path(result["path"]).read_bytes(), mixed)

    def test_long_unicode_subject_fits_filesystem_filename(self):
        result = utils.save_mime_email(self.mime(subject="📬" * 80), self.con)
        self.assertLessEqual(len(Path(result["path"]).name.encode("utf-8")), 255)
        self.assertTrue(Path(result["path"]).is_file())

    def test_source_retry_and_alias_are_idempotent(self):
        raw = self.mime()
        first = utils.save_mime_email(raw, self.con, source="mailbox", source_id="42")
        again = utils.save_mime_email(raw, self.con, source="mailbox", source_id="42")
        alias = utils.save_mime_email(raw, self.con, source="mailbox", source_id="43")
        self.assertEqual(again["status"], "already")
        self.assertEqual(alias["id"], first["id"])
        self.assertEqual(self.count(), 1)
        self.assertEqual(self.con.execute("SELECT COUNT(*) FROM email_sources").fetchone()[0], 2)

    def test_changed_source_bytes_are_preserved_as_new_version(self):
        first = utils.save_mime_email(self.mime(), self.con, source_id="42")
        second = utils.save_mime_email(self.mime(body="Changed message."), self.con, source_id="42")
        self.assertEqual(second["status"], "saved")
        self.assertNotEqual(first["id"], second["id"])
        self.assertEqual(self.count(), 2)
        self.assertTrue(Path(first["path"]).is_file())

    def test_same_minute_subject_messages_are_not_merged(self):
        first = utils.save_mime_email(self.mime(), self.con)
        second = utils.save_mime_email(self.mime(message_id="<b@example.test>"), self.con)
        self.assertNotEqual(first["id"], second["id"])
        self.assertNotEqual(first["path"], second["path"])
        self.assertEqual(self.count(), 2)

    def test_filename_collision_never_registers_unrelated_file(self):
        raw = self.mime()
        digest = hashlib.sha256(raw).hexdigest()
        folder = Path(self.base, "2026", "10")
        folder.mkdir(parents=True)
        collision = folder / f"2026-10-07_102030_Same subject_{digest[:12]}.eml"
        collision.write_bytes(b"Unrelated previous backup")
        result = utils.save_mime_email(raw, self.con)
        self.assertNotEqual(result["path"], str(collision))
        self.assertEqual(collision.read_bytes(), b"Unrelated previous backup")
        self.assertEqual(Path(result["path"]).read_bytes(), raw)

    def test_missing_file_is_recovered_without_new_email_record(self):
        raw = self.mime()
        first = utils.save_mime_email(raw, self.con, source_id="42")
        Path(first["path"]).unlink()
        result = utils.save_mime_email(raw, self.con, source_id="42")
        self.assertEqual(result["status"], "recovered")
        self.assertEqual(result["id"], first["id"])
        self.assertEqual(self.count(), 1)
        self.assertEqual(Path(result["path"]).read_bytes(), raw)

    def test_changed_local_file_is_preserved_and_recovered_separately(self):
        raw = self.mime()
        first = utils.save_mime_email(raw, self.con)
        Path(first["path"]).write_bytes(b"User changed this file")
        result = utils.save_mime_email(raw, self.con)
        self.assertEqual(result["status"], "recovered")
        self.assertNotEqual(result["path"], first["path"])
        self.assertEqual(Path(first["path"]).read_bytes(), b"User changed this file")
        self.assertEqual(Path(result["path"]).read_bytes(), raw)

    def test_invalid_date_does_not_write_anything(self):
        with self.assertRaises(ValueError):
            utils.save_mime_email(self.mime(date=""), self.con)
        with self.assertRaises(ValueError):
            utils.save_email("not a date", "a@example.test", "Subject", "Body", self.con)
        self.assertEqual(self.count(), 0)
        self.assertEqual(list(Path(self.base).rglob("*.eml")), [])

    def test_valid_date_hint_for_missing_date(self):
        result = utils.save_mime_email(self.mime(date=""), self.con, date_hint=datetime(2026, 10, 7, 10, 20, 30))
        self.assertEqual(result["status"], "saved")

    def test_read_only_validation_never_opens_archive(self):
        with patch.object(utils, "init_db", side_effect=AssertionError("DB access")):
            details = utils.validate_mime_email(self.mime(attachment=True))
        self.assertEqual(details["attachments"], 1)
        self.assertEqual(details["message_id"], "<a@example.test>")
        self.assertEqual(self.count(), 0)
        self.assertEqual(list(Path(self.base).rglob("*.eml")), [])

    def test_partial_mime_does_not_create_a_success_record(self):
        raw = self.mime(attachment=True)
        raw = raw[:raw.rfind(b"--===============")]
        with self.assertRaisesRegex(ValueError, "incomplete"):
            utils.save_mime_email(raw, self.con)
        self.assertEqual(self.count(), 0)

    def test_failed_database_record_rolls_back_and_removes_new_file(self):
        self.con.execute("CREATE TRIGGER fail_insert BEFORE INSERT ON email_archive BEGIN SELECT RAISE(ABORT, 'simulated failure'); END;")
        self.con.commit()
        with self.assertRaises(sqlite3.IntegrityError):
            utils.save_mime_email(self.mime(), self.con, source_id="42")
        self.assertEqual(self.count(), 0)
        self.assertEqual(self.con.execute("SELECT COUNT(*) FROM email_sources").fetchone()[0], 0)
        self.assertEqual(list(Path(self.base).rglob("*.eml")), [])

    def test_old_schema_migration_keeps_rows_and_original_files(self):
        self.con.close()
        Path(utils.DB_PATH).unlink()
        old = sqlite3.connect(utils.DB_PATH)
        old.execute("CREATE TABLE emails (id INTEGER PRIMARY KEY AUTOINCREMENT, hash TEXT UNIQUE, date TEXT, sender TEXT, subject TEXT, filepath TEXT, backed_up_at TEXT)")
        old.execute("INSERT INTO emails(hash, subject, filepath) VALUES ('legacy', 'Keep me', '/old/record.txt')")
        old.commit()
        old.close()
        self.con = utils.init_db()
        self.assertEqual(self.con.execute("SELECT hash, subject, filepath FROM emails").fetchone(), ("legacy", "Keep me", "/old/record.txt"))
        self.assertIsNotNone(self.con.execute("SELECT name FROM sqlite_master WHERE name = 'email_files'").fetchone())

    def test_legacy_text_and_eml_upgrade_retain_original_file(self):
        # The legacy timestamps are local, so use local-offset MIME dates.
        for extension in ("txt", "eml"):
            with self.subTest(extension=extension):
                self.con.execute("DELETE FROM email_archive")
                self.con.execute("DELETE FROM email_files")
                self.con.execute("DELETE FROM emails")
                self.con.commit()
                legacy = self.legacy("old." + extension, text=extension == "txt")
                original = legacy.read_bytes()
                local_date = datetime(2026, 10, 7, 10, 20, 30).astimezone().strftime("%a, %d %b %Y %H:%M:%S %z")
                result = utils.save_mime_email(self.mime(date=local_date, attachment=True), self.con)
                self.assertEqual(result["status"], "upgraded")
                self.assertEqual(self.count(), 1)
                self.assertEqual(legacy.read_bytes(), original)
                self.assertEqual(self.con.execute("SELECT COUNT(*) FROM email_files").fetchone()[0], 2)

    def test_minute_precision_legacy_export_is_not_guessed(self):
        self.legacy("old.eml", date="2026-10-07 10:20")
        local_date = datetime(2026, 10, 7, 10, 20, 0).astimezone().strftime("%a, %d %b %Y %H:%M:%S %z")
        result = utils.save_mime_email(self.mime(date=local_date), self.con)
        self.assertEqual(result["status"], "saved")
        self.assertEqual(self.count(), 2)

    def test_ambiguous_legacy_matches_remain_separate(self):
        self.legacy("one.eml")
        self.legacy("two.eml")
        local_date = datetime(2026, 10, 7, 10, 20, 30).astimezone().strftime("%a, %d %b %Y %H:%M:%S %z")
        result = utils.save_mime_email(self.mime(date=local_date), self.con)
        self.assertEqual(result["status"], "saved")
        self.assertEqual(self.count(), 3)

    def test_compatibility_save_distinguishes_body_and_seconds(self):
        self.assertTrue(utils.save_email("2026-10-07 10:20:30", "a@example.test", "Subject", "First", self.con))
        self.assertFalse(utils.save_email("2026-10-07 10:20:30", "a@example.test", "Subject", "First", self.con))
        self.assertTrue(utils.save_email("2026-10-07 10:20:30", "a@example.test", "Subject", "Second", self.con))
        self.assertTrue(utils.save_email("2026-10-07 10:20:31", "a@example.test", "Subject", "First", self.con))
        self.assertEqual(self.count(), 3)


if __name__ == "__main__":
    unittest.main()
