import base64
from contextlib import closing, redirect_stdout
from email import policy
from email.message import EmailMessage
import io
import json
from pathlib import Path
import sqlite3
import tempfile
import unittest
from unittest.mock import patch
from urllib.parse import quote

import import_graph_export as importer
import utils


class GraphImportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.export = Path(self.temp.name) / "export"
        self.export.mkdir()
        self.output = Path(self.temp.name) / "archive"
        self.inventory = {
            "account": "user@example.test",
            "tenant": "11111111-2222-3333-4444-555555555555",
            "complete": True,
            "messages": [
                {"id": "immutable/A=", "receivedDateTime": "2026-10-07T14:20:30Z"},
                {"id": "immutable/B=", "receivedDateTime": "2026-10-06T14:20:30Z"},
            ],
        }
        self.write("inventory.json", self.inventory)

    def tearDown(self):
        self.temp.cleanup()

    def write(self, name, value):
        (self.export / name).write_text(json.dumps(value), encoding="utf-8")

    def raw(self, index=0, attachment=False):
        message = EmailMessage()
        message["From"] = "Sender <sender@example.test>"
        message["To"] = "user@example.test"
        message["Subject"] = "Private subject " + str(index)
        message["Message-ID"] = "<test-" + str(index) + "@example.test>"
        message["Date"] = "Wed, 07 Oct 2026 10:20:30 -0400"
        message.set_content("Private body " + str(index) + "\n")
        if attachment:
            message.add_attachment(b"\x00\xff\r\nattachment", maintype="application", subtype="octet-stream", filename="data.bin")
        return message.as_bytes(policy=policy.SMTP)

    def request(self, index):
        return {"id": str(index), "method": "GET",
                "url": "/me/messages/" + quote(self.inventory["messages"][index]["id"], safe="") + "/$value",
                "headers": {"Prefer": 'IdType="ImmutableId"'}}

    def response(self, index, media_type="text/plain", encoded=False, raw=None):
        raw = self.raw(index) if raw is None else raw
        body = base64.urlsafe_b64encode(raw).decode("ascii") if encoded else raw.decode("utf-8")
        return {"id": str(index), "status": 200, "headers": {"Content-Type": media_type}, "body": body}

    def batch(self, requests=None, responses=None, number=0):
        self.write(f"batch-{number:03d}-request.json", {"requests": requests if requests is not None else [self.request(0), self.request(1)]})
        self.write(f"batch-{number:03d}-response.json", {"responses": responses if responses is not None else [self.response(1), self.response(0)]})

    def run_import(self, check=False):
        return importer.import_directory(self.export, self.output, check=check)

    def test_check_validates_out_of_order_responses_without_writes(self):
        self.batch()
        with patch.object(utils, "init_db", side_effect=AssertionError("No database in check")), \
                patch.object(utils, "save_mime_email", side_effect=AssertionError("No writes in check")):
            report = self.run_import(check=True)
        self.assertTrue(report["complete"])
        self.assertEqual(report["succeeded"], 2)
        self.assertEqual(report["statuses"]["validated"], 2)
        self.assertFalse(self.output.exists())

    def test_import_is_idempotent_and_preserves_attachment_bytes(self):
        raw = self.raw(0, attachment=True)
        self.batch(responses=[self.response(0, "application/octet-stream", True, raw), self.response(1)])
        first = self.run_import()
        second = self.run_import()
        self.assertTrue(first["complete"])
        self.assertTrue(second["complete"])
        self.assertEqual(first["statuses"]["saved"], 2)
        self.assertEqual(second["statuses"]["already"], 2)
        self.assertEqual(len(list(self.output.rglob("*.eml"))), 2)
        self.assertIn(raw, [p.read_bytes() for p in self.output.rglob("*.eml")])
        with closing(sqlite3.connect(self.output / "backup.db")) as con:
            sources = con.execute("SELECT source, source_id FROM email_sources").fetchall()
        self.assertEqual(len(sources), 2)
        self.assertEqual(sources[0][0], "graph:11111111-2222-3333-4444-555555555555:user@example.test")
        self.assertTrue(Path(first["audit_path"]).is_file())

    def test_text_plain_base64url_regression(self):
        raw = self.raw(0, attachment=True)
        encoded = self.response(0, "text/plain; charset=UTF-8", True, raw)
        encoded["headers"] = {"cOnTeNt-TyPe": "TEXT/PLAIN; charset=UTF-8"}
        self.assertEqual(importer.decode_mime_response(encoded), raw)
        self.batch(responses=[encoded, self.response(1)])
        self.assertTrue(self.run_import(check=True)["complete"])

    def test_message_rfc822_unpadded_base64url_is_exact(self):
        raw = self.raw(0) + b"\xfb\xff"
        response = self.response(0, "message/rfc822", True, raw)
        response["body"] = response["body"].rstrip("=")
        self.assertEqual(importer.decode_mime_response(response), raw)

    def test_invalid_base64_or_encoded_non_mime_never_succeeds(self):
        for body in ("not base64!", "SGVsbG8=\n", "SGVsbG8===", "Zh==", "A", "SGVsbG8="):
            with self.subTest(body=body):
                response = self.response(0, "application/octet-stream", True)
                response["body"] = body
                with self.assertRaises(importer.InvalidExport):
                    importer.decode_mime_response(response)

    def test_inner_failure_and_missing_response_are_incomplete(self):
        failed = self.response(0)
        failed["status"] = 429
        self.batch(responses=[failed])
        report = self.run_import(check=True)
        self.assertFalse(report["complete"])
        self.assertEqual(report["missing"], 2)
        self.assertEqual({e["code"] for e in report["errors"]}, {"inner_http_failure", "missing_response"})

    def test_response_url_must_match_inventory_index(self):
        request = self.request(0)
        request["url"] = self.request(1)["url"]
        self.batch(requests=[request, self.request(1)])
        report = self.run_import(check=True)
        self.assertFalse(report["complete"])
        self.assertEqual(report["succeeded"], 1)
        self.assertIn("request_url_mismatch", {e["code"] for e in report["errors"]})

    def test_duplicate_response_ids_are_rejected(self):
        self.batch(responses=[self.response(0), self.response(0), self.response(1)])
        report = self.run_import(check=True)
        self.assertFalse(report["complete"])
        self.assertEqual(report["succeeded"], 1)
        self.assertEqual(report["missing_indices"], [0])

    def test_unexpected_response_prevents_complete_audit(self):
        unknown = self.response(0)
        unknown["id"] = "99"
        self.batch(responses=[self.response(0), self.response(1), unknown])
        report = self.run_import(check=True)
        self.assertEqual(report["missing"], 0)
        self.assertFalse(report["complete"])

    def test_retry_resolves_failed_message_without_double_counting(self):
        failed = self.response(0)
        failed["status"] = 503
        self.batch(responses=[failed, self.response(1)])
        self.batch(requests=[self.request(0)], responses=[self.response(0)], number=1)
        report = self.run_import(check=True)
        self.assertTrue(report["complete"])
        self.assertEqual(report["succeeded"], 2)
        self.assertTrue(report["errors"][0]["resolved_by_success"])

    def test_absent_batches_are_reported_against_full_inventory(self):
        self.batch(requests=[self.request(0)], responses=[self.response(0)])
        report = self.run_import(check=True)
        self.assertEqual(report["expected"], 2)
        self.assertEqual(report["missing"], 1)
        self.assertFalse(report["complete"])

    def test_incomplete_inventory_cannot_be_declared_complete(self):
        self.inventory["complete"] = False
        self.write("inventory.json", self.inventory)
        self.batch()
        self.assertFalse(self.run_import(check=True)["complete"])

    def test_outer_http_failure_cannot_hide_success_shaped_items(self):
        self.batch()
        self.write("batch-000-response.json", {"status": 403, "body": {"responses": [self.response(0), self.response(1)]}})
        report = self.run_import(check=True)
        self.assertEqual(report["succeeded"], 0)
        self.assertIn("outer_http_failure", {e["code"] for e in report["errors"]})

    def test_incomplete_mime_is_rejected_before_archive_call(self):
        raw = self.raw(0, attachment=True)
        raw = raw[:raw.rfind(b"--===============")]
        self.batch(responses=[self.response(0, "text/plain", True, raw), self.response(1)])
        report = self.run_import(check=True)
        self.assertEqual(report["succeeded"], 1)
        self.assertIn("invalid_or_incomplete_mime", {e["code"] for e in report["errors"]})

    def test_duplicate_inventory_or_json_keys_are_rejected(self):
        self.inventory["messages"][1]["id"] = self.inventory["messages"][0]["id"]
        self.write("inventory.json", self.inventory)
        with self.assertRaisesRegex(importer.InvalidExport, "duplicate_inventory_message"):
            self.run_import(check=True)
        (self.export / "inventory.json").write_text('{"account":1,"account":2}')
        with self.assertRaisesRegex(importer.InvalidExport, "duplicate_json_key"):
            self.run_import(check=True)

    def test_write_failure_never_counts_success_or_leaks_message_details(self):
        self.batch()
        with patch.object(utils, "save_mime_email", side_effect=OSError("Private subject Secret")):
            report = self.run_import()
        self.assertEqual(report["succeeded"], 0)
        self.assertEqual(report["missing"], 2)
        self.assertNotIn("Private subject", json.dumps(report))

    def test_cli_nonzero_for_partial_and_summary_has_no_mail_content(self):
        self.batch(requests=[self.request(0)], responses=[self.response(0)])
        out = io.StringIO()
        with redirect_stdout(out):
            code = importer.main([str(self.export), "--output", str(self.output), "--check"])
        self.assertEqual(code, 1)
        summary = json.loads(out.getvalue())
        self.assertEqual(summary["missing"], 1)
        self.assertNotIn("Private", out.getvalue())
        self.assertFalse(self.output.exists())

    def test_audit_write_failure_retains_accurate_saved_counts(self):
        self.batch()
        with patch.object(importer, "_write_audit", side_effect=OSError("Private path")):
            report = self.run_import()
        self.assertEqual(report["succeeded"], 2)
        self.assertEqual(report["statuses"]["saved"], 2)
        self.assertFalse(report["complete"])
        self.assertNotIn("Private path", json.dumps(report))


if __name__ == "__main__":
    unittest.main()
