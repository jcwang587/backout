import contextlib
from datetime import date
from email import policy
from email.message import EmailMessage
import importlib.util
import io
import json
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import utils

SPEC = importlib.util.spec_from_file_location("mac_backup", Path(__file__).resolve().parents[1] / "mac" / "backup.py")
backup = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(backup)


def mime_text():
    message = EmailMessage()
    message["From"] = "sender@example.test"
    message["To"] = "recipient@example.test"
    message["Subject"] = "PRIVATE SUBJECT"
    message["Date"] = "Wed, 07 Oct 2026 10:00:00 -0400"
    message["Message-ID"] = "<test@example.test>"
    message.set_content("PRIVATE BODY")
    return message.as_bytes(policy=policy.SMTP).decode("ascii")


def record(identifier="1", **overrides):
    result = {"id": identifier, "date": "2026-05-13T14:00:00.000Z", "folder_id": "5",
              "folder_name": "Inbox", "account_id": None, "raw": mime_text(),
              "partial": False, "attachment_count": 0, "rights_protected": False}
    result.update(overrides)
    return result


class MacBackupTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.base_patch = patch.object(utils, "BASE_DIR", str(self.base))
        self.db_patch = patch.object(utils, "DB_PATH", str(self.base / "backup.db"))
        self.base_patch.start()
        self.db_patch.start()
        self.addCleanup(self.base_patch.stop)
        self.addCleanup(self.db_patch.stop)

    def fake_bridge(self, records, calls, accounts=None):
        def fake(command, **kwargs):
            calls.append(command)
            if command == "inventory":
                return {"ids": list(records), "profile": "/profile/test", "folder_count": 2,
                        "accounts": accounts or []}
            if command == "sync_inboxes":
                return {"requested": 1, "failed": 0}
            return {"messages": [records[identifier] for identifier in kwargs["ids"]]}
        return fake

    def test_check_never_syncs_or_writes_and_reports_old_coverage(self):
        calls = []
        stdout = io.StringIO()
        with patch.object(backup, "bridge", self.fake_bridge({"1": record()}, calls, [{"id": "9"}])), \
             patch.object(utils, "init_db") as init, contextlib.redirect_stdout(stdout):
            result = backup.main(["--check"])
        self.assertEqual(result, 0)
        self.assertEqual(calls, ["inventory", "inspect"])
        init.assert_not_called()
        self.assertEqual(list(self.base.iterdir()), [])
        self.assertIn("cloud-mail completeness is unverified", stdout.getvalue())
        self.assertNotIn("PRIVATE", stdout.getvalue())

    def test_partial_failure_is_checkpointed_and_retry_preserves_saved_file(self):
        calls = []
        records = {"1": record(), "2": record("2", raw="")}
        with patch.object(backup, "bridge", self.fake_bridge(records, calls)), contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(backup.main(["--no-sync", "--batch-size", "1"]), 1)
        files = list(self.base.rglob("*.eml"))
        self.assertEqual(len(files), 1)
        original = files[0].read_bytes()
        manifests = list((self.base / "runs").glob("*.json"))
        first = json.loads(manifests[0].read_text())
        self.assertEqual(first["counts"], {"saved": 1, "failed": 1})
        self.assertEqual(first["messages"][1]["error"], "missing_raw_source")
        records.pop("2")
        with patch.object(backup, "bridge", self.fake_bridge(records, calls)), contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(backup.main(["--no-sync"]), 0)
        self.assertEqual(len(list(self.base.rglob("*.eml"))), 1)
        self.assertEqual(files[0].read_bytes(), original)
        counts = [json.loads(path.read_text())["counts"] for path in (self.base / "runs").glob("*.json")]
        self.assertIn({"already": 1}, counts)
        self.assertNotIn("sync_inboxes", calls)

    def test_outlook_not_running_does_not_start_it(self):
        stopped = subprocess.CompletedProcess([], 0, stdout='{"error":"not_running"}', stderr="")
        with patch.object(backup.subprocess, "run", return_value=stopped) as run:
            with self.assertRaisesRegex(backup.OutlookError, "Open Outlook manually"):
                backup.bridge("inventory")
        command = run.call_args.args[0]
        self.assertEqual(command[:3], ["/usr/bin/osascript", "-l", "JavaScript"])
        self.assertEqual(json.loads(command[-1]), {"command": "inventory"})
        self.assertEqual(run.call_count, 1)

    def test_script_error_never_echoes_private_mail_text(self):
        failed = subprocess.CompletedProcess([], 1, stdout="PRIVATE BODY", stderr="PRIVATE SUBJECT")
        with patch.object(backup.subprocess, "run", return_value=failed):
            with self.assertRaises(backup.OutlookError) as caught:
                backup.bridge("fetch", ids=["1"])
        self.assertNotIn("PRIVATE", str(caught.exception))

    def test_incomplete_messages_are_rejected(self):
        for overrides, reason in [({"partial": True}, "partially_downloaded"),
                                  ({"partial": None}, "download_status_unavailable"),
                                  ({"attachment_count": 1}, "attachment_content_missing"),
                                  ({"raw": None}, "missing_raw_source")]:
            with self.subTest(reason=reason), self.assertRaisesRegex(ValueError, reason):
                backup.validate_source(record(**overrides))

    def test_mixed_cr_source_is_unchanged(self):
        raw = mime_text().replace("\r\n\r\n", "\r\r", 1)
        self.assertEqual(backup.validate_source(record(raw=raw)), raw.encode("utf-8"))

    def test_batch_timeout_counts_all_unreturned_messages_as_failures(self):
        def fake(command, **kwargs):
            if command == "inventory":
                return {"ids": ["1", "2"], "profile": "/profile/test", "accounts": []}
            raise backup.OutlookError("timed out")
        with patch.object(backup, "bridge", fake), contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(backup.main(["--no-sync"]), 1)
        manifest = json.loads(next((self.base / "runs").glob("*.json")).read_text())
        self.assertEqual(manifest["counts"], {"failed": 2})

    def test_folder_filter_does_not_archive_other_folders(self):
        calls = []
        records = {"1": record(), "2": {"id": "2", "filtered": True}}
        with patch.object(backup, "bridge", self.fake_bridge(records, calls)), contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(backup.main(["--folder", "Inbox", "--no-sync"]), 0)
        manifest = json.loads(next((self.base / "runs").glob("*.json")).read_text())
        self.assertEqual(len(manifest["messages"]), 1)

    def test_date_coverage_warning_is_not_a_sync_success_claim(self):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            backup._coverage(["2026-05-13T00:00:00Z"], [], today=date(2026, 10, 7))
        self.assertIn("147 days old", output.getvalue())
        self.assertIn("no connected accounts", output.getvalue())


@unittest.skipUnless(shutil.which("node"), "Node needed to exercise JXA with an in-memory fake Outlook")
class BridgeSafetyTests(unittest.TestCase):
    def run_fake(self, body):
        program = "const fs = require('fs');\n" + body + "\neval(fs.readFileSync(process.argv[1], 'utf8'));\n"
        # The declaration of JXA's run() is evaluated above; the harness then calls it.
        program += "console.log(JSON.stringify({result:JSON.parse(run([JSON.stringify(request)])), calls}));"
        result = subprocess.run([shutil.which("node"), "-e", program, str(backup.BRIDGE_PATH)],
                                capture_output=True, text=True, check=True)
        return json.loads(result.stdout)

    def test_stopped_application_receives_no_mail_or_ui_calls(self):
        result = self.run_fake("""
let calls = [];
let request = {command:'inventory'};
function Application() { return new Proxy({running:()=>false}, {get(target,key){
  if (key in target) return target[key]; throw Error('Unexpected '+key);
}}); }
""")
        self.assertEqual(result["result"], {"error": "not_running"})
        self.assertEqual(result["calls"], [])

    def test_sync_receives_only_real_inbox_not_account_or_outbox(self):
        result = self.run_fake("""
let calls = [];
let request = {command:'sync_inboxes'};
let inbox = {id:()=>5};
let account = {id:()=>9,inbox:()=>inbox};
function Application(){return {
  running:()=>true,exchangeAccounts:()=>[account],imapAccounts:()=>[],popAccounts:()=>[],
  sync:target=>{if(target!==inbox)throw Error('unsafe sync');calls.push('inbox sync');},
  activate:()=>{throw Error('must not activate');},quit:()=>{throw Error('must not quit');}
};}
""")
        self.assertEqual(result["result"], {"requested": 1, "failed": 0})
        self.assertEqual(result["calls"], ["inbox sync"])


if __name__ == "__main__":
    unittest.main()
