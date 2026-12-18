import base64
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
import io
import json
import os
from pathlib import Path
import tempfile
import time
import unittest
from urllib.parse import unquote

import graph_explorer_run as run

PREFER = 'IdType="ImmutableId"'
ACCOUNT = "user@example.test"
TENANT = "11111111-2222-3333-4444-555555555555"
USER_ID = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee"
LIST_SELECT = "id,receivedDateTime,parentFolderId,internetMessageId"
BATCH_URL = "https://graph.microsoft.com/v1.0/$batch"
TOP = 10
FAST = ["--timeout", "3", "--poll", "0.05", "--settle", "0.05"]
START = datetime(2026, 12, 1, 9, 0, tzinfo=timezone.utc)


def make_messages(count, first=0, prefix="m"):
    messages = []
    for number in range(first, first + count):
        when = START + timedelta(hours=number)
        messages.append({"id": f"AAk{prefix}{number:04d}_-x", "receivedDateTime": when.strftime("%Y-%m-%dT%H:%M:%SZ"),
                         "parentFolderId": "inbox", "internetMessageId": f"<{prefix}{number}@example.test>"})
    return sorted(messages, key=lambda item: item["receivedDateTime"], reverse=True)


class FakeExplorer:
    """Writes History exports in the shape Graph Explorer produces."""

    def __init__(self, messages, clock=None):
        self.messages = messages
        self.full_ids = {}
        self.entries = []
        self.clock = clock or datetime(2026, 12, 18, 15, 0, tzinfo=timezone.utc)

    def stamp(self):
        self.clock += timedelta(seconds=20)
        return self.clock.strftime("%Y-%m-%dT%H:%M:%S.000Z")

    def add(self, method, url, document, body=None, prefer=True):
        text = json.dumps(document)
        entry = {"startedDateTime": self.stamp(), "time": 120,
                 "request": {"method": method, "url": url, "httpVersion": "HTTP/2", "cookies": [],
                             "headers": [{"name": "Prefer", "value": PREFER}] if prefer else [],
                             "queryString": [], "headersSize": -1, "bodySize": -1},
                 "response": {"status": 200, "statusText": "OK", "httpVersion": "HTTP/2", "cookies": [],
                              "headers": [{"name": "content-type", "value": "application/json"}],
                              "content": {"text": text, "size": len(text), "mimeType": "application/json",
                                          "compression": -1},
                              "redirectURL": "", "headersSize": -1, "bodySize": -1},
                 "timings": {"blocked": 0, "dns": 0, "connect": -1, "send": 0, "wait": 0, "receive": 0, "ssl": 0},
                 "cache": {}, "pageref": ""}
        if body is not None:  # Graph Explorer keeps postData beside the request
            entry["postData"] = {"mimeType": "application/json", "text": body, "size": len(body), "compression": -1}
        self.entries.append(entry)

    def sign_in(self, account=ACCOUNT):
        self.add("GET", "https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName,mail",
                 {"id": USER_ID, "userPrincipalName": account, "mail": account}, prefer=False)
        self.add("GET", "https://graph.microsoft.com/v1.0/organization?$select=id",
                 {"value": [{"id": TENANT}]}, prefer=False)

    def listing(self, messages, top, skip=0, prefer=True):
        document = {"@odata.context": f"https://graph.microsoft.com/v1.0/$metadata#users('{USER_ID}')"
                                      f"/messages({LIST_SELECT})",
                    "value": [{"@odata.etag": 'W/"etag"', **item} for item in messages[skip:skip + top]]}
        if skip + top < len(messages):
            document["@odata.nextLink"] = f"https://graph.microsoft.com/v1.0/me/messages?%24top={top}&%24skip={skip + top}"
        url = (f"https://graph.microsoft.com/v1.0/me/messages?$select={LIST_SELECT}"
               f"&$orderby=receivedDateTime%20desc&$top={top}" + (f"&$skip={skip}" if skip else ""))
        self.add("GET", url, document, prefer=prefer)

    def list_all(self, top=TOP, prefer=True, pages=None):
        count = len(range(0, max(len(self.messages), 1), top)) if pages is None else pages
        for page in range(count):
            self.listing(self.messages, top, page * top, prefer)

    def mime(self, message):
        when = datetime.strptime(message["receivedDateTime"], "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
        message_id = self.full_ids.get(message["id"], message["internetMessageId"])
        return ("From: Sender <sender@example.test>\r\n" f"To: {ACCOUNT}\r\n"
                f"Subject: Private subject {message_id}\r\n" f"Date: {format_datetime(when)}\r\n"
                f"Message-ID: {message_id}\r\n" "MIME-Version: 1.0\r\n" "Content-Type: text/plain; charset=utf-8\r\n"
                "\r\n" f"Private body {message_id}\r\n").encode("utf-8")

    def run_batch(self, body, failures=None):
        by_id = {item["id"]: item for item in self.messages}
        responses = []
        for request in json.loads(body)["requests"]:
            status = (failures or {}).get(int(request["id"]), 200)
            if status == 200:
                raw = self.mime(by_id[unquote(request["url"].split("/")[3])])
                responses.append({"id": request["id"], "status": 200, "headers": {"Content-Type": "text/plain"},
                                  "body": base64.b64encode(raw).decode("ascii")})
            else:
                responses.append({"id": request["id"], "status": status, "headers": {},
                                  "body": {"error": {"code": "TooManyRequests"}}})
        self.add("POST", BATCH_URL, {"responses": responses}, body=body)

    def metadata(self, message_id):
        message = {item["id"]: item for item in self.messages}[message_id]
        self.add("GET", run.metadata_url(message_id),
                 {"id": message_id, "receivedDateTime": message["receivedDateTime"],
                  "internetMessageId": self.full_ids.get(message_id, message["internetMessageId"])})

    def freshness(self, arrivals=()):
        self.listing(list(arrivals) + self.messages, 50)

    def save(self, folder):
        path = Path(folder) / "graph.microsoft.com_today_2026-12-18.har"
        path.write_text(json.dumps({"log": {"version": "1.2", "creator": {"name": "Graph Explorer", "version": "1"},
                                            "entries": self.entries, "pages": []}}), encoding="utf-8")
        later = time.time() + 1
        os.utime(path, (later, later))
        return path


class GraphExplorerRunTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        root = Path(self.temp.name)
        self.archive = root / "archive"
        self.downloads = root / "Downloads"
        self.downloads.mkdir()
        self.work = self.archive / ".graph-work"
        self.outputs = []

    def tearDown(self):
        self.temp.cleanup()

    def cli(self, *args):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = run.main(["--archive", str(self.archive), "--downloads", str(self.downloads), *args])
        self.outputs += [out.getvalue(), err.getvalue()]
        return code, out.getvalue(), err.getvalue()

    def ok(self, *args):
        code, out, err = self.cli(*args)
        self.assertEqual(code, 0, msg=err + out)
        return out

    def start_run(self, explorer):
        explorer.sign_in()
        explorer.list_all()
        explorer.save(self.downloads)
        self.ok("collect", "inventory", *FAST)
        return json.loads(self.ok("plan", "--top", str(TOP)))

    def download(self, explorer, failures=None, freshness=True, metadata=True):
        plan = json.loads((self.work / "plan.json").read_text(encoding="utf-8"))
        for batch in plan["batches"]:
            explorer.run_batch(self.ok("show-batch", str(batch["number"])).splitlines()[1], failures)
        if metadata:
            for check in plan["metadata_checks"]:
                explorer.metadata(check["id"])
        if freshness:
            explorer.freshness()
        explorer.save(self.downloads)
        self.ok("collect", "batches", *FAST)

    def full_run(self, explorer):
        self.start_run(explorer)
        self.download(explorer)
        self.ok("extract")
        out = self.ok("finish")
        self.ok("cleanup")
        return out

    def eml_files(self):
        return sorted(self.archive.glob("20*/*/*.eml"))

    def test_first_run_archives_every_message_and_verifies(self):
        explorer = FakeExplorer(make_messages(25))
        plan = self.start_run(explorer)
        self.assertEqual((plan["mailbox"], plan["missing"], len(plan["batches"])), (25, 25, 2))
        self.download(explorer)
        self.assertEqual(json.loads(self.ok("extract"))["not_downloaded"], [])
        out = self.ok("finish")
        self.assertIn("Covered all 25 mailbox messages", out)
        self.assertIn("25 new archive records were added; 0 exact duplicates were reused.", out)
        self.assertIn("Every downloaded message's Message-ID matched", out)
        self.assertIn("found no additional messages", out)
        run_dir = Path(json.loads(out.strip().splitlines()[-1])["run"])
        verification = json.loads((run_dir / "verification.json").read_text(encoding="utf-8"))
        self.assertTrue(verification["complete"])
        self.assertEqual(verification["archive"]["current_mailbox_ids_valid"], 25)
        for name in ("backup-report.txt", "baseline.json", "inventory.json", "mailbox-inventory.json",
                     "freshness-check-final.json", "pre-import-verification.json", "plan.json"):
            self.assertTrue((run_dir / name).is_file(), name)
        self.assertEqual(len(self.eml_files()), 25)
        self.ok("cleanup")
        self.assertFalse(self.work.exists())
        status = json.loads(self.ok("status"))
        self.assertEqual((status["records"], status["work_folder"]["state"]), (25, "none"))
        self.assertNotIn("Private", "".join(self.outputs))

    def test_second_run_downloads_only_new_mail_and_keeps_earlier_files(self):
        first = make_messages(25)
        self.full_run(FakeExplorer(first))
        before = {path: path.read_bytes() for path in self.eml_files()}
        kept = first[:-2]  # the two oldest messages left the mailbox
        moved = dict(kept[-1], id="AAkMovedId_-x")  # the same message under a new mailbox ID
        second = make_messages(3, first=25) + kept[:-1] + [moved]
        explorer = FakeExplorer(second, clock=datetime(2026, 12, 19, 15, 0, tzinfo=timezone.utc))
        plan = self.start_run(explorer)
        self.assertEqual((plan["missing"], plan["newer_than_last_backup"], plan["older_with_new_mailbox_ids"],
                          plan["older_already_archived_by_message_id"]), (4, 3, 1, 1))
        self.download(explorer)
        self.ok("extract")
        out = self.ok("finish")
        self.assertIn("3 received after the", out)
        self.assertIn("plus 1 older message whose mailbox ID changed since then (already archived", out)
        self.assertIn("3 new archive records were added; 1 exact duplicate was reused.", out)
        self.assertIn("3 messages from the", out)
        for path, data in before.items():
            self.assertEqual(path.read_bytes(), data)
        self.assertEqual(len(self.eml_files()), 28)

    def test_a_different_account_is_refused_before_any_download(self):
        self.full_run(FakeExplorer(make_messages(5)))
        explorer = FakeExplorer(make_messages(6))
        explorer.sign_in(account="someone.else@example.test")
        explorer.list_all()
        explorer.save(self.downloads)
        self.ok("collect", "inventory", *FAST)
        code, _, err = self.cli("plan", "--top", str(TOP))
        self.assertEqual(code, 2)
        self.assertIn("different account", err)
        self.assertFalse((self.work / "plan.json").exists())

    def test_listing_must_be_complete_and_use_immutable_ids(self):
        for options, phrase in (({"pages": 2}, "next link"), ({"prefer": False}, "ImmutableId")):
            with self.subTest(phrase=phrase):
                explorer = FakeExplorer(make_messages(25))
                explorer.sign_in()
                explorer.list_all(**options)
                explorer.save(self.downloads)
                self.ok("collect", "inventory", *FAST)
                code, _, err = self.cli("plan", "--top", str(TOP))
                self.assertEqual(code, 1)
                self.assertIn(phrase, err)
                self.ok("cleanup")

    def test_plan_uses_the_newest_complete_listing(self):
        messages = make_messages(15)
        explorer = FakeExplorer(messages)
        explorer.sign_in()
        explorer.list_all()
        explorer.messages = make_messages(1, first=15) + messages
        explorer.list_all()
        explorer.save(self.downloads)
        self.ok("collect", "inventory", *FAST)
        self.assertEqual(json.loads(self.ok("plan", "--top", str(TOP)))["mailbox"], 16)

    def test_failed_item_is_retried_and_foreign_batches_are_ignored(self):
        explorer = FakeExplorer(make_messages(12))
        self.start_run(explorer)
        explorer.add("POST", BATCH_URL, {"responses": []}, body=run.batch_body([(0, "AAkFromAnotherRun")]))
        self.download(explorer, failures={3: 429})
        code, out, _ = self.cli("extract")
        self.assertEqual(code, 1)
        self.assertEqual(json.loads(out)["not_downloaded"], [3])
        explorer.run_batch(self.ok("retry-body", "3").splitlines()[1])
        explorer.freshness()
        explorer.save(self.downloads)
        self.ok("collect", "batches", "--replace", *FAST)
        summary = json.loads(self.ok("extract"))
        self.assertEqual(summary["retry_batches"], 1)
        self.assertTrue(any("does not belong" in note for note in summary["notes"]))
        out = self.ok("finish")
        self.assertIn("12 new archive records were added; 0 exact duplicates were reused.", out)

    def test_long_message_id_needs_the_per_message_check(self):
        messages = make_messages(4)
        full = "<" + "x" * 270 + "@example.test>"
        explorer = FakeExplorer(messages)
        explorer.full_ids[messages[1]["id"]] = full
        messages[1]["internetMessageId"] = full[:255]
        plan = self.start_run(explorer)
        self.assertEqual(len(plan["metadata_checks"]), 1)
        self.download(explorer, metadata=False)
        self.ok("extract")
        code, _, err = self.cli("finish")
        self.assertEqual(code, 1)
        self.assertIn(messages[1]["id"], err)
        self.assertFalse((self.archive / "runs").exists())
        explorer.metadata(messages[1]["id"])
        explorer.freshness()
        explorer.save(self.downloads)
        self.ok("collect", "batches", "--replace", *FAST)
        self.ok("extract")
        out = self.ok("finish")
        self.assertIn("1 long Message-ID value was shortened", out)

    def test_newest_mail_check_is_required_and_reports_arrivals(self):
        explorer = FakeExplorer(make_messages(5))
        self.start_run(explorer)
        self.download(explorer, freshness=False)
        self.assertEqual(self.cli("extract")[0], 1)
        code, _, err = self.cli("finish")
        self.assertEqual(code, 1)
        self.assertIn("newest-mail check", err)
        explorer.freshness(arrivals=make_messages(2, first=40))
        explorer.save(self.downloads)
        self.ok("collect", "batches", "--replace", *FAST)
        self.ok("extract")
        self.assertIn("found 2 messages that arrived during this run", self.ok("finish"))

    def test_nothing_new_finishes_without_a_run_folder(self):
        messages = make_messages(5)
        self.full_run(FakeExplorer(messages))
        runs_before = sorted((self.archive / "runs").iterdir())
        plan = self.start_run(FakeExplorer(messages))
        self.assertEqual((plan["missing"], plan["batches"]), (0, []))
        self.assertIn("Nothing new", self.ok("finish"))
        self.ok("cleanup")
        self.assertEqual(sorted((self.archive / "runs").iterdir()), runs_before)

    def test_cleanup_protects_unfinished_runs_and_foreign_folders(self):
        self.start_run(FakeExplorer(make_messages(3)))
        code, _, err = self.cli("cleanup")
        self.assertEqual(code, 2)
        self.assertIn("not finished", err)
        self.ok("cleanup", "--force")
        self.assertFalse(self.work.exists())
        self.work.mkdir(parents=True)
        (self.work / "keep.txt").write_text("not ours", encoding="utf-8")
        self.assertEqual(self.cli("cleanup")[0], 2)
        self.assertEqual(self.cli("collect", "inventory", *FAST)[0], 2)
        self.assertTrue((self.work / "keep.txt").exists())

    def test_collect_gives_up_when_no_export_arrives(self):
        code, _, err = self.cli("collect", "inventory", "--timeout", "0.2", "--poll", "0.05", "--settle", "0.01")
        self.assertEqual(code, 3)
        self.assertIn("click Save", err)

    def test_batch_body_matches_the_typed_format(self):
        self.assertEqual(run.batch_body([(0, "AAk_-x")]),
                         '{"requests":[{"id":"0","method":"GET","url":"/me/messages/AAk_-x/$value",'
                         '"headers":{"Prefer":"IdType=\\"ImmutableId\\""}}]}')


if __name__ == "__main__":
    unittest.main()
