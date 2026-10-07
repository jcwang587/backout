"""Archive the mail exposed by a running Outlook without changing its interface.

A successful run archives the accessible local store, not necessarily all cloud
mail. New Outlook can expose an older store through its scripting interface.
"""
import argparse
from collections import Counter
from datetime import datetime, timezone
from email import policy
from email.parser import BytesParser
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import uuid

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import utils

BRIDGE_PATH = Path(__file__).with_name("outlook_bridge.js")


class OutlookError(RuntimeError):
    """An Outlook failure with a message safe to show in logs."""


def bridge(command, *, timeout=60, **arguments):
    request = json.dumps({"command": command, **arguments}, separators=(",", ":"))
    try:
        result = subprocess.run(
            ["/usr/bin/osascript", "-l", "JavaScript", str(BRIDGE_PATH), request],
            capture_output=True, text=True, timeout=timeout, check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise OutlookError("Outlook request timed out; rerun to resume safely.") from exc
    except OSError as exc:
        raise OutlookError("The macOS Outlook scripting service is unavailable.") from exc
    if result.returncode:
        # Apple-event errors can embed message content. Do not log raw stderr.
        raise OutlookError("Outlook scripting failed. Check macOS Automation access for this terminal.")
    try:
        payload = json.loads(result.stdout)
    except (ValueError, TypeError) as exc:
        raise OutlookError("Outlook returned an unreadable response.") from exc
    if not isinstance(payload, dict):
        raise OutlookError("Outlook returned an invalid response.")
    if payload.get("error") == "not_running":
        raise OutlookError("Open Outlook manually, then run the backup again.")
    if payload.get("error"):
        raise OutlookError("Outlook could not read the requested local mail data.")
    return payload


def batches(items, size):
    for start in range(0, len(items), size):
        yield items[start:start + size]


def _attachment_parts(message):
    return sum(
        1 for part in message.walk()
        if part.get_content_disposition() == "attachment" or part.get_filename()
        or (not part.is_multipart() and bool(part.get("Content-ID")))
        or (not part.is_multipart() and part.get_content_disposition() == "inline")
    )


def validate_source(record):
    """Reject known incomplete mail before marking it successfully saved."""
    source = record.get("raw")
    if not isinstance(source, str) or not source.strip():
        raise ValueError("missing_raw_source")
    if record.get("partial") is True:
        raise ValueError("partially_downloaded")
    if record.get("partial") is not False:
        raise ValueError("download_status_unavailable")
    if record.get("rights_protected") is True:
        raise ValueError("rights_protected")
    expected = record.get("attachment_count")
    if not isinstance(expected, int) or isinstance(expected, bool) or expected < 0:
        raise ValueError("attachment_count_unavailable")
    # Preserve Outlook's source text, including its mixed CR/LF line endings.
    raw = source.encode("utf-8")
    parsed = BytesParser(policy=policy.default).parsebytes(raw)
    if _attachment_parts(parsed) < expected:
        raise ValueError("attachment_content_missing")
    return raw


def _selected(record, folder):
    if folder is None:
        return True
    if folder.lower().startswith("id:"):
        return str(record.get("folder_id")) == folder[3:]
    return str(record.get("folder_name", "")).casefold() == folder.casefold()


def _write_manifest(path, manifest):
    """Replace only this run's checkpoint, never an existing backup."""
    temporary = path.with_suffix(".tmp")
    with temporary.open("w", encoding="utf-8") as stream:
        json.dump(manifest, stream, indent=2)
        stream.write("\n")
    temporary.replace(path)


def _coverage(dates, accounts, *, today=None):
    valid = sorted(date for date in dates if isinstance(date, str) and date)
    if valid:
        print(f"Visible mail dates: {valid[0][:10]} through {valid[-1][:10]}.")
    else:
        print("No dated messages were exposed by Outlook.")
    print("Coverage: Outlook's accessible local mail only; cloud-mail completeness is unverified.")
    if not accounts:
        print("Warning: Outlook exposes no connected accounts to scripting; its local store may be stale.")
    current = today or datetime.now(timezone.utc).date()
    if valid:
        try:
            newest = datetime.fromisoformat(valid[-1].replace("Z", "+00:00")).date()
        except ValueError:
            return
        if (current - newest).days > 7:
            print(f"Warning: newest visible mail is {(current - newest).days} days old. Recent cloud mail may be missing.")


def run_backup(args):
    inventory = bridge("inventory", timeout=args.timeout)
    ids = list(dict.fromkeys(inventory.get("ids", [])))
    accounts = inventory.get("accounts", [])
    profile = inventory.get("profile")
    if not profile:
        raise OutlookError("Outlook did not identify its local profile; stopped to avoid mixing message identities.")
    profile_key = hashlib.sha256(str(profile).encode("utf-8")).hexdigest()[:20]
    print(f"Outlook exposes {len(ids)} local messages in {inventory.get('folder_count', 0)} folders.")
    if not args.check and not args.no_sync:
        if accounts:
            sync = bridge("sync_inboxes", timeout=args.timeout)
            print(f"Requested Inbox-only sync for {sync.get('requested', 0)} accounts; completion is not assumed.")
            if sync.get("failed"):
                print("Warning: some Inbox sync requests failed; archiving currently accessible mail.")
            inventory = bridge("inventory", timeout=args.timeout)
            if inventory.get("profile") != profile:
                raise OutlookError("Outlook's profile changed during the check; run again.")
            ids = list(dict.fromkeys(inventory.get("ids", [])))
            accounts = inventory.get("accounts", [])
        else:
            print("Inbox sync unavailable: Outlook exposes no accounts to scripting.")
    manifest = {
        "version": 1, "started_at": datetime.now(timezone.utc).isoformat(),
        "coverage": "accessible_local_store_only", "profile": profile_key,
        "folder_filter": args.folder, "enumerated": len(ids),
        "completed": False, "messages": [],
    }
    con = None
    manifest_path = None
    if not args.check:
        if args.output:
            utils.BASE_DIR = str(Path(args.output).expanduser().resolve())
            utils.DB_PATH = str(Path(utils.BASE_DIR) / "backup.db")
        con = utils.init_db()
        runs = Path(utils.BASE_DIR) / "runs"
        runs.mkdir(parents=True, exist_ok=True)
        manifest_path = runs / f"outlook-{datetime.now(timezone.utc):%Y%m%dT%H%M%SZ}-{uuid.uuid4().hex[:8]}.json"
        _write_manifest(manifest_path, manifest)
    totals = Counter()
    dates = []
    selected_count = 0
    try:
        for ids_batch in batches(ids, args.batch_size):
            try:
                payload = bridge("inspect" if args.check else "fetch", timeout=args.timeout,
                                 ids=ids_batch, folder=args.folder)
                records = payload.get("messages", [])
                if not isinstance(records, list):
                    raise OutlookError("Outlook returned an invalid message batch.")
                by_id = {str(record.get("id")): record for record in records if isinstance(record, dict)}
            except OutlookError:
                by_id = {}
            for message_id in ids_batch:
                record = by_id.get(str(message_id))
                if record and record.get("filtered"):
                    continue
                if record and not record.get("error") and not _selected(record, args.folder):
                    continue
                selected_count += 1
                checkpoint = {"source_id": str(message_id)}
                if record and record.get("date"):
                    dates.append(record["date"])
                    checkpoint["date"] = record["date"]
                if not record or record.get("error"):
                    totals["failed"] += 1
                    checkpoint.update(status="failed", error="message_unavailable")
                elif args.check:
                    totals["visible"] += 1
                    checkpoint["status"] = "visible"
                else:
                    try:
                        raw = validate_source(record)
                        namespace = f"outlook:{profile_key}:{record.get('account_id') or 'local'}"
                        saved = utils.save_mime_email(raw, con, source=namespace,
                                                     source_id=str(message_id), date_hint=record.get("date"))
                        totals[saved["status"]] += 1
                        checkpoint.update(status=saved["status"], path=str(saved["path"]))
                    except Exception as exc:
                        # Never echo exceptions which might include private mail text.
                        totals["failed"] += 1
                        reason = str(exc) if isinstance(exc, ValueError) and str(exc) in {
                            "missing_raw_source", "partially_downloaded", "download_status_unavailable",
                            "rights_protected", "attachment_count_unavailable", "attachment_content_missing",
                        } else "archive_failed"
                        checkpoint.update(status="failed", error=reason)
                manifest["messages"].append(checkpoint)
            if manifest_path:
                _write_manifest(manifest_path, manifest)
        manifest["completed"] = True
        manifest["finished_at"] = datetime.now(timezone.utc).isoformat()
        manifest["counts"] = dict(totals)
        if manifest_path:
            _write_manifest(manifest_path, manifest)
    finally:
        if con is not None:
            con.close()
    _coverage(dates, accounts)
    if args.folder and selected_count == 0:
        print("No accessible messages matched the requested folder.")
    summary = ", ".join(f"{key}: {value}" for key, value in sorted(totals.items())) or "0 messages"
    print(("Check" if args.check else "Archive") + f" results: {summary}.")
    if manifest_path:
        print(f"Run record: {manifest_path}")
    if totals["failed"]:
        print("Some messages could not be archived or inspected. Rerun safely to retry; existing backups are preserved.")
        return 1
    return 0


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="inspect coverage without syncing or writing a backup")
    parser.add_argument("--no-sync", action="store_true", help="read local data without requesting Inbox sync")
    parser.add_argument("--folder", help="folder name or id:NUMBER; default includes all accessible folders")
    parser.add_argument("--output", help="archive directory; default: ~/email_backup")
    parser.add_argument("--batch-size", type=int, default=20, help="messages per request (default: 20)")
    parser.add_argument("--timeout", type=int, default=60, help="seconds per Outlook request (default: 60)")
    args = parser.parse_args(argv)
    if not 1 <= args.batch_size <= 100:
        parser.error("--batch-size must be between 1 and 100")
    if args.timeout < 1:
        parser.error("--timeout must be positive")
    return args


def main(argv=None):
    try:
        return run_backup(parse_args(argv))
    except (OutlookError, OSError) as exc:
        print(f"Backup stopped: {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("Backup interrupted. Existing files are preserved; rerun to resume safely.", file=sys.stderr)
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
