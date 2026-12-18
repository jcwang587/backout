"""Routine Graph Explorer backup: plan the downloads, then validate, import and verify them.

Microsoft Graph Explorer does the signed-in work in a browser. This script only
reads its History exports (.har files) and the local archive. It has no network,
browser or credential code and prints no subjects, senders or message bodies.
The browser steps are in .claude/skills/backup-emails/SKILL.md.

Commands, in the order a run uses them:
  status                  archive state, the last run, and any unfinished work
  collect inventory       move the first Graph Explorer export out of ~/Downloads
  plan                    mailbox inventory; batches for messages not yet archived
  show-batch N            checksum and body of batch N, to type into Graph Explorer
  retry-body INDEX...     one batch body for inventory indices that failed
  collect batches         move the second export (the downloads) out of ~/Downloads
  extract                 batch files, per-message checks and the newest-mail check
  finish                  validate, snapshot, import, verify and write the run report
  cleanup                 delete the private work folder
"""

import argparse
from collections import Counter
from contextlib import closing
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import sys
import time
from urllib.parse import parse_qs, quote, urlsplit
import uuid

import import_graph_export as importer
import utils

PREFER = 'IdType="ImmutableId"'
GRAPH_HOST = "graph.microsoft.com"
LIST_PATH = "/v1.0/me/messages"
LIST_FIELDS = frozenset(("id", "receivedDateTime", "parentFolderId", "internetMessageId"))
INVENTORY_TOP = 1000
BATCH_SIZE = 20
# List responses cut internetMessageId at 255 characters; a per-message GET returns it whole.
LONG_MESSAGE_ID = 250
MARKER = ".backout-graph-work"
CREDENTIAL_HEADERS = {"authorization", "cookie", "set-cookie"}


class RunError(Exception):
    """A stop with a message for the person running the backup."""

    def __init__(self, message, code=1):
        super().__init__(message)
        self.code = code


class Paths:
    def __init__(self, archive=None, work=None, downloads=None):
        self.archive = Path(archive or utils.BASE_DIR).expanduser().resolve()
        self.work = Path(work).expanduser().resolve() if work else self.archive / ".graph-work"
        self.downloads = Path(downloads or "~/Downloads").expanduser()
        self.db = self.archive / "backup.db"
        self.har = self.work / "har"
        self.export = self.work / "export"
        self.retries = self.work / "retries"


# ---------------------------------------------------------------- small helpers

def now_iso():
    return datetime.now(timezone.utc).isoformat()


def private_dir(path):
    path.mkdir(parents=True, exist_ok=True)
    os.chmod(path, 0o700)
    return path


def write_private(path, text):
    private_dir(path.parent)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as handle:
        handle.write(text)
    os.chmod(path, 0o600)


def write_json(path, value, indent=1):
    write_private(path, json.dumps(value, indent=indent, ensure_ascii=False) + "\n")


def read_json(path, what):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise RunError(f"{what} is missing.") from None
    except (OSError, ValueError) as exc:
        raise RunError(f"{what} is unreadable.") from exc


def sha16(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:16]


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def connect_ro(db):
    return sqlite3.connect(Path(db).resolve().as_uri() + "?mode=ro", uri=True)


def parse_time(value):
    moment = utils.parse_date(value)
    if moment.tzinfo is None:
        raise ValueError("A Graph timestamp needs an offset")
    return moment.astimezone(timezone.utc)


def local_moment(value):
    moment = parse_time(value).astimezone()
    hour = moment.hour % 12 or 12
    return f"{moment:%B} {moment.day}, {moment.year} at {hour}:{moment:%M} {'AM' if moment.hour < 12 else 'PM'} {moment.tzname()}"


def local_day(value, year=True):
    moment = parse_time(value).astimezone()
    return f"{moment:%B} {moment.day}, {moment.year}" if year else f"{moment:%B} {moment.day}"


def batch_body(pairs):
    """Compact $batch JSON: the exact text typed into Graph Explorer."""
    requests = [{"id": str(index), "method": "GET", "url": f"/me/messages/{quote(message_id, safe='-_')}/$value",
                 "headers": {"Prefer": PREFER}} for index, message_id in pairs]
    return json.dumps({"requests": requests}, separators=(",", ":"))


def metadata_url(message_id):
    return (f"https://{GRAPH_HOST}/v1.0/me/messages/{quote(message_id, safe='-_')}"
            "?$select=id,internetMessageId,receivedDateTime")


def canonical(value):
    return json.dumps(value, sort_keys=True, separators=(",", ":"))


# ---------------------------------------------------------------- Graph Explorer exports

def load_har(path):
    path = Path(path)
    try:
        entries = json.loads(path.read_text(encoding="utf-8"))["log"]["entries"]
        if not isinstance(entries, list):
            raise TypeError("entries")
    except FileNotFoundError:
        raise RunError(f"{path.name} has not been collected yet.") from None
    except (OSError, ValueError, KeyError, TypeError) as exc:
        raise RunError(f"{path.name} is not a readable Graph Explorer export.") from exc
    usable = [(entry.get("startedDateTime") or "", position, entry) for position, entry in enumerate(entries)
              if isinstance(entry, dict) and isinstance(entry.get("request"), dict)
              and isinstance(entry.get("response"), dict)]
    usable.sort(key=lambda item: (item[0], item[1]))
    return [entry for _, _, entry in usable]


def header_value(headers, name):
    if isinstance(headers, dict):
        pairs = list(headers.items())
    elif isinstance(headers, list):
        pairs = [(item.get("name"), item.get("value")) for item in headers if isinstance(item, dict)]
    else:
        return None
    values = [value for key, value in pairs
              if isinstance(key, str) and key.casefold() == name.casefold() and isinstance(value, str)]
    return values[-1] if values else None


def header_names(entry):
    names = []
    for part in ("request", "response"):
        headers = entry[part].get("headers")
        if isinstance(headers, list):
            names += [item.get("name") for item in headers if isinstance(item, dict)]
        elif isinstance(headers, dict):
            names += list(headers)
    return [name.casefold() for name in names if isinstance(name, str)]


def post_text(entry):
    # Graph Explorer writes postData beside the request; standard HAR nests it.
    for holder in (entry, entry["request"]):
        data = holder.get("postData")
        if isinstance(data, dict) and isinstance(data.get("text"), str):
            return data["text"]
    return None


def response_text(entry):
    content = entry["response"].get("content")
    text = content.get("text") if isinstance(content, dict) else None
    return text if isinstance(text, str) else None


def response_json(entry):
    text = response_text(entry)
    try:
        return json.loads(text) if text is not None else None
    except ValueError:
        return None


def status_of(entry):
    status = entry["response"].get("status")
    return status if type(status) is int else None


def graph_call(entry):
    """(method, path, query) for a Microsoft Graph request, else None."""
    url = entry["request"].get("url")
    if not isinstance(url, str):
        return None
    parts = urlsplit(url)
    if parts.netloc.casefold() != GRAPH_HOST:
        return None
    query = {key: values[-1] for key, values in parse_qs(parts.query, keep_blank_values=True).items()}
    return str(entry["request"].get("method", "")).upper(), parts.path, query


def uses_immutable_ids(entry):
    return PREFER in (header_value(entry["request"].get("headers"), "Prefer") or "")


def listing_pages(entries, top=None):
    """Successful mailbox listing pages in time order, optionally of one page size."""
    pages = []
    for entry in entries:
        call = graph_call(entry)
        if not call or call[0] != "GET" or call[1] != LIST_PATH or status_of(entry) != 200:
            continue
        query = call[2]
        if frozenset(query.get("$select", "").split(",")) != LIST_FIELDS:
            continue
        if " ".join(query.get("$orderby", "").split()) != "receivedDateTime desc":
            continue
        try:
            page_top, skip = int(query.get("$top", "10")), int(query.get("$skip", "0"))
        except ValueError:
            continue
        if top is not None and page_top != top:
            continue
        document = response_json(entry)
        if not isinstance(document, dict) or not isinstance(document.get("value"), list):
            continue
        pages.append({"document": document, "top": page_top, "skip": skip,
                      "started": entry.get("startedDateTime") or "", "immutable": uses_immutable_ids(entry)})
    return pages


def context_user(document):
    match = re.search(r"users\('([^']+)'\)", str(document.get("@odata.context", "")))
    return match.group(1) if match else None


def signed_in(entries):
    me = tenant = None
    for entry in entries:
        call = graph_call(entry)
        if not call or call[0] != "GET" or status_of(entry) != 200:
            continue
        document = response_json(entry)
        if not isinstance(document, dict):
            continue
        if call[1] == "/v1.0/me" and isinstance(document.get("id"), str):
            me = document
        elif (call[1] == "/v1.0/organization" and isinstance(document.get("value"), list)
              and len(document["value"]) == 1 and isinstance(document["value"][0], dict)
              and isinstance(document["value"][0].get("id"), str)):
            tenant = document["value"][0]["id"]
    if me is None or tenant is None:
        raise RunError("The export has no /me and /organization results. Run those two queries in "
                       "Graph Explorer, then export again.")
    accounts = []
    for key in ("mail", "userPrincipalName"):
        value = me.get(key)
        if isinstance(value, str) and re.fullmatch(r"[^\s:@]+@[^\s:@]+", value) and value.casefold() not in accounts:
            accounts.append(value.casefold())
    if not accounts:
        raise RunError("The /me result has no mail address; select mail and userPrincipalName.")
    try:
        tenant = str(uuid.UUID(tenant))
    except ValueError:
        raise RunError("The /organization result has no valid tenant id.") from None
    return {"user_id": me["id"], "tenant": tenant, "accounts": accounts}


def mailbox_listing(entries, top, user_id):
    """The newest complete listing: the last first page and the pages after it."""
    pages = listing_pages(entries, top)
    starts = [position for position, page in enumerate(pages) if page["skip"] == 0]
    if not starts:
        raise RunError(f"The export has no mailbox listing with $top={top}. Run the listing query, "
                       "then export again.")
    chosen = {}
    for page in pages[starts[-1]:]:
        chosen[page["skip"]] = page
    skips = sorted(chosen)
    problems = []
    if skips != [number * top for number in range(len(skips))]:
        problems.append("the pages are not contiguous ($skip " + ", ".join(map(str, skips)) + ")")
    for skip in skips[:-1]:
        document = chosen[skip]["document"]
        if len(document["value"]) != top or "@odata.nextLink" not in document:
            problems.append(f"the page with $skip={skip} is short or has no next link")
    if "@odata.nextLink" in chosen[skips[-1]]["document"]:
        problems.append(f"the last page still has a next link, so also run $skip={skips[-1] + top}")
    if not all(chosen[skip]["immutable"] for skip in skips):
        problems.append('a page was run without the Prefer: IdType="ImmutableId" header')
    if {context_user(chosen[skip]["document"]) for skip in skips} != {user_id}:
        problems.append("the pages are not all from the signed-in user's mailbox")
    if problems:
        raise RunError("The mailbox listing is incomplete: " + "; ".join(problems)
                       + ". Fix it in Graph Explorer, then export again.")
    messages, seen, duplicates = [], set(), 0
    for skip in skips:
        for item in chosen[skip]["document"]["value"]:
            if not isinstance(item, dict) or not isinstance(item.get("id"), str) or not item["id"]:
                raise RunError("The listing has a message without an id.")
            try:
                parse_time(item.get("receivedDateTime"))
            except (TypeError, ValueError):
                raise RunError("The listing has a message without a usable receivedDateTime.") from None
            if item["id"] in seen:
                duplicates += 1
                continue
            seen.add(item["id"])
            messages.append({key: item[key] for key in ("id", "receivedDateTime", "internetMessageId", "parentFolderId")
                             if key in item})
    return {"messages": messages, "pages": len(skips), "duplicates": duplicates,
            "captured_at": chosen[0]["started"], "last_page_at": chosen[skips[-1]]["started"]}


def export_overview(entries):
    calls, items, credentials = Counter(), Counter(), 0
    for entry in entries:
        credentials += sum(name in CREDENTIAL_HEADERS for name in header_names(entry))
        call = graph_call(entry)
        if not call:
            calls["other"] += 1
            continue
        method, path, _ = call
        if method == "GET" and path in ("/v1.0/me", "/v1.0/organization"):
            calls["sign-in checks"] += 1
        elif method == "GET" and path == LIST_PATH:
            calls["mailbox listings"] += 1
        elif method == "GET" and path.startswith(LIST_PATH + "/"):
            calls["message metadata"] += 1
        elif method == "POST" and path == "/v1.0/$batch":
            calls["download batches"] += 1
            document = response_json(entry)
            responses = document.get("responses") if isinstance(document, dict) else None
            for item in responses if isinstance(responses, list) else []:
                if isinstance(item, dict):
                    items[str(item.get("status"))] += 1
        else:
            calls[f"other {method}"] += 1
    return {"calls": dict(calls), "download_item_statuses": dict(items), "credential_headers": credentials}


# ---------------------------------------------------------------- archive lookups

def archive_graph_sources(paths):
    if not paths.db.exists():
        return {}
    with closing(connect_ro(paths.db)) as con:
        try:
            return dict(con.execute(
                "SELECT source, COUNT(*) FROM email_sources WHERE source LIKE 'graph:%' GROUP BY source"))
        except sqlite3.OperationalError:
            return {}


def archived_source_ids(paths, source):
    if not paths.db.exists():
        return set()
    with closing(connect_ro(paths.db)) as con:
        try:
            return {row[0] for row in con.execute("SELECT source_id FROM email_sources WHERE source = ?", (source,))}
        except sqlite3.OperationalError:
            return set()


def archived_message_ids(paths):
    if not paths.db.exists():
        return set()
    with closing(connect_ro(paths.db)) as con:
        try:
            return {row[0] for row in con.execute(
                "SELECT message_id FROM email_archive WHERE message_id IS NOT NULL AND message_id != ''")}
        except sqlite3.OperationalError:
            return set()


def message_id_known(message_id, known):
    if not message_id:
        return False
    if message_id in known:
        return True
    return len(message_id) >= LONG_MESSAGE_ID and any(item.startswith(message_id) for item in known)


def choose_source(identity, sources, allow_new):
    candidates = [f"graph:{identity['tenant']}:{account}" for account in identity["accounts"]]
    for candidate in candidates:
        if candidate in sources:
            return candidate
    if sources and not allow_new:
        raise RunError("Graph Explorer is signed in to a different account or tenant than the archive's "
                       "earlier Graph backups. Sign in with the usual work account, then export again.", code=2)
    return candidates[0]


def previous_import(paths, source):
    best = None
    for path in (paths.archive / "import_audits").glob("graph-import-*.json"):
        try:
            audit = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if (not isinstance(audit, dict) or audit.get("source") != source or audit.get("mode") != "import"
                or not audit.get("latest_received")):
            continue
        if best is None or str(audit.get("finished_at", "")) > best["finished_at"]:
            best = {"audit": str(path), "latest_received": audit["latest_received"],
                    "finished_at": str(audit.get("finished_at", ""))}
    return best


def previous_run(paths, exclude=None):
    runs = sorted(path for path in (paths.archive / "runs").glob("verified-*")
                  if path.is_dir() and path != exclude)
    for run in reversed(runs):
        if (run / "mailbox-inventory.json").is_file():
            return run
    return None


def archive_files(paths):
    files = []
    for year in sorted(path for path in paths.archive.iterdir() if path.is_dir() and re.fullmatch(r"\d{4}", path.name)):
        files += [path for path in sorted(year.rglob("*")) if path.is_file() and path.suffix.lower() in {".eml", ".txt"}]
    return files


# ---------------------------------------------------------------- work folder

def work_state(paths):
    if not paths.work.exists():
        return "none"
    if not (paths.work / MARKER).is_file():
        return "a folder this script did not create"
    if (paths.work / "finished.json").is_file():
        return "finished; cleanup pending"
    if (paths.work / "plan.json").is_file():
        return "planned but not finished"
    if (paths.har / "inventory.har").is_file():
        return "inventory collected, not planned"
    return "empty"


def require_work(paths):
    if not (paths.work / MARKER).is_file():
        raise RunError("No run is in progress. Start with: collect inventory.", code=2)


def load_plan(paths):
    require_work(paths)
    return read_json(paths.work / "plan.json", "The run plan (run plan first)")


# ---------------------------------------------------------------- commands

def cmd_status(paths, args):
    info = {"archive": str(paths.archive), "archive_exists": paths.archive.is_dir()}
    if paths.db.exists():
        with closing(connect_ro(paths.db)) as con:
            info["records"] = con.execute("SELECT COUNT(*) FROM emails").fetchone()[0]
        info["graph_backups"] = []
        for source, count in sorted(archive_graph_sources(paths).items()):
            last = previous_import(paths, source)
            info["graph_backups"].append({
                "mailbox_ids": count,
                "newest_backed_up": local_moment(last["latest_received"]) if last else None,
                "last_import": local_day(last["finished_at"]) if last and last["finished_at"] else None})
    run = previous_run(paths)
    if run:
        report = run / "backup-report.txt"
        first = (report.read_text(encoding="utf-8").splitlines() or [None])[0] if report.is_file() else None
        info["last_run"] = {"folder": str(run), "report": first}
    info["work_folder"] = {"path": str(paths.work), "state": work_state(paths)}
    print(json.dumps(info, indent=1, ensure_ascii=False))
    return 0


def newest_export(downloads, not_before, settle):
    candidates = []
    for path in downloads.glob("*.har"):
        try:
            stat = path.stat()
        except OSError:
            continue
        if path.is_file() and stat.st_mtime >= not_before and stat.st_size > 0:
            candidates.append((stat.st_mtime, str(path), stat.st_size))
    if not candidates:
        return None, 0
    candidates.sort()
    _, newest, size = candidates[-1]
    time.sleep(settle)
    try:
        if Path(newest).stat().st_size != size:
            return None, len(candidates)
    except OSError:
        return None, len(candidates)
    return Path(newest), len(candidates)


def cmd_collect(paths, args):
    if paths.work.exists() and not (paths.work / MARKER).is_file():
        raise RunError(f"{paths.work} exists but was not created by this script; move it away first.", code=2)
    planned = (paths.work / "plan.json").is_file()
    if args.name == "inventory" and planned:
        raise RunError("The work folder already holds a planned run. Finish it, or delete it with "
                       "cleanup --force, before collecting a new inventory.", code=2)
    if args.name == "batches" and not planned:
        raise RunError("Run plan before collecting the downloads export.", code=2)
    private_dir(paths.work)
    (paths.work / MARKER).touch()
    destination = paths.har / f"{args.name}.har"
    if destination.exists() and not args.replace:
        raise RunError(f"{destination.name} was already collected; add --replace to take a newer export.", code=2)
    collected_path = paths.work / "collected.json"
    collected = read_json(collected_path, "collected.json") if collected_path.exists() else {}
    not_before = time.time() - args.max_age
    for earlier in ("inventory", args.name) if args.name == "batches" else (args.name,):
        if earlier in collected and (earlier != args.name or args.replace):
            not_before = max(not_before, collected[earlier]["moved_at"])
    deadline = time.monotonic() + args.timeout
    while True:
        found, recent = newest_export(paths.downloads, not_before, args.settle)
        if found:
            break
        if time.monotonic() >= deadline:
            raise RunError("No new Graph Explorer export (.har) appeared in " + str(paths.downloads)
                           + ". A save dialog may be waiting: ask the user to click Save, then run collect again.",
                           code=3)
        time.sleep(args.poll)
    private_dir(paths.har)
    shutil.move(str(found), str(destination))
    os.chmod(destination, 0o600)
    collected[args.name] = {"moved_at": time.time(), "bytes": destination.stat().st_size, "from": found.name}
    write_json(collected_path, collected)
    entries = load_har(destination)
    overview = export_overview(entries)
    print(json.dumps({"collected": args.name, "megabytes": round(destination.stat().st_size / 1e6, 1),
                      "entries": len(entries), **overview,
                      "other_recent_exports_left_in_downloads": recent - 1}, indent=1))
    if overview["credential_headers"]:
        print("warning: the export contains credential headers; it stays in the private work folder "
              "and is deleted by cleanup.", file=sys.stderr)
    return 0


def cmd_plan(paths, args):
    require_work(paths)
    if (paths.work / "plan.json").exists() and not args.replan:
        raise RunError("This run is already planned. Continue it, or rerun plan with --replan "
                       "after collecting a new inventory export.", code=2)
    entries = load_har(paths.har / "inventory.har")
    identity = signed_in(entries)
    source = choose_source(identity, archive_graph_sources(paths), args.allow_new_account)
    account = source.split(":", 2)[2]
    listing = mailbox_listing(entries, args.top, identity["user_id"])
    messages = listing["messages"]
    have = archived_source_ids(paths, source)
    missing = sorted((item for item in messages if item["id"] not in have),
                     key=lambda item: (parse_time(item["receivedDateTime"]), item["id"]))
    previous = previous_import(paths, source)
    cutoff = parse_time(previous["latest_received"]) if previous else None
    older = [item for item in missing if cutoff is not None and parse_time(item["receivedDateTime"]) <= cutoff]
    known = archived_message_ids(paths)

    for stale in (paths.export, paths.retries):
        if stale.exists():
            shutil.rmtree(stale)
    for stale in ("extract.json", "message-metadata.json", "freshness-check-final.json", "finished.json"):
        (paths.work / stale).unlink(missing_ok=True)
    private_dir(paths.export)
    header = {"account": account, "tenant": identity["tenant"], "complete": True}
    write_json(paths.export / "inventory.json", {
        **header, "messages": missing,
        "scope": "Messages in the complete current mailbox inventory with no previously backed-up immutable ID",
        "mailbox_inventory_count": len(messages), "previously_archived_count": len(messages) - len(missing),
        "captured_at": listing["captured_at"], "user_object_id": identity["user_id"]})
    write_json(paths.work / "mailbox-inventory.json", {
        **header, "messages": messages, "pages": listing["pages"],
        "captured_at": listing["captured_at"], "user_object_id": identity["user_id"]})

    batches = []
    for number, start in enumerate(range(0, len(missing), BATCH_SIZE), 1):
        indices = list(range(start, min(start + BATCH_SIZE, len(missing))))
        body = batch_body((index, missing[index]["id"]) for index in indices)
        name = f"batch-{number:03d}"
        write_private(paths.export / f"{name}-request.json", body)
        batches.append({"number": number, "name": name, "sha16": sha16(body),
                        "first": indices[0], "last": indices[-1], "chars": len(body)})
    checks = [{"index": index, "id": item["id"], "url": metadata_url(item["id"])}
              for index, item in enumerate(missing) if len(item.get("internetMessageId") or "") >= LONG_MESSAGE_ID]
    plan = {"created_at": now_iso(), "source": source, "account": account, "tenant": identity["tenant"],
            "user_object_id": identity["user_id"], "listing": {k: v for k, v in listing.items() if k != "messages"},
            "mailbox": len(messages), "already_archived": len(messages) - len(missing), "missing": len(missing),
            "previous": previous, "older_missing": len(older),
            "older_missing_message_id_archived": sum(message_id_known(item.get("internetMessageId"), known)
                                                     for item in older),
            "metadata_checks": checks, "batches": batches}
    write_json(paths.work / "plan.json", plan)

    if not missing:
        step = "Nothing new to download. Run finish, then cleanup."
    else:
        step = (f"Download {len(batches)} batch(es) with show-batch 1..{len(batches)}"
                + (f", run the {len(checks)} metadata check(s)" if checks else "")
                + ", then the newest-50 query; export History and run: collect batches.")
    newest = max((item["receivedDateTime"] for item in messages), key=parse_time) if messages else None
    print(json.dumps({
        "mailbox": len(messages), "listing_pages": listing["pages"], "duplicates_across_pages": listing["duplicates"],
        "newest_in_mailbox": local_moment(newest) if newest else None,
        "already_archived": plan["already_archived"], "missing": len(missing),
        "newer_than_last_backup": len(missing) - len(older), "older_with_new_mailbox_ids": len(older),
        "older_already_archived_by_message_id": plan["older_missing_message_id_archived"],
        "batches": [f"{b['number']}: {b['first']}-{b['last']} sha16={b['sha16']}" for b in batches],
        "metadata_checks": [check["url"] for check in checks], "next": step}, indent=1, ensure_ascii=False))
    return 0


def cmd_show_batch(paths, args):
    plan = load_plan(paths)
    for batch in plan["batches"]:
        if batch["number"] == args.number:
            text = (paths.export / f"{batch['name']}-request.json").read_text(encoding="utf-8")
            if sha16(text) != batch["sha16"]:
                raise RunError("The planned body changed on disk; rerun plan with --replan.")
            print(f"batch {batch['number']} of {len(plan['batches'])}: sha16={batch['sha16']} chars={len(text)} "
                  f"indices={batch['first']}-{batch['last']}")
            print(text)
            return 0
    raise RunError(f"There is no batch {args.number}; the plan has {len(plan['batches'])}.", code=2)


def cmd_retry_body(paths, args):
    load_plan(paths)
    messages = read_json(paths.export / "inventory.json", "The planned inventory")["messages"]
    indices = sorted(set(args.indices))
    if len(indices) > BATCH_SIZE:
        raise RunError(f"A batch holds at most {BATCH_SIZE} requests; split the indices.", code=2)
    outside = [index for index in indices if not 0 <= index < len(messages)]
    if outside:
        raise RunError("Not in this run's inventory: " + ", ".join(map(str, outside)), code=2)
    text = batch_body((index, messages[index]["id"]) for index in indices)
    number = len(list(paths.retries.glob("retry-*.json"))) + 1 if paths.retries.exists() else 1
    write_private(paths.retries / f"retry-{number:03d}.json", text)
    print(f"retry {number}: sha16={sha16(text)} chars={len(text)} indices={','.join(map(str, indices))}")
    print(text)
    return 0


def belongs_to_inventory(body, inventory):
    try:
        requests = body["requests"]
        if not isinstance(requests, list) or not 1 <= len(requests) <= BATCH_SIZE:
            return False
        for request in requests:
            if not isinstance(request, dict):
                return False
            importer._validate_request(request, inventory)
        return True
    except (importer.InvalidExport, KeyError, TypeError, ValueError):
        return False


def cmd_extract(paths, args):
    plan = load_plan(paths)
    if not plan["batches"]:
        print(json.dumps({"batches": 0, "next": "Nothing was planned for download. Run finish."}))
        return 0
    inventory = read_json(paths.export / "inventory.json", "The planned inventory")
    entries = load_har(paths.har / "batches.har")
    planned = {}
    for batch in plan["batches"]:
        text = (paths.export / f"{batch['name']}-request.json").read_text(encoding="utf-8")
        planned[canonical(json.loads(text))] = batch["name"]

    best, notes, metadata, last_batch = {}, [], {}, ""
    for entry in entries:
        call = graph_call(entry)
        if not call:
            continue
        method, path, _ = call
        started = entry.get("startedDateTime") or ""
        if method == "POST" and path == "/v1.0/$batch":
            text = post_text(entry)
            try:
                body = json.loads(text) if text else None
            except ValueError:
                body = None
            document = response_json(entry)
            if not isinstance(body, dict) or not isinstance(body.get("requests"), list):
                notes.append("skipped a $batch call without a readable request body")
                continue
            if not isinstance(document, dict) or not isinstance(document.get("responses"), list):
                notes.append(f"skipped a $batch call that returned HTTP {status_of(entry)} without item responses")
                continue
            key = canonical(body)
            if key not in planned and not belongs_to_inventory(body, inventory):
                notes.append("skipped a $batch call that does not belong to this run")
                continue
            last_batch = max(last_batch, started)
            ok = sum(1 for item in document["responses"] if isinstance(item, dict) and item.get("status") == 200)
            if key not in best or (ok, started) >= best[key][:2]:
                best[key] = (ok, started, text, response_text(entry), document)
        elif method == "POST":
            notes.append(f"ignored a POST to {path} (HTTP {status_of(entry)})")
        elif (method == "GET" and re.fullmatch(re.escape(LIST_PATH) + r"/[^/]+", path)
              and status_of(entry) == 200 and uses_immutable_ids(entry)):
            document = response_json(entry)
            if isinstance(document, dict) and isinstance(document.get("id"), str) and "internetMessageId" in document:
                metadata[document["id"]] = {"internetMessageId": document.get("internetMessageId"),
                                            "receivedDateTime": document.get("receivedDateTime"),
                                            "captured_at": started}

    planned_names = {batch["name"] for batch in plan["batches"]}
    for stale in paths.export.glob("batch-*-re*.json"):
        if stale.name.endswith("-response.json") or stale.name.rsplit("-", 1)[0] not in planned_names:
            stale.unlink()
    extra_number = max(901, len(plan["batches"]) + 1)
    written, extras, statuses, downloaded = [], 0, Counter(), set()
    for key, (ok, started, text, response, document) in sorted(best.items(), key=lambda item: item[1][1]):
        name = planned.get(key)
        if name is None:
            name = f"batch-{extra_number:03d}"
            extra_number += 1
            extras += 1
            write_private(paths.export / f"{name}-request.json", text)
        write_private(paths.export / f"{name}-response.json", response)
        written.append(name)
        for item in document["responses"]:
            if isinstance(item, dict):
                statuses[str(item.get("status"))] += 1
                if item.get("status") == 200 and str(item.get("id", "")).isdigit():
                    downloaded.add(int(item["id"]))
    write_json(paths.work / "message-metadata.json", metadata)

    fresh = [page for page in listing_pages(entries)
             if page["skip"] == 0 and page["immutable"] and page["started"] > last_batch]
    freshness = None
    if fresh:
        latest = fresh[-1]
        write_json(paths.work / "freshness-check-final.json", latest["document"])
        freshness = {"captured_at": latest["started"], "checked": len(latest["document"]["value"])}
    else:
        (paths.work / "freshness-check-final.json").unlink(missing_ok=True)
    unrun = sorted(planned_names - set(written))
    not_downloaded = sorted(set(range(len(inventory["messages"]))) - downloaded)
    summary = {"extracted_at": now_iso(), "planned_batches": len(planned_names), "written": len(written),
               "retry_batches": extras, "unrun": unrun, "item_statuses": dict(statuses),
               "not_downloaded": not_downloaded, "metadata_records": len(metadata),
               "freshness": freshness, "notes": notes}
    write_json(paths.work / "extract.json", summary)
    steps = []
    if unrun:
        steps.append("run the unrun batches")
    if not_downloaded and not unrun:
        steps.append("rerun the failed items with retry-body " + " ".join(map(str, not_downloaded[:BATCH_SIZE])))
    if freshness is None:
        steps.append("run the newest-50 query after the last batch")
    summary["next"] = ("Run finish." if not steps else
                       "In Graph Explorer: " + "; ".join(steps) + ". Then export History, "
                       "run collect batches --replace, and extract again.")
    print(json.dumps(summary, indent=1))
    return 0 if not steps else 1


def identity_check(paths, metadata):
    """Each downloaded MIME Message-ID must match the listing it was requested for."""
    messages = read_json(paths.export / "inventory.json", "The planned inventory")["messages"]
    decoded, compared, unavailable = set(), 0, 0
    reconciled, unresolved, mismatched = [], [], []
    for request_path in sorted(paths.export.glob("batch-*-request.json")):
        response_path = request_path.with_name(request_path.name.replace("-request.json", "-response.json"))
        if not response_path.exists():
            continue
        responses = importer._batch_responses(json.loads(response_path.read_text(encoding="utf-8")))
        for response in responses:
            if not isinstance(response, dict) or response.get("status") != 200:
                continue
            try:
                index = int(response.get("id"))
            except (TypeError, ValueError):
                continue
            if index in decoded or not 0 <= index < len(messages):
                continue
            item = messages[index]
            try:
                raw = importer.decode_mime_response(response, date_hint=item["receivedDateTime"])
                info = utils.validate_mime_email(raw, date_hint=item["receivedDateTime"])
            except (ValueError, TypeError, UnicodeError):
                continue  # the importer's own check reports these
            decoded.add(index)
            expected = (item.get("internetMessageId") or "").strip()
            actual = (info["message_id"] or "").strip()
            if not expected or not actual:
                unavailable += 1
                continue
            compared += 1
            if actual == expected:
                continue
            if len(expected) >= LONG_MESSAGE_ID and actual.startswith(expected):
                full = (metadata.get(item["id"]) or {}).get("internetMessageId")
                if isinstance(full, str) and full.strip() == actual:
                    reconciled.append({"index": index, "reason": "inventory_message_id_truncated_prefix",
                                       "full_id_matches_fresh_per_message_metadata": True,
                                       "full_message_id_length": len(actual),
                                       "sha256": hashlib.sha256(raw).hexdigest()})
                else:
                    unresolved.append({"index": index, "url": metadata_url(item["id"])})
            else:
                mismatched.append({"index": index, "expected_length": len(expected), "actual_length": len(actual)})
    return {"decoded_indices": len(decoded), "message_ids_compared": compared,
            "identity_header_unavailable": unavailable, "evidence_based_reconciliations": reconciled,
            "unresolved_truncations": unresolved, "mismatches": mismatched}


def new_run_dir(paths):
    base = paths.archive / "runs" / ("verified-" + datetime.now().strftime("%Y%m%d-%H%M%S"))
    run, number = base, 1
    while run.exists():
        number += 1
        run = base.with_name(f"{base.name}-{number}")
    return private_dir(run)


def take_baseline(paths, run, source):
    row_ids, graph_count = [], 0
    if paths.db.exists():
        with closing(connect_ro(paths.db)) as src, closing(sqlite3.connect(run / "backup-before.db")) as dst:
            src.backup(dst)
        os.chmod(run / "backup-before.db", 0o600)
        with closing(connect_ro(paths.db)) as con:
            row_ids = [row[0] for row in con.execute("SELECT id FROM emails ORDER BY id")]
            graph_count = con.execute("SELECT COUNT(*) FROM email_sources WHERE source = ?", (source,)).fetchone()[0]
    files = [{"path": str(path), "size": path.stat().st_size, "sha256": sha256_file(path)} for path in archive_files(paths)]
    baseline = {"created_at": now_iso(), "archive": str(paths.archive), "files": files, "email_row_ids": row_ids,
                "graph_source": source, "graph_source_count": graph_count}
    write_json(run / "baseline.json", baseline, indent=None)
    return baseline


def verify(paths, baseline, mailbox, inventory, freshness, source, previous_mailbox):
    errors, digests = Counter(), {}

    def digest_of(path):
        if path not in digests:
            try:
                digests[path] = sha256_file(path)
            except OSError:
                digests[path] = None
        return digests[path]

    unchanged = 0
    for item in baseline["files"]:
        path = Path(item["path"])
        same = path.is_file() and path.stat().st_size == item["size"] and digest_of(str(path)) == item["sha256"]
        unchanged += same
        if not same:
            errors["baseline_file_changed"] += 1
    with closing(connect_ro(paths.db)) as con:
        ids_now = {row[0] for row in con.execute("SELECT id FROM emails")}
        rows = con.execute("SELECT e.id, e.filepath, a.raw_sha256 FROM emails e "
                           "LEFT JOIN email_archive a ON a.email_id = e.id").fetchall()
        tracked = con.execute("SELECT filepath, raw_sha256 FROM email_files").fetchall()
        sources = dict(con.execute("SELECT source_id, email_id FROM email_sources WHERE source = ?", (source,)).fetchall())
        integrity = [row[0] for row in con.execute("PRAGMA integrity_check")]
        foreign_key_errors = len(con.execute("PRAGMA foreign_key_check").fetchall())
        earliest, latest, count = con.execute("SELECT MIN(date), MAX(date), COUNT(*) FROM emails").fetchone()
    retained = sum(1 for row_id in baseline["email_row_ids"] if row_id in ids_now)
    if retained != len(baseline["email_row_ids"]):
        errors["baseline_row_missing"] += 1
    files_valid = hashes_valid = 0
    good = {}
    for email_id, filepath, digest in rows:
        exists = bool(filepath) and Path(filepath).is_file()
        files_valid += exists
        if not exists:
            errors["indexed_file_missing"] += 1
        if digest:
            ok = exists and digest_of(filepath) == digest
            good[email_id] = ok
            hashes_valid += ok
            if not ok:
                errors["recorded_hash_mismatch"] += 1
    tracked_valid = 0
    for filepath, digest in tracked:
        ok = Path(filepath).is_file() and (digest is None or digest_of(filepath) == digest)
        tracked_valid += ok
        if not ok:
            errors["tracked_file_invalid"] += 1

    def archived(message_id):
        return good.get(sources.get(message_id), False)

    mailbox_ok = sum(1 for item in mailbox["messages"] if archived(item["id"]))
    if mailbox_ok != len(mailbox["messages"]):
        errors["mailbox_ids_not_archived"] += 1
    scoped_ok = sum(1 for item in inventory["messages"] if archived(item["id"]))
    fresh = None
    if freshness is not None:
        listed_ids = {item["id"] for item in mailbox["messages"]}
        values = [item for item in freshness.get("value", []) if isinstance(item, dict) and isinstance(item.get("id"), str)]
        listed = [item for item in values if item["id"] in listed_ids]
        fresh = {"checked": len(values), "listed": len(listed),
                 "listed_and_archived": sum(archived(item["id"]) for item in listed),
                 "arrived_after_listing": len(values) - len(listed)}
        if fresh["listed_and_archived"] != len(listed):
            errors["freshness_messages_not_archived"] += 1
    previous = None
    if previous_mailbox is not None:
        current = {item["id"] for item in mailbox["messages"]}
        earlier = [item["id"] for item in previous_mailbox.get("messages", [])
                   if isinstance(item, dict) and isinstance(item.get("id"), str)]
        gone = [message_id for message_id in earlier if message_id not in current]
        previous = {"previous_inventory": len(earlier), "gone_from_mailbox": len(gone),
                    "gone_still_archived": sum(archived(message_id) for message_id in gone)}
        if previous["gone_still_archived"] != len(gone):
            errors["gone_messages_not_archived"] += 1
    if integrity != ["ok"] or foreign_key_errors:
        errors["sqlite_integrity"] += 1
    return {"mode": "post-import", "finished_at": now_iso(), "scope_expected": len(inventory["messages"]),
            "current_mailbox_inventory": len(mailbox["messages"]), "freshness": fresh, "previous_inventory": previous,
            "archive": {"baseline_files_expected": len(baseline["files"]), "baseline_files_unchanged": unchanged,
                        "baseline_record_ids_expected": len(baseline["email_row_ids"]),
                        "baseline_record_ids_retained": retained, "indexed_records": count,
                        "indexed_files_valid": files_valid, "recorded_hashes_valid": hashes_valid,
                        "tracked_files_valid": tracked_valid, "current_mailbox_ids_valid": mailbox_ok,
                        "scoped_mime_files_valid": scoped_ok, "graph_source_ids_total": len(sources),
                        "earliest_email_date": earliest, "latest_email_date": latest,
                        "sqlite_integrity": integrity, "foreign_key_errors": foreign_key_errors},
            "script_sha256": sha256_file(__file__), "error_counts": dict(errors), "complete": not errors}


def index_statuses(import_report):
    """One status per inventory index; a retry's 'already' never hides a 'saved'."""
    statuses = {}
    for item in import_report.get("messages", []):
        index, status = item.get("index"), item.get("status")
        if index is not None and (index not in statuses or statuses[index] == "already"):
            statuses[index] = status
    return statuses


def plural(count, one, many=None):
    return f"{count:,} {one if count == 1 else (many or one + 's')}"


def render_report(facts):
    lines = [f"Email backup completed — {facts['today']}", "", f"Archive: {facts['archive']}", ""]
    previous, older, newer = facts["previous_day"], facts["older"], facts["newer"]
    lines.append(f"Covered all {plural(facts['missing'], 'mailbox message')} not yet backed up, "
                 "including available attachments:")
    if previous and older:
        known = facts["older_known"]
        lines.append(f"{newer:,} received after the {previous} backup, plus {plural(older, 'older message')} whose "
                     f"mailbox {'ID' if older == 1 else 'IDs'} changed since then ("
                     + ("already archived under its Message-ID" if older == 1 and known == 1 else
                        f"{known:,} of them already archived under their Message-ID") + ").")
    elif previous:
        lines.append(f"all {newer:,} were received after the {previous} backup.")
    counts = facts["counts"]
    added = f"{plural(counts['saved'], 'new archive record')} {'was' if counts['saved'] == 1 else 'were'} added"
    if facts["older_saved"]:
        added += (f" ({plural(facts['newer_saved'], 'new message')} and "
                  f"{plural(facts['older_saved'], 'changed version')} of older ones)")
    added += f"; {plural(counts['already'], 'exact duplicate')} {'was' if counts['already'] == 1 else 'were'} reused."
    lines.append(added)
    if counts["upgraded"] or counts["recovered"]:
        lines.append(f"{counts['upgraded']:,} older text copies were upgraded to full MIME and "
                     f"{counts['recovered']:,} damaged copies were recovered.")
    if facts["attachment_parts"]:
        lines.append(f"New records hold {plural(facts['attachment_parts'], 'attachment part')} in "
                     f"{plural(facts['attachment_messages'], 'message')}.")
    lines.append(f"The newest email received is {facts['newest']}.")
    fresh = facts["verification"]["freshness"]
    if fresh is None:
        lines.append("No newest-mail check was run after the downloads.")
    elif fresh["arrived_after_listing"]:
        lines.append(f"The final newest-mail check found {plural(fresh['arrived_after_listing'], 'message')} that "
                     "arrived during this run; the next backup will include them.")
    else:
        lines.append("The final newest-mail check found no additional messages missing from the export.")
    lines.append("")
    archive = facts["verification"]["archive"]
    if facts["verification"]["complete"]:
        lines.append(f"All {plural(archive['current_mailbox_ids_valid'], 'message')} in the current mailbox inventory "
                     "are now associated with verified archive files. The combined index has "
                     f"{plural(archive['indexed_records'], 'record')}.")
        lines.append("")
        lines.append(f"All {plural(archive['baseline_files_expected'], 'file')} present before this run are "
                     f"byte-for-byte unchanged, and all {archive['baseline_record_ids_expected']:,} previous database "
                     "row IDs remain present. All saved-content hashes and database integrity checks passed."
                     + (f" The existing {plural(facts['txt_files'], 'email TXT file')} remain intact."
                        if facts["txt_files"] else ""))
    else:
        lines.append("VERIFICATION FOUND PROBLEMS: " + json.dumps(facts["verification"]["error_counts"])
                     + ". See verification.json beside this report.")
    lines.append("")
    identity = facts["identity"]
    reconciled = len(identity["evidence_based_reconciliations"])
    if reconciled:
        lines.append(f"{plural(reconciled, 'long Message-ID value')} {'was' if reconciled == 1 else 'were'} shortened "
                     "in the list response. Independent per-message metadata confirmed the full identity; the email "
                     "files were saved unchanged.")
    else:
        lines.append("Every downloaded message's Message-ID matched the mailbox listing; none needed reconciliation.")
    if identity["identity_header_unavailable"]:
        lines.append(f"{plural(identity['identity_header_unavailable'], 'message')} had no Message-ID to compare.")
    gone = facts["verification"]["previous_inventory"]
    if gone and gone["gone_from_mailbox"]:
        lines.append("")
        lines.append(f"{plural(gone['gone_from_mailbox'], 'message')} from the {facts['previous_run_day']} mailbox "
                     "inventory are no longer in the mailbox; their archived copies remain in this backup.")
    lines.append("")
    if facts["verification"]["complete"] and facts["import_complete"]:
        lines.append("No missing messages or unresolved errors remain for this captured inventory.")
    else:
        lines.append(f"The import reported {facts['import_missing']:,} missing messages and "
                     f"{facts['import_unresolved']:,} unresolved errors; see the import audit.")
    lines.append("Cloud-linked files, the separate online archive, and messages outside the accessible inventory "
                 "were not downloaded. This run used Graph Explorer, signed in by the user, and the offline "
                 "importer; no unattended sync was installed.")
    lines.append("")
    lines.append(f"Import audit: {facts['audit']}")
    lines.append("Verification and the pre-run database snapshot are saved beside this report.")
    lines.append(f"Verified: {datetime.now().astimezone().isoformat()}")
    return "\n".join(lines) + "\n"


def cmd_finish(paths, args):
    plan = load_plan(paths)
    if (paths.work / "finished.json").exists():
        raise RunError("This run already finished. Run cleanup.", code=2)
    mailbox = read_json(paths.work / "mailbox-inventory.json", "The mailbox inventory")
    source = plan["source"]
    if plan["missing"] == 0:
        mapped = archived_source_ids(paths, source)
        unmapped = sum(1 for item in mailbox["messages"] if item["id"] not in mapped)
        if unmapped:
            raise RunError(f"{plural(unmapped, 'mailbox message')} are not in the archive although the plan found "
                           "none missing; rerun plan with --replan.")
        newest = max((item["receivedDateTime"] for item in mailbox["messages"]), key=parse_time, default=None)
        write_json(paths.work / "finished.json", {"finished_at": now_iso(), "complete": True, "run": None})
        print(f"Nothing new: all {plural(len(mailbox['messages']), 'message')} in the mailbox were already backed up"
              + (f" (newest {local_moment(newest)})." if newest else ".") + " No run folder was written.")
        return 0

    extract = read_json(paths.work / "extract.json", "The extract summary (run extract first)")
    if extract["unrun"] or extract["not_downloaded"]:
        raise RunError("Some planned messages were not downloaded; run extract and follow its next step.")
    freshness = None
    if not args.no_freshness:
        freshness = read_json(paths.work / "freshness-check-final.json",
                              "The newest-mail check (run the newest-50 query after the last batch, export, "
                              "collect batches --replace and extract again)")
    check = importer.import_directory(paths.export, paths.archive, check=True)
    if not check["complete"]:
        print(json.dumps({key: check[key] for key in ("expected", "succeeded", "missing", "unresolved_errors")}))
        raise RunError("The downloads did not validate; nothing was imported.")
    metadata_path = paths.work / "message-metadata.json"
    metadata = read_json(metadata_path, "message-metadata.json") if metadata_path.exists() else {}
    identity = identity_check(paths, metadata)
    if identity["mismatches"]:
        raise RunError(f"{plural(len(identity['mismatches']), 'downloaded message')} did not match the listing's "
                       "Message-ID; nothing was imported.")
    if identity["unresolved_truncations"]:
        raise RunError("These messages have long Message-IDs that need a per-message check before import. Run each "
                       "GET in Graph Explorer, export, collect batches --replace, extract and finish again:\n"
                       + "\n".join(item["url"] for item in identity["unresolved_truncations"]))

    run = new_run_dir(paths)
    baseline = take_baseline(paths, run, source)
    inventory = read_json(paths.export / "inventory.json", "The planned inventory")
    stamp = (extract.get("freshness") or {}).get("captured_at")
    write_json(run / "inventory.json", {**inventory, "freshness_checked_at": stamp})
    write_json(run / "mailbox-inventory.json", {**mailbox, "freshness_checked_at": stamp})
    if freshness is not None:
        write_json(run / "freshness-check-final.json", freshness)
    write_json(run / "pre-import-verification.json", {
        "mode": "pre-import", "finished_at": now_iso(), "scope_expected": plan["missing"],
        "current_mailbox_inventory": plan["mailbox"],
        "transport": {key: check[key] for key in ("expected", "succeeded", "missing", "batches", "unresolved_errors",
                                                  "earliest_received", "latest_received", "complete")},
        "mime_identity": {key: value for key, value in identity.items() if key != "unresolved_truncations"},
        "complete": True})
    write_json(run / "plan.json", plan)
    write_json(run / "extract.json", extract)

    report = importer.import_directory(paths.export, paths.archive, check=False)
    previous = previous_run(paths, exclude=run)
    previous_mailbox = read_json(previous / "mailbox-inventory.json", "The previous run's inventory") if previous else None
    verification = verify(paths, baseline, mailbox, inventory, freshness, source, previous_mailbox)
    write_json(run / "verification.json", verification, indent=2)

    statuses = index_statuses(report)
    counts = Counter(statuses.values())
    cutoff = parse_time(plan["previous"]["latest_received"]) if plan.get("previous") else None
    older = {index for index, item in enumerate(inventory["messages"])
             if cutoff is not None and parse_time(item["receivedDateTime"]) <= cutoff}
    older_saved = sum(1 for index, status in statuses.items() if index in older and status == "saved")
    with closing(connect_ro(paths.db)) as con:
        parts, with_attachments = con.execute(
            "SELECT COALESCE(SUM(a.attachment_count), 0), COALESCE(SUM(a.attachment_count > 0), 0) "
            "FROM emails e JOIN email_archive a ON a.email_id = e.id WHERE e.id > ?",
            (max(baseline["email_row_ids"], default=0),)).fetchone()
    newest = max((item["receivedDateTime"] for item in mailbox["messages"]), key=parse_time)
    previous_run_day = None
    if previous:
        match = re.match(r"verified-(\d{4})(\d{2})(\d{2})", previous.name)
        if match:
            day = datetime(int(match.group(1)), int(match.group(2)), int(match.group(3)))
            previous_run_day = f"{day:%B} {day.day}"
    facts = {"today": f"{datetime.now():%B} {datetime.now().day}, {datetime.now().year}", "archive": str(paths.archive),
             "missing": plan["missing"], "older": len(older), "newer": plan["missing"] - len(older),
             "older_known": plan["older_missing_message_id_archived"],
             "previous_day": local_day(plan["previous"]["finished_at"], year=False)
             if plan.get("previous") and plan["previous"].get("finished_at") else None,
             "counts": {key: counts.get(key, 0) for key in ("saved", "already", "upgraded", "recovered")},
             "older_saved": older_saved, "newer_saved": counts.get("saved", 0) - older_saved,
             "attachment_parts": parts, "attachment_messages": with_attachments, "newest": local_moment(newest),
             "verification": verification, "identity": identity, "previous_run_day": previous_run_day or "previous",
             "txt_files": sum(1 for item in baseline["files"] if item["path"].lower().endswith(".txt")),
             "import_complete": report["complete"], "import_missing": report["missing"],
             "import_unresolved": report["unresolved_errors"], "audit": report.get("audit_path", "(not written)")}
    text = render_report(facts)
    write_private(run / "backup-report.txt", text)
    complete = report["complete"] and verification["complete"]
    if complete:
        write_json(paths.work / "finished.json", {"finished_at": now_iso(), "complete": True, "run": str(run),
                                                   "audit": report.get("audit_path")})
    print(text)
    print(json.dumps({"complete": complete, "run": str(run), "new_records": counts.get("saved", 0),
                      "duplicates": counts.get("already", 0), "error_counts": verification["error_counts"]}))
    return 0 if complete else 1


def cmd_cleanup(paths, args):
    if paths.work.exists():
        if not (paths.work / MARKER).is_file():
            raise RunError(f"Refusing to delete {paths.work}: this script did not create it.", code=2)
        unfinished = (paths.work / "plan.json").exists() and not (paths.work / "finished.json").exists()
        if unfinished and not args.force:
            raise RunError("The run in the work folder has not finished, so its downloads are not in the archive "
                           "yet. Finish it, or delete it with cleanup --force and redo the run later.", code=2)
        size = sum(path.stat().st_size for path in paths.work.rglob("*") if path.is_file())
        shutil.rmtree(paths.work)
        print(f"Deleted the work folder ({size / 1e6:.1f} MB of temporary exports).")
    else:
        print("There is no work folder to delete.")
    leftovers = sorted(path.name for path in paths.downloads.glob("graph.microsoft.com_*.har"))
    if leftovers:
        print("Graph Explorer exports still in Downloads: " + ", ".join(leftovers))
    print("Next: delete today's Graph Explorer history (History, Today, trash icon, Delete).")
    return 0


COMMANDS = {"status": cmd_status, "collect": cmd_collect, "plan": cmd_plan, "show-batch": cmd_show_batch,
            "retry-body": cmd_retry_body, "extract": cmd_extract, "finish": cmd_finish, "cleanup": cmd_cleanup}


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--archive", default=utils.BASE_DIR, help="archive folder (default: %(default)s)")
    parser.add_argument("--work", help="private work folder (default: ARCHIVE/.graph-work)")
    parser.add_argument("--downloads", default="~/Downloads", help="where exports are saved (default: %(default)s)")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("status", help="archive state, the last run, and unfinished work")
    collect = commands.add_parser("collect", help="move the newest Graph Explorer export into the work folder")
    collect.add_argument("name", choices=("inventory", "batches"))
    collect.add_argument("--timeout", type=float, default=180, help="seconds to wait for the export (default: 180)")
    collect.add_argument("--max-age", type=float, default=900, help="ignore exports older than this many seconds")
    collect.add_argument("--replace", action="store_true", help="take a newer export of the same kind")
    collect.add_argument("--poll", type=float, default=2.0, help=argparse.SUPPRESS)
    collect.add_argument("--settle", type=float, default=2.0, help=argparse.SUPPRESS)
    plan = commands.add_parser("plan", help="inventory and download batches from the inventory export")
    plan.add_argument("--top", type=int, default=INVENTORY_TOP, help="listing page size (default: 1000)")
    plan.add_argument("--replan", action="store_true", help="plan again from a newer inventory export")
    plan.add_argument("--allow-new-account", action="store_true", help="accept a mailbox not seen in the archive")
    show = commands.add_parser("show-batch", help="checksum and body of one planned batch")
    show.add_argument("number", type=int)
    retry = commands.add_parser("retry-body", help="a batch body for failed inventory indices")
    retry.add_argument("indices", type=int, nargs="+")
    commands.add_parser("extract", help="batch files and checks from the downloads export")
    finish = commands.add_parser("finish", help="validate, snapshot, import, verify and report")
    finish.add_argument("--no-freshness", action="store_true", help="finish without a newest-mail check")
    cleanup = commands.add_parser("cleanup", help="delete the work folder")
    cleanup.add_argument("--force", action="store_true", help="also delete an unfinished run")
    return parser


def main(argv=None):
    args = build_parser().parse_args(argv)
    paths = Paths(args.archive, args.work, args.downloads)
    try:
        return COMMANDS[args.command](paths, args)
    except RunError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return exc.code
    except importer.InvalidExport as exc:
        print(f"error: the export failed validation ({exc}).", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
