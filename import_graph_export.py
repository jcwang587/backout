"""Import saved Graph Explorer MIME batch responses without network or credentials.

Usage: python3 import_graph_export.py EXPORT_DIRECTORY [--output DIRECTORY] [--check]
The export directory contains inventory.json and matching batch-NNN-request.json /
batch-NNN-response.json files. Request IDs are zero-based inventory indices.
"""

import argparse
import base64
from collections import Counter
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import tempfile
from urllib.parse import unquote, urlsplit
import uuid

import utils


class InvalidExport(ValueError):
    """A sanitized error code, safe to include in a content-free audit."""


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise InvalidExport("duplicate_json_key")
        result[key] = value
    return result


def _read_json(path):
    try:
        return json.loads(path.read_text(encoding="utf-8"), object_pairs_hook=_unique_object)
    except InvalidExport:
        raise
    except (OSError, UnicodeError, ValueError) as exc:
        raise InvalidExport("unreadable_or_invalid_json") from exc


def load_inventory(path):
    inventory = _read_json(path)
    if not isinstance(inventory, dict):
        raise InvalidExport("invalid_inventory")
    account = inventory.get("account")
    tenant = inventory.get("tenant")
    messages = inventory.get("messages")
    if (not isinstance(account, str) or
            not re.fullmatch(r"[^\s:@]+@[^\s:@]+", account) or
            not isinstance(tenant, str) or not isinstance(messages, list)):
        raise InvalidExport("invalid_inventory_identity")
    try:
        tenant = str(uuid.UUID(tenant))
    except ValueError as exc:
        raise InvalidExport("invalid_inventory_tenant") from exc
    identities = set()
    for item in messages:
        if not isinstance(item, dict) or not isinstance(item.get("id"), str) or not item["id"]:
            raise InvalidExport("invalid_inventory_message")
        if item["id"] in identities:
            raise InvalidExport("duplicate_inventory_message")
        identities.add(item["id"])
        try:
            date = utils.parse_date(item.get("receivedDateTime"))
            if date.tzinfo is None:
                raise ValueError("Graph timestamps require an offset")
        except (TypeError, ValueError) as exc:
            raise InvalidExport("invalid_inventory_date") from exc
    return {**inventory, "account": account.casefold(), "tenant": tenant}


def _header(headers, name):
    if not isinstance(headers, dict):
        raise InvalidExport("invalid_headers")
    matches = [value for key, value in headers.items() if key.casefold() == name.casefold()]
    if len(matches) > 1:
        raise InvalidExport("ambiguous_header")
    if not matches or not isinstance(matches[0], str):
        raise InvalidExport("missing_header")
    return matches[0]


def decode_mime_response(response, *, date_hint=None):
    """Decode transport only; preserve the MIME's own transfer encodings."""
    body = response.get("body")
    if not isinstance(body, str):
        raise InvalidExport("mime_body_not_string")
    media_type = _header(response.get("headers"), "content-type").split(";", 1)[0].strip().casefold()
    if media_type.startswith("text/"):
        try:
            literal = body.encode("utf-8")
        except UnicodeError as exc:
            raise InvalidExport("invalid_mime_text") from exc
        try:
            utils.validate_mime_email(literal, date_hint=date_hint)
            return literal
        except ValueError:
            # Observed Graph batch responses label encoded MIME text/plain.
            # Only fall back when strict decoding yields valid MIME below.
            pass
    elif media_type not in {"application/octet-stream", "message/rfc822"}:
        raise InvalidExport("unsupported_mime_content_type")
    # Accept canonical base64url or base64 transport, possibly unpadded. Reject
    # whitespace, mixed alphabets, misplaced padding, and noncanonical bits.
    if (not re.fullmatch(r"[A-Za-z0-9_+/\-]*={0,2}", body) or
            (re.search(r"[+/]", body) and re.search(r"[_-]", body))):
        raise InvalidExport("invalid_mime_base64url")
    body = body.translate(str.maketrans("+/", "-_"))
    unpadded = body.rstrip("=")
    if len(unpadded) % 4 == 1 or ("=" in body and len(body) % 4):
        raise InvalidExport("invalid_mime_base64url")
    try:
        raw = base64.b64decode(unpadded + "=" * (-len(unpadded) % 4), altchars=b"-_", validate=True)
    except (ValueError, UnicodeError) as exc:
        raise InvalidExport("invalid_mime_base64url") from exc
    if base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=") != unpadded:
        raise InvalidExport("invalid_mime_base64url")
    if "=" in body and base64.urlsafe_b64encode(raw).decode("ascii") != body:
        raise InvalidExport("invalid_mime_base64url")
    try:
        utils.validate_mime_email(raw, date_hint=date_hint)
    except ValueError as exc:
        raise InvalidExport("invalid_or_incomplete_mime") from exc
    return raw


def _index(value, size):
    if not isinstance(value, str) or not re.fullmatch(r"0|[1-9][0-9]*", value):
        raise InvalidExport("invalid_request_id")
    index = int(value)
    if index >= size:
        raise InvalidExport("request_id_out_of_range")
    return index


def _validate_request(request, inventory):
    index = _index(request.get("id"), len(inventory["messages"]))
    if request.get("method") != "GET" or "body" in request:
        raise InvalidExport("request_not_read_only_get")
    url = request.get("url")
    if not isinstance(url, str):
        raise InvalidExport("request_url_mismatch")
    parts = urlsplit(url)
    prefix, suffix = "/me/messages/", "/$value"
    if (parts.scheme or parts.netloc or parts.query or parts.fragment or
            not parts.path.startswith(prefix) or not parts.path.endswith(suffix)):
        raise InvalidExport("request_url_mismatch")
    encoded_id = parts.path[len(prefix):-len(suffix)]
    try:
        actual_id = unquote(encoded_id, encoding="utf-8", errors="strict")
    except UnicodeError as exc:
        raise InvalidExport("request_url_mismatch") from exc
    if "/" in encoded_id or actual_id != inventory["messages"][index]["id"]:
        raise InvalidExport("request_url_mismatch")
    preference = _header(request.get("headers"), "prefer")
    if not re.search(r'(?:^|,)\s*IdType\s*=\s*"ImmutableId"\s*(?:,|$)', preference):
        raise InvalidExport("immutable_id_preference_missing")
    return index


def _batch_responses(document):
    # Accept Graph Explorer's original JSON, or an explicitly captured HTTP
    # wrapper. A successful outer status never substitutes for item statuses.
    if isinstance(document, dict) and "responses" not in document and "status" in document:
        if type(document["status"]) is not int or document["status"] != 200:
            raise InvalidExport("outer_http_failure")
        document = document.get("body")
    if not isinstance(document, dict) or not isinstance(document.get("responses"), list):
        raise InvalidExport("invalid_batch_response")
    return document["responses"]


def _write_audit(output, report):
    audit_dir = output / "import_audits"
    audit_dir.mkdir(parents=True, exist_ok=True)
    name = "graph-import-" + datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S") + "-" + uuid.uuid4().hex[:12] + ".json"
    destination = audit_dir / name
    fd, temporary = tempfile.mkstemp(prefix=".graph-audit-", dir=audit_dir)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(report, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.link(temporary, destination)
    finally:
        os.unlink(temporary)
    return str(destination)


def import_directory(export_dir, output=None, *, check=False):
    """Validate all exports; import every valid item and report any gaps.

    Invalid or missing items are never counted as backed up. Successful retries
    may resolve item errors; malformed batch structures remain audit failures.
    ``check`` does not initialize a database or write any files.
    """
    export_dir = Path(export_dir).expanduser().resolve()
    output = Path(output or utils.BASE_DIR).expanduser().resolve()
    inventory = load_inventory(export_dir / "inventory.json")
    source = "graph:" + inventory["tenant"] + ":" + inventory["account"]
    messages = inventory["messages"]
    report = {
        "schema_version": 1,
        "started_at": datetime.now(timezone.utc).isoformat(),
        "mode": "check" if check else "import",
        "source": source,
        "inventory_complete": inventory.get("complete") is True,
        "expected": len(messages),
        "batches": 0,
        "statuses": {key: 0 for key in ("validated", "saved", "already", "upgraded", "recovered")},
        "errors": [],
        "messages": [],
    }
    successes = set()
    dates = []
    con = None
    previous_base, previous_db = utils.BASE_DIR, utils.DB_PATH

    def error(code, batch=None, index=None, status=None):
        item = {"code": code}
        if batch is not None:
            item["batch"] = batch
        if index is not None:
            item["index"] = index
        if status is not None and type(status) is int:
            item["status"] = status
        report["errors"].append(item)

    if not report["inventory_complete"]:
        error("inventory_not_complete")
    request_paths = sorted(path for path in export_dir.glob("batch-*-request.json")
                           if re.fullmatch(r"batch-[0-9]+-request\.json", path.name))
    request_stems = {path.name.removesuffix("-request.json") for path in request_paths}
    for path in export_dir.glob("batch-*-response.json"):
        if re.fullmatch(r"batch-[0-9]+-response\.json", path.name):
            stem = path.name.removesuffix("-response.json")
            if stem not in request_stems:
                error("response_without_request", stem)
    try:
        for request_path in request_paths:
            batch = request_path.name.removesuffix("-request.json")
            report["batches"] += 1
            try:
                document = _read_json(request_path)
                if not isinstance(document, dict) or not isinstance(document.get("requests"), list):
                    raise InvalidExport("invalid_batch_request")
                requests = document["requests"]
                if not 1 <= len(requests) <= 20:
                    raise InvalidExport("invalid_batch_size")
            except InvalidExport as exc:
                error(str(exc), batch)
                continue
            string_ids = [item.get("id") for item in requests
                          if isinstance(item, dict) and isinstance(item.get("id"), str)]
            duplicate_ids = {item for item, count in Counter(string_ids).items() if count > 1}
            expected = {}
            for request in requests:
                index = None
                try:
                    if not isinstance(request, dict):
                        raise InvalidExport("invalid_request_entry")
                    index = _index(request.get("id"), len(messages))
                    if request["id"] in duplicate_ids:
                        raise InvalidExport("duplicate_request_id")
                    _validate_request(request, inventory)
                    expected[request["id"]] = index
                except (InvalidExport, ValueError) as exc:
                    error(str(exc) if isinstance(exc, InvalidExport) else "invalid_request_url", batch, index)
            try:
                responses = _batch_responses(_read_json(export_dir / (batch + "-response.json")))
            except InvalidExport as exc:
                for index in expected.values():
                    error(str(exc), batch, index)
                if not expected:
                    error(str(exc), batch)
                continue
            response_ids = [item.get("id") for item in responses
                            if isinstance(item, dict) and isinstance(item.get("id"), str)]
            repeated = {item for item, count in Counter(response_ids).items() if count > 1}
            seen = set()
            for response in responses:
                if not isinstance(response, dict) or not isinstance(response.get("id"), str):
                    error("invalid_response_entry", batch)
                    continue
                request_id = response["id"]
                if request_id not in expected:
                    error("unexpected_response_id", batch)
                    continue
                index = expected[request_id]
                seen.add(request_id)
                if request_id in repeated:
                    error("duplicate_response_id", batch, index)
                    continue
                if type(response.get("status")) is not int or response["status"] != 200:
                    error("inner_http_failure", batch, index, response.get("status"))
                    continue
                try:
                    raw = decode_mime_response(response, date_hint=messages[index]["receivedDateTime"])
                    utils.validate_mime_email(raw, date_hint=messages[index]["receivedDateTime"])
                except (ValueError, TypeError, UnicodeError) as exc:
                    error(str(exc) if isinstance(exc, InvalidExport) else "invalid_or_incomplete_mime", batch, index)
                    continue
                try:
                    if check:
                        status = "validated"
                    else:
                        if con is None:
                            utils.BASE_DIR, utils.DB_PATH = str(output), str(output / "backup.db")
                            con = utils.init_db()
                        result = utils.save_mime_email(
                            raw, con, source=source, source_id=messages[index]["id"],
                            date_hint=messages[index]["receivedDateTime"])
                        status = result["status"]
                        if status not in {"saved", "already", "upgraded", "recovered"}:
                            raise ValueError("Unknown archive result")
                    report["statuses"][status] += 1
                    successes.add(index)
                    dates.append(utils.parse_date(messages[index]["receivedDateTime"]).astimezone(timezone.utc))
                    report["messages"].append({"index": index, "batch": batch, "status": status,
                                               "bytes": len(raw), "sha256": hashlib.sha256(raw).hexdigest()})
                except Exception as exc:
                    # Exception strings may contain sender/subject-derived paths.
                    error("archive_write_failed:" + type(exc).__name__, batch, index)
            for request_id in expected.keys() - seen:
                error("missing_response", batch, expected[request_id])
    finally:
        if con is not None:
            con.close()
        utils.BASE_DIR, utils.DB_PATH = previous_base, previous_db
    report["succeeded"] = len(successes)
    report["missing_indices"] = sorted(set(range(len(messages))) - successes)
    report["missing"] = len(report["missing_indices"])
    for item in report["errors"]:
        item["resolved_by_success"] = item.get("index") in successes if "index" in item else False
    report["unresolved_errors"] = sum(not item["resolved_by_success"] for item in report["errors"])
    report["earliest_received"] = min(dates).isoformat() if dates else None
    report["latest_received"] = max(dates).isoformat() if dates else None
    report["complete"] = report["inventory_complete"] and report["missing"] == 0 and report["unresolved_errors"] == 0
    report["finished_at"] = datetime.now(timezone.utc).isoformat()
    if not check:
        try:
            report["audit_path"] = _write_audit(output, report)
        except OSError as exc:
            report["errors"].append({"code": "audit_write_failed:" + type(exc).__name__,
                                     "resolved_by_success": False})
            report["unresolved_errors"] += 1
            report["complete"] = False
    return report


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("export_directory", help="Saved inventory and Graph Explorer batch files")
    parser.add_argument("--output", default=utils.BASE_DIR, help="Existing or new local archive directory")
    parser.add_argument("--check", action="store_true", help="Validate exports only; write no archive, database, or audit")
    args = parser.parse_args(argv)
    try:
        report = import_directory(args.export_directory, args.output, check=args.check)
    except Exception as exc:
        code = str(exc) if isinstance(exc, InvalidExport) else type(exc).__name__
        print(json.dumps({"complete": False, "error": code}))
        return 1
    summary = {key: report[key] for key in (
        "mode", "expected", "succeeded", "missing", "statuses", "batches",
        "earliest_received", "latest_received", "unresolved_errors", "complete")}
    if "audit_path" in report:
        summary["audit_path"] = report["audit_path"]
    print(json.dumps(summary, indent=2))
    return 0 if report["complete"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
