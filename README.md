# Backout

Back up Outlook mail into a local `.eml` archive with a SQLite index. The default destination is `~/email_backup`, including an existing backup made by an older version. Python 3.9 or newer is required; the Mac backup and Graph importer use the Python standard library.

## Mac backup

Keep Microsoft Outlook running, then run these commands from this repository:

```sh
python3 mac/backup.py --check
python3 mac/backup.py --no-sync
```

`--check` inspects the mail Outlook exposes and reports its date coverage. It does not request synchronization or write backup files. `--no-sync` archives the currently accessible local mail without requesting synchronization.

For a backup that first requests Inbox synchronization:

```sh
python3 mac/backup.py
```

The script works through Outlook's scripting interface without activating its window, changing Outlook modes, restarting it, or launching it when closed. macOS may require Automation permission for the terminal running the script. Only account Inboxes receive explicit sync requests; the script does not assume those requests have completed.

The default includes all messages exposed by Outlook's local store. New Outlook can expose an old or incomplete store even when its visible inbox is current. A successful local backup therefore does **not** establish that all current cloud mail was captured. Check the reported newest date and account availability. `--check` checks visibility, not the completeness of every message's MIME or attachments.

Useful options:

```sh
python3 mac/backup.py --no-sync --folder Inbox
python3 mac/backup.py --no-sync --output /path/to/archive
python3 mac/backup.py --help
```

Messages with unavailable source, partial downloads, or missing expected attachment content are reported as failures. Rerunning retries safely.

## Import an approved Graph Explorer export

When the organization's approved [Microsoft Graph Explorer](https://developer.microsoft.com/en-us/graph/graph-explorer) can read the mailbox, save its ordinary read-only query results locally and import them offline:

```sh
python3 import_graph_export.py /path/to/export --check
python3 import_graph_export.py /path/to/export
```

Add `--output /path/to/archive` to choose another destination. The first command validates the export without writing an archive, database, or audit. The second merges valid messages into the existing archive and returns a nonzero exit status if the full inventory is incomplete. Valid messages can still be imported during an incomplete run.

The importer has no browser, network, or authentication code. Use Graph Explorer's normal authorized interface; no access-token capture, client impersonation, or reuse of its authentication in another application is part of this workflow. Independent unattended API backups still require access approved by the organization. An authorized Graph Explorer session alone does not establish that a separate application can sign in.

### Export format

The directory must contain:

- `inventory.json`: an object with `account` (email address), `tenant` (tenant UUID), `complete` (boolean), and `messages` (array). Every message requires its immutable Graph `id` and an offset-aware `receivedDateTime`; `parentFolderId` may also be retained. Set `complete: true` only after following every inventory `@odata.nextLink`.
- `batch-NNN-request.json`: the exact JSON batch request, containing at most 20 requests. Each request's string `id` is the message's zero-based index in `inventory.messages`. Its method is `GET`, its URL is `/me/messages/{URL-encoded-immutable-id}/$value`, and its headers include `Prefer: IdType="ImmutableId"`.
- `batch-NNN-response.json`: the complete, unchanged JSON response from that request. Match each request file to the response with the same batch number.

For inventory queries, also include `Prefer: IdType="ImmutableId"`. Graph's `/me/messages` includes ordinary mailbox folders, including Deleted Items; the separate online archive mailbox is outside this mail API's scope. See Microsoft's [message listing](https://learn.microsoft.com/en-us/graph/api/user-list-messages?view=graph-rest-1.0), [batch format](https://learn.microsoft.com/en-us/graph/json-batching), and [mail API scope](https://learn.microsoft.com/en-us/graph/api/resources/mail-api-overview?view=graph-rest-1.0). Keep the exported JSON locally: it contains private email content.

The importer checks request identities against the inventory, every individual HTTP status, missing responses, strict MIME decoding, and MIME structure. It handles literal MIME and the encoded MIME strings Graph can return even with `Content-Type: text/plain`. It reports counts and dates without printing subjects or bodies.

### Routine runs

`graph_explorer_run.py` builds that export directory from Graph Explorer's own History exports (`.har`) and finishes the run. In Claude Code, open this repository and run `/backup-emails` ([the skill](.claude/skills/backup-emails/SKILL.md)): you sign in to Graph Explorer and approve the run once, and the agent does the rest. By hand:

```sh
python3 graph_explorer_run.py status
python3 graph_explorer_run.py collect inventory   # after exporting today's History
python3 graph_explorer_run.py plan                # inventory and $batch bodies for unarchived messages
python3 graph_explorer_run.py show-batch 1        # checksum and body to run in Graph Explorer
python3 graph_explorer_run.py collect batches     # after the batches and a newest-50 listing
python3 graph_explorer_run.py extract
python3 graph_explorer_run.py finish              # validate, snapshot, import, verify, report
python3 graph_explorer_run.py cleanup
```

The account and tenant come from the export's `/me` and `/organization` results and must match the archive's earlier Graph imports. Work files stay in a private `~/email_backup/.graph-work` until `cleanup`. Each finished run writes `~/email_backup/runs/verified-*/` with its report, verification, inventories and a pre-run database copy. Like the importer, the script has no network, browser or credential code.

## Preservation and audit

Validated MIME is saved as `.eml`, retaining its headers, message bodies, and attachments present in the source. Existing backup files are retained. Exact-content hashes prevent duplicate imports of identical MIME; mailbox-specific provider IDs record provenance. Changed content is preserved as another version rather than discarded because its provider ID was seen before.

Older text backups are matched conservatively: a unique match requires the sender, subject, precise timestamp, and text body to agree. When a full MIME copy upgrades a matching record, the original file remains available. Ambiguous matches stay separate, so some apparent duplicates are intentionally preserved.

- Outlook run records: `~/email_backup/runs/outlook-*.json`. Inspect failure counts; a finished run can contain failed messages.
- Graph import audits: `~/email_backup/import_audits/graph-import-*.json`. These record expected/imported counts, inventory indices, hashes, statuses, and unresolved failures. `complete: true` requires coverage of the full supplied inventory. This does not prove coverage of mail outside that inventory or make the export a server-side snapshot.

Statistics for the default archive:

```sh
python3 stats.py
python3 stats.py 2026 10
```

Run the automated tests without accessing a real mailbox:

```sh
python3 -m unittest discover -s tests -v
```
