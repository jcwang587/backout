---
name: backup-emails
description: Run the routine incremental Outlook mail backup through Microsoft Graph Explorer in Claude's built-in Browser pane, then import, verify and report with graph_explorer_run.py. Use when the user asks to back up the emails, to continue or extend the saved email backup, or types /backup-emails.
---

# Routine email backup (Graph Explorer to ~/email_backup)

This procedure is settled: follow it, do not explore. `graph_explorer_run.py` in the repository root
does everything offline; you drive Graph Explorer in the built-in Browser pane (`mcp__Claude_Browser__*`).
Run each `python3 graph_explorer_run.py ...` command from the repository root. Keep a task list:
status and sign-in, mailbox listing, downloads, newest-mail check and export, import and verify, clean up.

## Rules

- The user signs in. Never click Sign in yourself (the pane blocks popups that agent clicks open) and
  never type credentials.
- Send only these calls: GET `/me`, GET `/organization`, GET the mailbox listing, GET per-message
  metadata, and POST `/$batch` with bodies printed by the script. Page JavaScript only reads Graph
  Explorer's state through the snippets below; it never sends requests or touches tokens.
- Exports contain private mail. `collect` moves them out of ~/Downloads at once; `cleanup` deletes them.
- Ask the user one question, in step 1. After their yes, run to the end without more questions unless a
  step fails.

## 1. Status, sign-in, one question

1. `python3 graph_explorer_run.py status`. If `work_folder.state` is "planned but not finished", an
   earlier run stopped partway: `cleanup --force` and start over (the archive does not depend on it).
   If it is "finished; cleanup pending", run `cleanup`.
2. `preview_start` with url `https://developer.microsoft.com/en-us/graph/graph-explorer`, then
   `show_pane` with pane `preview`.
3. find "Tenant". If the label under it reads "Sample", the user is signed out: `scroll_to` the
   "Sign in" button ref and send `.claude/skills/backup-emails/sign-in.png` with SendUserFile, captioned:
   the round person icon at the right end of the grey Graph Explorer bar.
4. End the turn with one blocked question: sign in (if needed) and OK this run, which saves two Graph
   Explorer exports to Downloads (moved at once to a private folder) and, after verification, deletes
   those temporary copies and today's Graph Explorer history (this cannot be undone; the archive keeps
   everything). Buttons: "Signed in, go ahead" and "Not now".

## 2. Mailbox listing

Find refs again after the page changes: "Query sample input" (URL box), "Run query",
"HTTP Request method", "Request Headers", "Request Body", "Header key", "Header value", "Add".

Setting a URL: `form_input` on the URL box ref; the ref then goes stale, so find "Query sample input"
again, left_click it and press Tab (Graph Explorer commits the URL only on blur). Before every Run,
check the stored request with snippet A and never run on a mismatch.

1. GET `https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName,mail`, Run.
2. GET `https://graph.microsoft.com/v1.0/organization?$select=id`, Run.
3. Request Headers tab: type `Prefer` into Header key and `IdType="ImmutableId"` into Header value, then
   click the "Add" ref. Snippet A must show exactly that one header from here on.
4. GET `https://graph.microsoft.com/v1.0/me/messages?$select=id,receivedDateTime,parentFolderId,internetMessageId&$orderby=receivedDateTime%20desc&$top=1000`,
   Run, snippet B. While `next` is true, run the same URL plus `&$skip=1000`, then `&$skip=2000`, and so on.
5. Export History (see below), then `python3 graph_explorer_run.py collect inventory`.
6. `python3 graph_explorer_run.py plan`. It refuses another account or an incomplete listing: fix what
   it says, export again, `collect inventory --replace`, and plan again. If `missing` is 0, go to 4.2.

## 3. Downloads

1. Request Body tab. Take one screenshot to locate the empty editor area; reuse that coordinate.
   Clear the editor (click it, cmd+a, Delete).
2. HTTP Request method: click its ref, then the "POST" ref. URL `https://graph.microsoft.com/v1.0/$batch`.
3. For each batch N from 1 to the plan's count, `python3 graph_explorer_run.py show-batch N` prints
   `sha16=...` and then the body. Use one browser_batch per batch: click the editor, cmd+a, Delete,
   `type` the body exactly, snippet A (POST, the $batch URL, that sha16, the Prefer header), click the
   "Run query" ref, wait 10 s, snippet B. While snippet B shows `loading: true`, wait 10 s and read it
   again (large attachments take 30 s or more); never press Run while it is loading. Expect `items` equal
   to the batch size and every status 200; note any `failedIds`.
4. Failed items (429, 503): after the last batch, `python3 graph_explorer_run.py retry-body <ids>` with
   the `failedIds` and run that body the same way. A 404 means the message was deleted after the listing;
   report it.
5. If plan printed `metadata_checks`: clear the editor, method GET, run each URL.
6. Newest-mail check: clear the editor, method GET, the step 2.4 URL with `$top=50` and no `$skip`, Run,
   snippet B.
7. Export History, then `python3 graph_explorer_run.py collect batches`.

## 4. Import and verify

1. `python3 graph_explorer_run.py extract`. Exit 0 means every batch, retried item and the newest-mail
   check are in the export. Otherwise do its `next` step in Graph Explorer, export again,
   `collect batches --replace`, and extract again.
2. `python3 graph_explorer_run.py finish`. It validates the downloads, snapshots the archive, imports,
   verifies and writes `~/email_backup/runs/verified-*/backup-report.txt`. Exit 0 means complete. Never
   repair the archive by hand; report what finish printed.

## 5. Clean up (approved in step 1)

1. `python3 graph_explorer_run.py cleanup`.
2. Open History (see below), click the "Delete Today queries" ref, then the dialog's "Delete" ref.
   Snippet C must return `historyItems: 0`.

## 6. Reply

In the user's language: the newest email received, new records and duplicates, older messages under
new mailbox IDs, attachments, that earlier files and records are unchanged and all checks passed,
messages gone from the mailbox (still archived), anything that failed, the run folder, and that the
temporary copies and today's history were deleted.

## Exporting History

1. Scroll to the top and take a screenshot. Click the small sidebar icon at the left end of the grey
   "Graph Explorer" bar by coordinate (clicking its "Toggle sidebar" ref does nothing), then click
   "History" in the sidebar by coordinate (it has no accessible name).
2. find "Export Today queries" and click its ref. The pane reports a download and a save dialog you
   cannot see; the file usually lands in ~/Downloads within a minute anyway. `collect` waits up to
   180 s; if it exits 3, ask the user to click Save in the dialog, then run `collect` again.
3. Close the sidebar with the same icon before the next query.

## Known quirks

- Typing into a URL box that already has text joins two URLs: always set URLs with `form_input`.
- "No resource was found matching this query" under the URL box is harmless for `$batch`.
- If `show_pane` says the session is not open in any window, tell the user to open it.

## Snippets (javascript_tool)

A: check the stored request before Run. Set WANT; `headers` is '' before step 2.3, and `sha16` is ''
whenever the editor is empty (every GET).

```js
await (async () => {
  const WANT = {verb: 'POST', url: 'https://graph.microsoft.com/v1.0/$batch', sha16: 'SHA16', headers: 'Prefer=IdType="ImmutableId"'};
  const el = document.querySelector('[aria-label="Query sample input"]');
  const key = Object.keys(el).find(k => k.startsWith('__reactFiber'));
  for (let f = el[key]; f; f = f.return) {
    const store = f.memoizedProps && f.memoizedProps.store;
    if (!store || typeof store.getState !== 'function') continue;
    const q = store.getState().sampleQuery;
    const body = String(q.sampleBody || '');
    const d = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(body));
    const sha16 = body ? [...new Uint8Array(d)].map(x => x.toString(16).padStart(2, '0')).join('').slice(0, 16) : '';
    const got = {verb: q.selectedVerb, url: q.sampleUrl, sha16, headers: (q.sampleHeaders || []).map(h => h.name + '=' + h.value).join('|')};
    for (const k of Object.keys(WANT)) if (got[k] !== WANT[k]) throw new Error('mismatch ' + k + ': ' + JSON.stringify(got));
    return got;
  }
  throw new Error('Graph Explorer store not found');
})()
```

B: read the result of the last Run.

```js
(() => {
  const el = document.querySelector('[aria-label="Query sample input"]');
  const key = Object.keys(el).find(k => k.startsWith('__reactFiber'));
  let loading = null;
  for (let f = el[key]; f; f = f.return) {
    const store = f.memoizedProps && f.memoizedProps.store;
    if (store && typeof store.getState === 'function') { loading = store.getState().graphResponse.isLoadingData; break; }
  }
  const out = [];
  for (const m of window.monaco.editor.getModels()) {
    const v = m.getValue();
    if (!v || v.startsWith('{"requests"')) continue;
    try {
      const j = JSON.parse(v);
      if (Array.isArray(j.responses)) {
        const statuses = {}, failedIds = [];
        for (const r of j.responses) { statuses[r.status] = (statuses[r.status] || 0) + 1; if (r.status !== 200) failedIds.push(r.id); }
        out.push({items: j.responses.length, statuses, failedIds, chars: v.length});
      } else if (Array.isArray(j.value)) {
        out.push({count: j.value.length, newest: j.value.length ? j.value[0].receivedDateTime : null, next: !!j['@odata.nextLink']});
      } else {
        out.push({error: j.error ? j.error.code : null, keys: Object.keys(j).slice(0, 5)});
      }
    } catch (e) { out.push({unparsed: v.length}); }
  }
  return {loading, out};
})()
```

C: count the History entries Graph Explorer keeps.

```js
await (async () => {
  const db = await new Promise((ok, no) => { const r = indexedDB.open('GE_V4'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
  const count = await new Promise(ok => { const r = db.transaction('history', 'readonly').objectStore('history').count(); r.onsuccess = () => ok(r.result); r.onerror = () => ok('error'); });
  db.close();
  return {historyItems: count};
})()
```
