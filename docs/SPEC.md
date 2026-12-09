# SPEC — Kiwi TCMS ⇄ Excel QA bridge

Status: draft for review. Source of truth: Kiwi TCMS. No database.

## 1. Purpose

Let a non-technical client validator record test results in a familiar Excel
workbook instead of learning Kiwi TCMS, while QA keeps full control of what is
written back to Kiwi. The app is internal-only, stateless, and lives on the
company VPN.

## 2. Users and trust boundaries

| Actor | Trust | Can do |
|---|---|---|
| QA operator | authenticated Kiwi user | export, review staging, edit notes/status, sync |
| Client validator | untrusted file, no account | edit columns N/O/P of the workbook only |
| Kiwi TCMS | system of record | own all test data, statuses, attachments |

All client-supplied content (statuses, notes, images) is treated as untrusted
input and validated before use. The app never authenticates a client.

## 3. Non-goals

- No database, no persistence of workbooks, images, or staging state after the
  session ends.
- No client login, no public URL, no sharing of Kiwi credentials.
- No write to Kiwi on file upload or on page load.
- No editing of test case definitions, steps, or plans in Kiwi.
- No multi-run workbooks, no scheduling, no email sending.
- No OCR or automatic interpretation of screenshots.
- No deduplication of repeated syncs (see E12).

## 4. Flows and acceptance criteria

### F1 — Per-session authentication

QA enters Kiwi URL, username, password in the sidebar; the app creates an
in-memory `tcms-api` session for that tester.

- AC1.1 A failed login shows an error and leaves export/sync disabled.
- AC1.2 Credentials are never written to disk, logs, or `session_state` beyond
  the live session object, and never displayed back.
- AC1.3 Disconnecting/reloading clears the session and returns to the login state.

### F2 — Export a test run to Excel

QA enters a Test Run ID. The app fetches every `TestExecution` in that run plus
its `TestCase` (summary/text) and reference image(s), then builds the workbook
defined in `docs/PLAN.md §4`.

- AC2.1 Workbook contains one block per execution, in stable `Execution_ID` order,
  with the exact header row from the schema in row 4 under a title/blurb banner.
  A block starts with the row carrying A/B and the case context (Manual ID, Kind,
  Test, Automated twin, Before you start), then **one row per step**: Step, Who,
  Username, Do this, Expected result and Reference screenshot each in their own
  column. Cells are ruled and alternate tests are filled light grey on C:M, so a
  block reads as one band; the yellow input columns never take the band.
- AC2.2 Columns A/B are hidden and locked; C–M are locked; sheet protection is on;
  only N (Result), O (What happened) and P (Your screenshot) are editable.
- AC2.3 Column N has a data-validation list `Pass,Fail,Blocked,Not applicable`;
  blank means "status unchanged". The per-case status synced to Kiwi is the worst
  step result (`FAILED` > `BLOCKED` > `PASSED` > `WAIVED`).
- AC2.4 Every image attached to the case is shown at readable size on a
  `References` sheet; column M links to that case's block. No reference image is
  ever placed on the main sheet.
- AC2.5 A case with no reference image still exports a normal block (M is blank or
  carries the screenshot name from the case text).
- AC2.6 Export works for runs with 0 rows (header only) and shows a warning.
- AC2.7 Filename is deterministic:
  `Run{run_id}_{run_name_slug}_export.xlsx` (no personal data in the name).
- AC2.8 Export never writes to Kiwi and never touches disk.

### F3 — Offline client validation

The client opens the workbook in Excel, chooses statuses, types notes, pastes
screenshots with Ctrl+V into column G, and returns the file.

- AC3.1 Sheet protection blocks edits outside N/O/P with a clear cell error.
- AC3.2 The workbook opens in Excel without a repair prompt (verified manually
  on the company Excel version at least once per schema change).
- AC3.3 The workbook contains no client-visible Kiwi credentials, internal URLs
  (other than the reference images themselves), or other runs' data.

### F4 — QA staging and review (mandatory gate)

QA uploads the returned workbook. The app parses it, shows a diff table, and
waits for explicit approval.

- AC4.1 Parsing performs zero RPC writes; a test asserts no
  `update`/`add_comment`/`add_attachment` call in the parse path.
- AC4.2 A file whose header row does not match the schema is rejected with one
  clear error; no rows are loaded.
- AC4.3 Each parsed row shows: include checkbox, `Execution_ID`, case summary,
  current Kiwi status, client status, client notes, evidence count, flags.
- AC4.4 Rows with blocking flags start unchecked; QA may still check them
  explicitly. Non-blocking flags never block sync.
- AC4.5 QA can edit status, edit/append notes, and reassign any evidence image
  to another row in the same run.
- AC4.6 QA can preview reference image vs. evidence image side by side for a
  row (`st.dialog`).
- AC4.7 Reassigning the last evidence image away from a row updates both rows'
  counts immediately.
- AC4.8 Nothing survives a page reload except the authenticated session.

### F5 — Batch sync

QA clicks "Sync Approved Rows".

- AC5.1 Only checked rows are synced, sequentially.
- AC5.2 Per row: status set, comment added as `[Client Validator] <notes>`
  (omitted if blank), then each evidence image attached.
- AC5.3 A failure in one row does not stop or roll back the others; the report
  shows per-row success/failure and the error text.
- AC5.4 The report shows exactly what was written, including the attachment mode
  used (execution attachment vs. case fallback).
- AC5.5 A row with no status change, no notes, and no evidence is skipped and
  reported as "nothing to sync".
- AC5.6 After sync, rows that succeeded are marked done and cannot be synced
  twice in the same session without an explicit re-arm.

## 5. Workbook contract

Full schema, protection and image rules: `docs/PLAN.md §4`. Summary:

| Col | Field | Access |
|---|---|---|
| A | Execution_ID | hidden, locked |
| B | Case_ID | hidden, locked |
| C–M | Manual ID … Reference screenshot | read-only |
| N | Result | editable dropdown (Pass/Fail/Blocked/Not applicable) |
| O | What happened (if not Pass) | editable |
| P | Your screenshot | editable, images anchored here |

**Decision (review item):** the kickoff context said "only columns D, E, F
editable" in prose but listed E/F/G in the table. This spec locks the table:
editable = **N, O, P** after the rework to the client's manual layout. Everything
the tool cannot sync back (Application/LOA no., Defect ID, Tested by, Date tested)
is deliberately absent.

## 6. Edge cases

| ID | Case | Required behavior |
|---|---|---|
| E1 | Wrong/renamed header row | reject file, no rows loaded |
| E2 | `Execution_ID` unknown or not in the selected run | row flagged `unknown execution`, unchecked, not syncable |
| E3 | A step marked `Fail` with blank `What happened` | flagged `FAILED without notes`, unchecked by default |
| E4 | Image anchored outside column P | orphan flag with its row/column, available for manual reassignment |
| E5 | Image in the header row or on the `References` sheet | gallery images are expected and counted; a stray image on the main sheet is an orphan |
| E6 | Image below the last data row | orphan flag, reassignable |
| E7 | Evidence images overlapping the same row span | both flagged `overlapping`, reassignment required |
| E8 | Several separate evidence images in one row | all attached to that execution |
| E9 | Blank status | "no change"; notes/evidence may still sync |
| E10 | Images inserted "in cell" (Excel 365) | not visible as anchors; if the zip has more media than mapped images, show a one-time warning to repaste with Ctrl+V |
| E11 | Client removed sheet protection | parsing still works; protection is deterrence, not security |
| E12 | Same workbook synced twice | duplicates are possible by design; the UI warns before a second sync |
| E13 | Kiwi < 15.3 (no execution attachments) | attach to parent TestCase as `Run{run}_Exec{exec}_evidence{n}.{ext}`; report the mode |
| E14 | Evidence image > 5 MB | flagged, still allowed; QA decides |
| E15 | Reference image download fails (403/timeout) | log in once via `/accounts/login/` and retry with the session; if it still fails, export the row without an image and warn — never silently drop a reference image |

## 7. Safety invariants (must always hold)

1. Upload/render paths issue no write RPC.
2. Evidence images come only from column G anchors.
3. No workbook, image, or credential is persisted server-side.
4. Every Kiwi write is traceable to one checked staging row and one QA click.
5. Client text is written as a comment, never executed, never used as a
   filename without sanitization.

## 8. Definition of done for v1

All acceptance criteria above pass, `pytest` covers the Excel round trip and the
no-write-on-upload invariant, the app runs from `docker compose up` with a green
healthcheck, and the probe report documents the real server version and
attachment behavior.
