# PLAN — architecture and locked decisions

Companion to `docs/SPEC.md`. Everything here is a decision unless marked
**UNKNOWN**; unknowns are resolved by `scripts/probe_kiwi.py` before the code
that depends on them is written.

## 1. Architecture

```
Streamlit app.py  (UI, session_state, st.data_editor, st.dialog)
      │  plain dataclasses / bytes
      ├── services/excel_engine.py   openpyxl + Pillow, no network, no streamlit
      ├── services/kiwi_client.py    tcms-api wrapper, no streamlit
      └── services/schema.py         the one column contract
```

Rules:

- `app.py` may import `services`; `services` never imports `app` or `streamlit`.
- `excel_engine` does no I/O: takes/returns `bytes`.
- `kiwi_client` holds no credentials on disk and never caches across sessions.
- All errors crossing into the UI are `ServiceError` (message safe to display),
  never raw tracebacks.

## 2. Data model

```python
@dataclass
class ExportRow:
    execution_id: int
    case_id: int
    summary: str
    steps_text: str          # plain text, HTML stripped
    current_status: str
    references: list[tuple[str, bytes]]  # (filename, image bytes), all case images

@dataclass
class EvidenceImage:
    data: bytes
    ext: str                 # png/jpg/gif from content sniff
    source_row: int          # 1-based Excel row it was anchored to
    reassigned_to: int | None  # execution id after QA review

@dataclass
class ParsedRow:
    row: int
    execution_id: int | None
    case_id: int | None
    summary: str
    client_status: str | None    # None/"" = no change
    notes: str
    evidence: list[EvidenceImage]
    flags: list[str]
    include: bool                # default False if any blocking flag

@dataclass
class SyncResult:
    execution_id: int
    status_written: bool
    comment_written: bool
    attachments_written: int
    attachment_mode: str        # "execution" | "case-fallback" | "none"
    error: str | None
```

## 3. Session state

| Key | Type | Cleared on |
|---|---|---|
| `tcms` | `TCMS` object | disconnect / reload |
| `run_id` | int | new export |
| `export_bytes` | bytes | new export |
| `parsed` | `list[ParsedRow]`, flags, orphans | new upload |
| `qa_edits` | dict execution_id → status/notes | new upload |
| `synced` | set execution_id | disconnect |

Only `run_id`, the current workbook bytes and the parse result live in the
session; everything else is recomputed.

## 4. Locked Excel schema

`services/schema.py` is the only place these numbers exist.

| Col | Field | 1-based | 0-based anchor | Width | Row 2+ | Locked |
|---|---|---|---|---|---|---|
| A | Execution_ID | 1 | 0 | 12 | int on the block's first row | hidden, locked |
| B | Case_ID | 2 | 1 | 12 | int on the block's first row | hidden, locked |
| C | Test Case & Steps | 3 | 2 | 70 | one cell per step, wrap, top | locked |
| D | Reference Image | 4 | 3 | 26 | `Open references (n)` link to the gallery | locked |
| E | Status | 5 | 4 | 14 | merged down the block, dropdown | **editable** |
| F | Client Notes / Issue | 6 | 5 | 45 | merged down the block, wrap, top | **editable** |
| G | Evidence Screenshot | 7 | 6 | 26 | empty (client pastes), one row per step | **editable** |

Constants:

- Sheet `Test Run`, header in row 1 (height 30, bold, frozen at `A2`), data from
  row 2. Each execution is a **block**: its first row carries A/B/D and the case
  title, then one row per **step** — the whole step (heading, "Do this", expected
  result, screenshot name) is the text of a single cell.
- A step starts at a paragraph beginning `Step N`; following paragraphs belong to
  it until the next one. Preamble paragraphs (before you start, automated twin,
  recording the result) stay as their own rows.
- Row height is estimated from the wrapped line count (15 pt per line at 66
  chars, 20 pt minimum, capped at Excel's 409). Steps longer than ~27 lines are
  clipped by Excel itself; the cell still holds the full text.
- Blocks alternate a light grey fill (`F2F2F2`) and every block is outlined
  with a medium grey border, so one case reads as one card.
- E and F are merged down the block: one status and one note per case, not one
  per step.
- Headers exactly: `Execution_ID`, `Case_ID`, `Test Case & Steps`,
  `Reference Image`, `Status`, `Client Notes / Issue`, `Evidence Screenshot`.
- Status list: `PASSED`, `FAILED`, `BLOCKED` (blank allowed = no change).
- Protection: `ws.protection.sheet = True`, password `qa-export`
  (deterrence only, see SPEC E11). Only E/F/G cells get
  `Protection(locked=False)`.
- `TestCase.text` is HTML-escaped Markdown: unescape first, turn `<img>` into
  `[screenshot: <file>]`, strip tags, then drop `**`, backticks, heading and
  bullet markers. Skipped screenshot lines whose filename the step already names.
- References: every image attached to the case goes to a second sheet
  `References`, one per two rows, filename in column A, JPEG ≤ 900 px stored and
  scaled to 400 px wide / 520 px tall (390 pt, under the row cap). Column D links
  to that block with an internal hyperlink. No network access is needed to read it.
- Data validation on each block's `E{first}:E{last}` range:
  `type="list"`, `formula1='"PASSED,FAILED,BLOCKED"'`, `allow_blank=True`,
  `showErrorMessage=True`, plus an input prompt. Do **not** set
  `showDropDown=True` — in OOXML that flag *hides* the dropdown.

`openpyxl` image anchors are **0-based**: column G is `col == 6`. This off-by-one
is the single most likely mapping bug; it is asserted in a test.

## 5. Export (Kiwi → xlsx)

`services/kiwi_client.fetch_run(tcms, run_id) -> list[ExportRow]`

Verified on the company server (Kiwi 17.2): `TestCase.get`/`TestRun.get` do not
exist, so everything is read with `filter({"pk": ...})` / `filter({...})`.

1. `run = exec.TestRun.filter({"pk": run_id})[0]`;
   `executions = exec.TestExecution.filter({"run": run_id})`.
2. Current status comes from the execution row's `status__name`; the id is
   `status`. `TestExecutionStatus.filter({})` is only needed for the reverse
   name → id lookup at sync time.
3. Per execution (dedupe by `case_id`):
   - `case = exec.TestCase.filter({"pk": case_id})[0]`.
   - summary = `case["summary"]` (also present as `case__summary`);
     steps text = `case["text"]` HTML-stripped: **unescape first** (Kiwi stores
     pasted HTML escaped), `<img>` → `[screenshot: <file>]`, then strip tags,
     `<br>`/`</p>` → newline.
   - references: `exec.TestCase.list_attachments(case_id)`, keep entries whose URL
     ends in an image extension, download **all** of them (see §7 download recipe:
     rewrite host, authenticated session). A failed download aborts that case's
     export with a per-row warning. Probe confirmed images are **attachments
     only**, not embedded in `text`/`notes`.
4. `services/excel_engine.build_workbook(rows) -> bytes` applies §4 and returns
   the saved `BytesIO`. Failures on one case (e.g. image download) do not abort
   the export; record a per-row warning surfaced in the UI.

`app.py` offers `st.download_button` with the bytes; nothing is written to disk.

## 6. Import (xlsx → staged rows)

`services/excel_engine.parse_workbook(data, valid_execution_ids) -> ParseResult`

1. `load_workbook(BytesIO(data), data_only=True)`. Never save a loaded workbook
   (it drops anchors/validations).
2. Header check: `A1:G1` must equal the tuple in `schema`. Otherwise raise
   `SchemaError` and load nothing (SPEC E1).
3. Values: `A`/`B` as int when numeric (tolerate `"123"`), `C` as label only,
   `E` upper-cased and validated against the list, `F` as text. Unknown enum
   value → flag `invalid status`, treated as no change.
4. Images: iterate `ws._images`, read `img.anchor._from.row/col` (both
   `OneCellAnchor` and `TwoCellAnchor` expose `_from`).
   - `col == 3` (D): ours → ignore (SPEC E4).
   - `col == 6` (G): evidence → `row = _from.row + 1`; find the block whose
     `first <= row <= last`; no block → orphan (E5/E6).
   - any other column → orphan with row/col (E5).
   - bytes via `img._data()`; extension sniffed with Pillow (`img.format` on
     loaded workbook images is unreliable).
5. Row-span overlap: `TwoCellAnchor` spans `_from.row.._to.row`; a
   `OneCellAnchor`/string anchor counts as its own row. An evidence image whose
   span touches more than one block flags `overlapping` on each (E7).
6. Media sanity (E10): count `xl/media/*` via `zipfile`; if it exceeds the
   number of images found on the sheet, add the one-time "paste with Ctrl+V"
   warning.
7. Flags: `unknown execution` (E2), `FAILED without notes` (E3), `overlapping`,
   `orphan image`, `invalid status`, `image > 5 MB` (E14).
   Blocking flags = `unknown execution`, `overlapping`, `orphan image`.
8. Return rows in sheet order, orphans, warnings. **No network calls.**

## 7. Kiwi integration

Verified by the probe against the company server (Kiwi 17.2). The probe report is
`.opencode/skills/kiwi-tcms-rpc/references/rpc_payloads.md`.

| Operation | RPC | Notes |
|---|---|---|
| auth | `TCMS(url + "/xml-rpc/", user, password).exec` | per-session, no storage; the URL must end in `/xml-rpc/` |
| run | `TestRun.filter({"pk": run_id})[0]` | `TestRun.get` removed in v17 |
| rows | `TestExecution.filter({"run": run_id})` | rows already carry `case__summary`, `status__name` |
| statuses | `TestExecutionStatus.filter({})` | resolve names → IDs at runtime |
| case | `TestCase.filter({"pk": case_id})[0]` | steps are `text`; `get_text` removed in v17 |
| case images | `TestCase.list_attachments(case_id)` | `{pk,url,owner_pk,owner_username,date}`; URL host is internal |
| image bytes | HTTP GET with Django session | nginx 403 without it; see recipe below |
| set status | `TestExecution.update(exec_id, {"status": status_id})` | server sets `tested_by`/`build` from the session user |
| comment | `TestExecution.add_comment(exec_id, text)` | prefix `[Client Validator] ` |
| evidence (modern) | `TestExecution.add_attachment(exec_id, filename, b64)` | method present on 17.2; permission proven by `--write-test` |
| evidence (fallback) | `TestCase.add_attachment(case_id, filename, b64)` | name `Run{run}_Exec{exec}_evidence{n}.{ext}` |

Image download recipe (one `requests.Session` per Streamlit session, lazily
created by `kiwi_client`):

1. Rewrite the attachment URL's scheme/host/port to the entered server's, keep
   the path.
2. If the session has no `sessionid` cookie: GET `/accounts/login/`, read the
   `csrfmiddlewaretoken`, POST `username`/`password`/token, keep cookies.
3. GET each image through that session; 403 after login is a real error.
4. Never log the session cookies or the rewritten URL.

Sync order per row: status → comment → attachments. Continue on error; results
collected as `SyncResult` (SPEC AC5.3). Attachment mode comes from
`system.listMethods()` at connect (`execution` when `TestExecution.add_attachment`
is listed) and is reported; the case fallback only trips if the call itself says
"Method not found". `add_attachment` returns `None` on success, so success is
"did not raise" — never `result is not None`.

Permissions the tester must have: `testruns.change_testexecution`,
`django_comments.add_comment`, `attachments.add_attachment` (modern mode),
`attachments.view_attachment`. Missing permission → row error naming it.

Filenames are generated, never derived from client text:
`Run{run}_Exec{exec}_evidence{n}.{ext}`.

## 8. Docker

- `Dockerfile`: `python:3.12-slim`, `PIP_NO_CACHE_DIR=1`,
  `PYTHONUNBUFFERED=1`, install `requirements.txt`, non-root `app` user,
  `EXPOSE 8501`, healthcheck using stdlib `urllib` (no `curl` in slim), and
  **`CMD ["streamlit","run",...]`, not `ENTRYPOINT`**, so
  `docker compose run --rm app pytest` works.
- `compose.yaml`: single `app` service, build `.`, `${APP_PORT:-8501}:8501`,
  `restart: unless-stopped`, optional `TCMS_URL` default hint only. No secrets in
  the compose file; credentials are typed into the UI.
- Health: `GET /_stcore/health` must return `ok`.
- Image contains no tests workbooks, no `.git`, no `.opencode`, no docs.

## 9. Tests (`pytest`, in-memory only)

| Test | Asserts |
|---|---|
| `test_schema_headers` | exporter headers == `schema.HEADERS` |
| `test_roundtrip_status_notes` | export → fill E/F → parse returns same values |
| `test_reference_images_never_evidence` | D anchors ignored; parse evidence empty |
| `test_evidence_maps_by_anchor` | G image at row r maps to that row's execution id |
| `test_orphan_image_flagged` | image in C or below last row becomes orphan |
| `test_overlapping_images_flagged` | intersecting spans flagged |
| `test_wrong_header_rejected` | renamed header raises `SchemaError` |
| `test_failed_blank_notes_flag` | E3 flag present, row unchecked |
| `test_parse_does_no_writes` | FakeExec raises on any write method |
| `test_sync_fallback_on_old_server` | modern call raises → case fallback used, mode reported |
| `test_sync_continues_after_error` | 1 failing + 1 good row → both reported |
| `test_filename_sanitized` | generated attachment name contains only run/exec/seq |

Fixtures are built in code (`BytesIO`), never stored as `.xlsx` in the repo.

## 10. Probe results and remaining unknowns

Resolved on the company server (Kiwi 17.2). Detail:
`.opencode/skills/kiwi-tcms-rpc/references/rpc_payloads.md`.

| # | Question | Result |
|---|---|---|
| U1 | exact server version | **17.2** |
| U2 | `TestExecution.add_attachment` exists | **yes**; write permission proven by `--write-test` (returns `None` on success — verify by listing) |
| U3 | `TestExecution.list_attachments` | **present** (returns `[]` when none) |
| U4 | attachment URL needs a session | **yes**: nginx 403 anonymous, 200 with Django session; host must be rewritten |
| U5 | how steps are stored | `TestCase.text` string (6k chars), `get_text` removed |
| U6 | reference images | attachments only; no `<img>` in text/notes |
| U7 | status names | all of PASSED/FAILED/BLOCKED present (plus ERROR/IDLE/PAUSED/RUNNING/WAIVED) |
| U8 | filter shapes | `{"run": id}`, `{"pk": id}`, `{}` all work; `.get` methods removed |
| U9 | attachment size limit | not probed; keep the 5 MB flag |

Left to verify: the Excel round trip in real Excel. `--write-test` proved
`add_comment` and `add_attachment` (execution mode; the call returns `None` on
success, so success is proven by listing attachments). A real 3-row sync then
proved `TestExecution.update` (status + `tested_by`), comments, and execution
attachments. This user cannot delete attachments (`Attachment.remove_attachment`
→ authentication failed), so probe artifacts stay in the run.

## 11. Deliberate v1 scope cuts

- One run per workbook; no run-to-run comparison.
- No per-step screenshots in the sheet body: the gallery is a flat, ordered list;
  the step text keeps a `[screenshot: <file>]` marker where Kiwi placed the image.
- Every case image is downloaded on every export (case 52 has 104); no caching, no
  dedupe across executions that share a case.
- No duplicate detection between syncs.
- No background jobs: sync is a blocking loop with a progress bar.
