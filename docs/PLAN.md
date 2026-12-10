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

| Col | Field | 1-based | 0-based anchor | Width | Row 5+ | Locked |
|---|---|---|---|---|---|---|
| A | Execution_ID | 1 | 0 | 12 | int on the block's first row | hidden, locked |
| B | Case_ID | 2 | 1 | 12 | int on the block's first row | hidden, locked |
| C | Manual ID | 3 | 2 | 10 | `DSP-E02`, repeated on every step row | locked |
| D | Group | 4 | 3 | 16 | first row only | locked |
| E | Test | 5 | 4 | 34 | first row only, bold | locked |
| F | Source | 6 | 5 | 34 | first row only | locked |
| G | Goal | 7 | 6 | 36 | first row only | locked |
| H | Step | 8 | 7 | 6 | step number, every row | locked |
| I | Who | 9 | 8 | 26 | every row | locked |
| J | Username (sign-in e-mail) | 10 | 9 | 34 | every row | locked |
| K | Do this | 11 | 10 | 62 | every row, wrap, top | locked |
| L | Expected result | 12 | 11 | 52 | every row, wrap, top | locked |
| M | Reference screenshot | 13 | 12 | 22 | filename, link to the gallery | locked |
| N | Result | 14 | 13 | 13 | yellow, dropdown, per step | **editable** |
| O | What happened (if not Pass) | 15 | 14 | 30 | yellow, per step | **editable** |
| P | Your screenshot | 16 | 15 | 18 | yellow, client pastes, per step | **editable** |

Constants:

- Sheet `Test Run` is laid out like the client's own manual: row 1 title (14 pt
  bold), row 2 the instruction blurb merged `A2:P2`, row 3 a spacer, row 4 the
  navy header (`1F3864`, white bold 10, centered, thin rules), data from row 5.
  Frozen at `F5` (keeps Manual ID / Group / Test visible), zoom 90.
- One execution = a block of **one row per step**. C–G carry the case context on
  the block's first row; C repeats on every row so a printed block still has its
  ID. Every cell C:P gets a thin rule, and alternate blocks are filled `F2F2F2`
  on C:M — the client sees one case as one grey band, while N:P stay yellow.
- Current Kiwi cases are BDD scripts: `Goal:`, `Who:`, `Status:` and
  `Group: <x>. Source: `x.feature`.` are read as labels, and each
  `Given/When/Then/And` bullet becomes its own row — Given/When in K, Then in L.
  `Status:` and `Recording the result:` are dropped (the row-2 blurb covers the
  latter).
- Legacy manuals still parse: a step starts at a paragraph beginning
  `Step N — who`; inside it, the lines `Do this`, `Expected result` and
  `Reference screenshot: <file>` fill K, L and M; a `Sign-in:` line fills J and is
  removed from K; anything unlabelled stays in K, so an arbitrary Kiwi case still
  exports. `Before you start:` → G, `Automated twin:` → F.
- E holds the case title with the `UAT-LS-01 · ` prefix removed (C already
  carries it).
- Row heights: none are set on data rows; Excel auto-fits wrapped text and caps
  at its 409 pt limit. A step longer than ~27 lines is clipped by Excel, but the
  cell still holds the full text.
- Headers exactly (A→P): `Execution_ID`, `Case_ID`, `Manual ID`, `Group`,
  `Test`, `Source`, `Goal`, `Step`, `Who`, `Username (sign-in e-mail)`,
  `Do this`, `Expected result`, `Reference screenshot`, `Result`,
  `What happened (if not Pass)`, `Your screenshot`.
- Result dropdown: `Pass`, `Fail`, `Blocked`, `Not applicable`; column N gets
  conditional formatting (green/red/amber/grey). On import they map to Kiwi
  `PASSED`, `FAILED`, `BLOCKED`, `WAIVED`.
- Protection: `ws.protection.sheet = True`, password `qa-export`
  (deterrence only, see SPEC E11). Only N/O/P cells get
  `Protection(locked=False)`.
- `TestCase.text` is HTML-escaped Markdown: unescape first, turn `<img>` into
  `[screenshot: <file>]`, strip tags, then drop `**`, italics, backticks, heading
  and bullet markers.
- References: every image attached to the case goes to a second sheet
  `References`, one per two rows, filename in column A, JPEG ≤ 900 px stored and
  scaled to 400 px wide / 520 px tall (390 pt, under the row cap). Column M links
  to that block with an internal hyperlink. No network access is needed to read it.
- Data validation on each block's `N{first}:N{last}` range:
  `type="list"`, `formula1='"Pass,Fail,Blocked,Not applicable"'`,
  `allow_blank=True`, `showErrorMessage=True`, plus an input prompt. Do **not**
  set `showDropDown=True` — in OOXML that flag *hides* the dropdown.

`openpyxl` image anchors are **0-based**: column P is `col == 15`. This off-by-one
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
2. Header check: row 4 (`schema.HEADER_ROW`), columns A:P must equal the tuple in
   `schema`. Otherwise raise `SchemaError` and load nothing (SPEC E1).
3. Values: `A`/`B` as int when numeric (tolerate `"123"`), `C` marks a data row,
   `N` lower-cased and mapped through `RESULT_TO_STATUS`, `O` as text per step.
   Unknown enum value → flag `invalid status`, treated as no change.
4. Images: iterate `ws._images`, read `img.anchor._from.row/col` (both
   `OneCellAnchor` and `TwoCellAnchor` expose `_from`).
   - `col == 15` (P): evidence → `row = _from.row + 1`; find the block whose
     `first <= row <= last`; no block → orphan (E5/E6).
   - any other column → orphan with row/col (E5). The main sheet carries no
     reference images (they live on `References`), so there is no ignore case.
   - bytes via `img._data()`; extension sniffed with Pillow (`img.format` on
     loaded workbook images is unreliable).
5. Row-span overlap: `TwoCellAnchor` spans `_from.row.._to.row`; a
   `OneCellAnchor`/string anchor counts as its own row. An evidence image whose
   span touches more than one block flags `overlapping` on each (E7).
6. Media sanity (E10): count `xl/media/*` via `zipfile`; if it exceeds the
   number of images found on all sheets, add the one-time "paste with Ctrl+V"
   warning.
7. Per-case verdict: the worst step result wins — `FAILED` > `BLOCKED` >
   `PASSED` > `WAIVED`; no result at all = no change. Notes are joined as
   `Step N: <what happened>` so the Kiwi comment names the step.
   Flags: `unknown execution` (E2), `FAILED without notes` (E3, a Fail row with
   no note), `overlapping`, `invalid status`, `evidence > 5 MB` (E14).
   Blocking flags = `unknown execution`, `overlapping`, `invalid status`.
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
