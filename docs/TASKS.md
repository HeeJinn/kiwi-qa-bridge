# TASKS — implementation slices

Each slice is independently verifiable. Do not start a slice whose prerequisite
is unverified. Commit after each slice passes.

Legend: ✔ done, ⏳ next, ☐ todo.

## T0 ✔ Repository scaffold and SDD docs

Files: `AGENTS.md`, `docs/{SPEC,PLAN,TASKS}.md`, `.gitignore`, `.dockerignore`,
`requirements.txt`, directory tree (incl. `services/schema.py` placeholder in T2).
Verification: `git status` clean after the first commit; docs reviewed by the
user. Non-goals: no application logic.

## T1 ✔ Kiwi probe (`scripts/probe_kiwi.py`)

Ran against the company server: Kiwi 17.2, execution attachments available,
media needs a Django session and host rewrite. Report is committed at
`.opencode/skills/kiwi-tcms-rpc/references/rpc_payloads.md`.

`--write-test` proved `add_comment` and `add_attachment`; a real 3-row sync then
proved `TestExecution.update`, comments and evidence uploads end to end.

Goal: replace every **UNKNOWN** in `docs/PLAN.md §10` with a verified fact.

Must do, printing a short readable report and writing sanitized JSON/markdown to
`.opencode/skills/kiwi-tcms-rpc/references/rpc_payloads.md`:

1. Prompt for URL/username/password (`getpass`), log in, print server version.
2. Print `TestExecutionStatus` names/IDs; flag missing required names (U7).
3. `TestRun.get` + `TestExecution.filter` for an interactive run id; print field
   names only (U8).
4. `TestCase.get` on one case: is `text` HTML/plain, length, whether it contains
   `<img` (U5/U6).
5. `TestCase.list_attachments`: count, keys, URL host as `<host>` (U4/U6).
6. Download the first image attachment with and without the session; report
   status (U4) — never print the URL.
7. Optionally update/add_comment/add_attachment **only if** the user passes
   `--write-test` and confirms; delete nothing, use a throwaway comment string
   `[probe] connectivity check`. Report whether `add_attachment` exists (U2/U3).

Files: `scripts/probe_kiwi.py`; update `docs/PLAN.md §10` and both skill files.
Non-goals: no app code, no schema inference beyond what is printed.
Verification: script runs against the real server; report contains no
credentials, IPs, hostnames, attachment URLs, usernames, or client data; the
skill file has no remaining placeholders for U1–U9.

## T2 ✔ `services/schema.py` + export engine

Goal: `build_workbook(rows) -> bytes` matching `PLAN §4` exactly.

Files: `services/schema.py`, `services/excel_engine.py`, `tests/test_excel_engine.py`.
Non-goals: no Kiwi calls, no UI, no parsing yet (header constants only).
Verification: `pytest` — headers match, E/F/G unlocked, A/B hidden, dropdown
present, reference image anchored in D, saved bytes reopen without warnings.
Manual: open the file in Excel once, confirm dropdown and protection.

## T3 ✔ Import engine

Goal: `parse_workbook(data, valid_ids) -> ParseResult` per `PLAN §6`.

Files: `services/excel_engine.py`, `tests/test_excel_engine.py`.
Non-goals: no syncing, no reassignment persistence (the UI holds edits).
Verification: tests from `PLAN §9` covering round trip, column-G-only extraction,
orphans, overlap, wrong header, FAILED-without-notes, and "parse does no writes".

## T4 ✔ Kiwi fetch (export data)

Goal: `fetch_run(tcms, run_id) -> list[ExportRow]` per `PLAN §5`.

Files: `services/kiwi_client.py`, `tests/test_kiwi_client.py` (FakeExec).
Non-goals: no sync, no UI, no caching to disk.
Verification: tests with a fake exec produce rows in execution-id order, strip
HTML, tolerate a missing reference image, and surface a per-row warning instead
of raising.

## T5 ✔ Streamlit app shell + Staging UI

Goal: sidebar login, export/download, upload, `st.data_editor` diff table,
flag + orphan display, evidence reassignment, `st.dialog` side-by-side preview.

Files: `app.py`.
Non-goals: no sync button wiring yet; no upload write to Kiwi (asserted).
Verification: manual walk-through with a real run; AC1.x, AC2.x, AC4.x pass;
`ruff check .` clean.

## T6 ✔ Batch sync

Goal: approve → sync per `PLAN §7`, per-row report, attachment fallback.

Files: `services/kiwi_client.py`, `app.py`, `tests/test_kiwi_client.py`.
Non-goals: no retries/rollback, no duplicate detection, no scheduling.
Verification: fake-exec tests for order, fallback, continue-on-error,
nothing-to-sync, and the `[Client Validator]` prefix. Verified live on run 4:
3 rows synced (PASSED/FAILED/BLOCKED, each with a comment, 2 with an evidence
image); a follow-up RPC check showed the new statuses, `tested_by`, and the
attachments in Kiwi.

## T7 ✔ Docker packaging

Goal: `Dockerfile` + `compose.yaml` per `PLAN §8`.

Files: `Dockerfile`, `compose.yaml`.
Non-goals: no reverse proxy, no TLS, no Compose overrides for prod secrets.
Verification: `docker compose up --build` reaches healthy; `docker compose run
--rm app pytest` and `ruff check .` pass; the image carries `app.py`, `services/`
and `tests/` (tests must run in-container) but no docs or sample data.

## T8 ☐ Hardening and handover

Goal: close gaps found in real use, refresh `docs/SPEC.md`/`PLAN.md`, fill the
skills with verified payloads, write a short operator README section in
`AGENTS.md` if the commands changed.

Done from the first real-Excel review:

- ✅ One row per step, reshaped to the client's own manual (`LS Manual`): Manual
  ID / Group / Test / Source / Goal / Step / Who / Username /
  Do this / Expected result / Reference screenshot / Result / What happened /
  Your screenshot. Navy header on row 4 under a banner; yellow client columns;
  alternate tests filled grey on C:M.
- ✅ BDD cases (`Goal:` / `Who:` / `Group:` + Given/When/Then bullets) become one
  row per Gherkin line, so the current Kiwi scripts export in the same shape.
- ✅ `**`/italics/backticks/heading markers stripped; escaped HTML unescaped
  before tag stripping; `<img>` shown as `[screenshot: <file>]`.
- ✅ Every case image on a `References` sheet, JPEG, 400 px wide; column M is an
  internal hyperlink to the block. Whole run (127 images) = 5.7 MB.
- ✅ Tall images capped at 520 px so they never overflow the 409 pt row.
- ✅ Result dropdown per step (Pass/Fail/Blocked/Not applicable) with colour
  formatting; the case verdict is the worst step result at import time.
- ✅ Status prompt on N, validation per block; run statuses refreshed after sync.

Still open:

- ☐ Open one generated workbook in the company Excel: no repair prompt, dropdown
  arrow on N, M link jumps to the gallery, screenshots fully visible, and rows
  auto-fit (we no longer set data-row heights).
- ☐ Decide whether `evidence > 5 MB` blocks the row or skips the image.
- ☐ Cosmetic: empty Status renders as `None` in the staging editor.
- ☐ Application/LOA no., Defect ID, Tested by, Date tested (present in the
  client's manual) are deliberately absent — we cannot sync them back.

Verification: full `pytest`, `ruff`, one end-to-end run export → client edit →
staging → sync → spot-check in Kiwi; no secrets or client data in `git log -p`.
