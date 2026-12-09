# AGENTS.md — Kiwi TCMS ⇄ Excel QA bridge

Internal QA tool. Kiwi TCMS is the source of truth; there is **no database**. A QA
operator exports a Kiwi test run to a protected workbook, a non-technical client
fills in results offline, and QA reviews and batch-syncs them back. Stateless, on
the company VPN, all files handled in memory.

## Commands

| Purpose | Command |
|---|---|
| Run the app | `docker compose up --build` → http://localhost:8501 |
| Tests | `docker compose run --rm app pytest -q` |
| Lint | `docker compose run --rm app ruff check .` |
| Format | `docker compose run --rm app ruff format .` |
| Probe Kiwi (Task 1) | see below |

The probe must mount the references folder, otherwise its report stays inside the
throwaway container:

```powershell
docker compose run --rm -v "${PWD}\.opencode\skills\kiwi-tcms-rpc\references:/report" `
  app python scripts/probe_kiwi.py --out /report/rpc_payloads.md
```

Add `--write-test` to prove comment/attachment permissions (it adds one
throwaway comment and a 1x1 PNG). It prompts for URL/username/password; never
pass secrets on the command line.

Everything runs in the `python:3.12-slim` image so local Python versions don't
matter. No Kiwi credentials are baked into the image.

## One client round

1. Sidebar: Kiwi URL + your own account; **Connect** shows the server version.
2. **Export** tab: run id → **Load run** → **Build workbook** → **Download workbook**.
3. Send the `.xlsx` to the client. One row per step, shaped like their own manual:
   they fill **N** (Result dropdown: Pass/Fail/Blocked/Not applicable), **O** (What
   happened) and paste screenshots into **P** (Your screenshot) on the row the
   screenshot belongs to. Column **M** links to that case's block on the
   `References` sheet, where every reference screenshot is shown full size.
4. **QA staging** tab: upload the returned file, read the flags, open the
   reference-vs-evidence dialog, and move any image the parser could not place
   next to a row.
5. Untick **Include** for rows you do not want written, check the **From/To** plan
   on the **Sync** tab, then click **Sync approved rows**. Nothing is written
   before that click.

Re-syncing an already synced row duplicates its comment and attachment; Kiwi
does not let this account delete attachments. Reset a training run by hand in
the web UI if demo data must go.

## Layout

| Path | Contents |
|---|---|
| `app.py` | Streamlit UI only. All `st.*` calls live here. |
| `services/kiwi_client.py` | `tcms-api` wrapper, export fetch, sync operations |
| `services/excel_engine.py` | `openpyxl` + `Pillow` export/import engine |
| `services/schema.py` | Single source of truth for the Excel column contract |
| `scripts/probe_kiwi.py` | One-off environment verification, writes sanitized notes |
| `tests/` | `pytest`; fixtures are generated in memory, never committed |
| `docs/` | SPEC, PLAN, TASKS (index below) |

## Branches and environments

Two long-lived branches, one per environment. Nothing is pushed straight to
`main`.

| Branch | Environment | Image tag |
|---|---|---|
| `staging` | staging host, port 8502 | `ghcr.io/heejinn/kiwi-qa-bridge:staging` |
| `main` | production host, port 8501 | `ghcr.io/heejinn/kiwi-qa-bridge:latest` |

- Feature work: branch off `staging` → pull request → **CI** (`.github/workflows/ci.yml`:
  `docker build`, `ruff`, `pytest` inside the image) → merge.
- `publish.yml` runs the same tests, then pushes the branch tag plus
  `:sha-<7>`; a `v*` tag on `main` also pushes `:<version>` and `:<major>.<minor>`.
- Promote with a pull request `staging` → `main`, only after the staging host has
  run the new image. Production rollback = set `IMAGE` to an older `:sha-…` or
  `:<version>` tag in the host's `.env`, then `docker compose pull && up -d`.
- Each host has an `.env` beside `compose.yaml` (see `.env.example`); the compose
  file is identical for both. No credentials live in Git or in the image.

## Non-negotiable boundaries

1. **Upload never writes to Kiwi.** A sync happens only after QA clicks
   "Sync Approved Rows" on the Staging screen. No exceptions, including
   "convenience" auto-sync flags.
2. **No persistence.** Uploaded/generated workbooks and images stay in
   `io.BytesIO` / `st.session_state`. The only file the app writes is the
   sanitized probe report.
3. **One column contract.** Export and import both read `services/schema.py`.
   Never restate column letters or indices anywhere else.
4. **Status IDs are resolved by name at runtime.** Never hardcode Kiwi PKs.
5. **Only images anchored in column P (`Your screenshot`) are client evidence.**
   Reference screenshots live on the `References` sheet and are never uploaded
   back to Kiwi.
6. **No secrets, client screenshots, internal hostnames/IPs, or real names** in
   Git, docs, or the probe report. Sanitize before writing.
7. **`services/` is UI-free and testable.** No `streamlit` import outside
   `app.py`.

## Docs index

- `docs/SPEC.md` — flows, acceptance criteria, edge cases, non-goals.
- `docs/PLAN.md` — architecture, locked Excel schema, Kiwi integration, Docker.
- `docs/TASKS.md` — ordered task slices with verification steps.
- `.opencode/skills/kiwi-tcms-rpc/SKILL.md` — verified server contract
  (**filled in by the probe**; treat placeholders as unknown, not as facts).
- `.opencode/skills/qa-excel-image-sync/SKILL.md` — workbook rules and image
  anchor mapping.

## Working rules

- Update `docs/PLAN.md` and the `kiwi-tcms-rpc` skill whenever the probe or a
  real run disproves an assumption. Assumptions marked "unknown" are not
  implemented against until confirmed.
- Do not start sync code until `scripts/probe_kiwi.py` has been run against the
  real server and `references/rpc_payloads.md` is populated.
- Commit after each verified task in `docs/TASKS.md`.
