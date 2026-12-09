# Kiwi TCMS ⇄ Excel QA bridge

Internal QA tool. Kiwi TCMS stays the source of truth; a QA operator exports a
test run to a protected Excel workbook, a non-technical client fills in the
results offline, and QA reviews and syncs the approved rows back.

- Stateless: no database, no files on disk, workbooks live in memory.
- Upload never writes to Kiwi. A sync happens only after QA clicks
  **Sync approved rows**.
- Only screenshots pasted into the evidence column are treated as client
  evidence, and only they are uploaded.

## Run it locally

```sh
docker compose up --build      # http://localhost:8501
docker compose run --rm app pytest
docker compose run --rm app ruff check .
```

## One round

1. Sidebar: Kiwi URL + your own account, **Connect**.
2. **Export**: run id → **Load run** → **Build workbook** → download the `.xlsx`.
3. The client fills **Result**, **What happened** and pastes screenshots into
   **Your screenshot**, one row per step.
4. **QA staging**: upload the returned file, read the flags, fix placements.
5. **Sync**: untick what you do not want written, then **Sync approved rows**.

`AGENTS.md` holds the operational detail; `docs/` holds the spec, plan and task
list.

## Branches and environments

| Branch | Environment | Image tag |
|---|---|---|
| `staging` | staging, port 8502 | `ghcr.io/heejinn/kiwi-qa-bridge:staging` |
| `main` | production, port 8501 | `ghcr.io/heejinn/kiwi-qa-bridge:latest` |

Work lands on `staging` through a pull request, is tried on the staging host, and
only then is promoted to `main` with a second pull request. Every push to either
branch runs lint and tests inside the image that gets published, and only a green
build is pushed to GHCR. A `v*` tag on `main` also publishes `:<version>` and
`:<major>.<minor>` for rollbacks.

On a host, with an `.env` as in `.env.example`:

```sh
docker compose pull && docker compose up -d
```

## License

Internal tool, not published for reuse.
