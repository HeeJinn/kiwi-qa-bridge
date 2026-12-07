---
name: kiwi-tcms-rpc
description: The company Kiwi TCMS RPC contract (version, auth, verified method signatures, reference-image storage, attachment fallback). Load whenever writing or changing services/kiwi_client.py, scripts/probe_kiwi.py, or anything that calls tcms-api.
---

# Kiwi TCMS RPC contract

Two layers of truth:

1. **Upstream** (verified below from Kiwi TCMS docs, not from our server).
2. **Company server** (must be filled in by `scripts/probe_kiwi.py`; every
   `<probe>` placeholder is unknown, not permission to guess).

Update this file from the probe report before writing sync code. Never paste
real hostnames, IPs, usernames, attachment URLs, or test data in here.

## Authentication

```python
from tcms_api import TCMS
exec = TCMS(url, username, password).exec
```

- One `TCMS` object per Streamlit session, stored in `st.session_state["tcms"]`.
- No env file, no hardcoded credentials, no `~/.tcms.conf`.
- Every call is made as the logged-in QA user, so Kiwi audit trails are correct.
- Timeouts: confirm the client supports a timeout argument on our version;
  otherwise set `socket.setdefaulttimeout()` per session. `<probe: timeout>`

## Verified RPC surface (upstream docs)

| Method | Signature | Since | Permission |
|---|---|---|---|
| `TestExecution.update` | `(execution_id, values: dict)` | — | `testruns.change_testexecution` |
| `TestExecution.add_comment` | `(execution_id, comment)` | — | `django_comments.add_comment` |
| `TestExecution.add_attachment` | `(execution_id, filename, b64content)` | 15.3 | `attachments.add_attachment` |
| `TestExecution.list_attachments` | `(execution_id)` | 15.3 (kickoff said 16.1 — probe confirms) | `attachments.view_attachment` |
| `TestCase.list_attachments` | `(case_id)` | — | `attachments.view_attachment` |
| `TestCase.add_attachment` | `(case_id, filename, b64content)` | old | `attachments.add_attachment` |

Facts that matter:

- `TestExecution.update(exec_id, {"status": status_id})` overwrites `tested_by`
  with the session user and `build` with the run's build when a status is given.
  That is desired: the QA user approved the result.
- `add_comment` returns the created comment; the author is the session user.
  Prefix every synced comment with `[Client Validator] ` so the origin is
  auditable. Kiwi URLs in comments are rendered as Markdown — never paste
  client text as a filename or URL.
- `add_attachment` content is **base64 of raw bytes**, not a data URL.
- `TestCase.list_attachments` returns dicts shaped like
  `{pk, url, owner_pk, owner_username, date}`. There is no content in the RPC
  response: **downloads are HTTP GETs**, so the client needs `requests`.

## Company server facts (filled by probe)

| Fact | Value |
|---|---|
| Kiwi TCMS version | `<probe>` |
| `TestExecution.add_attachment` available | `<probe>` |
| Attachment URL needs login | `<probe>` |
| Reference images stored as | attachments / Markdown `<img>` / both — `<probe>` |
| Test case steps stored as | `text` (HTML/plain) / structured — `<probe>` |
| Status names present | `<probe>` |
| TestExecution.filter payload | `<probe>` |
| TestExecutionStatus.filter payload | `<probe>` |
| Attachment size limit | `<probe>` |

## Attachment mode decision

```
if TestExecution.add_attachment exists and permission granted:
    mode = "execution"
else:
    mode = "case-fallback"  # TestCase.add_attachment, name Run{run}_Exec{exec}_evidence{n}.{ext}
```

- Detect once per session, after the first upload attempt, and report the mode
  in the sync report (SPEC AC5.4).
- Never silently drop evidence: a failed attachment is a row failure.
- Never attach to a *different* execution or case than the staging row's ids.
- Fallback filenames are generated, never derived from client text.

## Reference image retrieval

1. `TestCase.list_attachments(case_id)`; keep URLs whose path ends in
   `.png/.jpg/.jpeg/.gif/.bmp/.webp/.tif`.
2. GET the URL with an authenticated session; verify bytes with Pillow before
   use. A 403/redirect means the download path is wrong — stop and report, do
   not export a workbook with silently missing references.
3. If U6 shows Markdown-embedded `<img src="...">` instead, download those too.
4. Normalize every image to PNG, longest side ≤ 150 px, before anchoring.

## Anti-patterns (these have bitten before)

- Hardcoding status IDs `1/2/3` — resolve names at runtime.
- Assuming `filter()` takes keyword args instead of a dict payload.
- Saving a workbook loaded with `data_only=True` — it rebuilds values and
  destroys anchors/validations. We never save on import.
- Using `img.ref` bytes from a *loaded* workbook; use `img._data()` and sniff the
  format with Pillow.
- Reading `anchor._from` as 1-based — openpyxl anchors are 0-based.

## Probe report format

`references/rpc_payloads.md` holds: version line, one sanitized request/response
shape per method actually called, and the answers above. Sanitize by replacing
hosts with `<host>`, ids with `<id>`, and truncating base64 to its length.
