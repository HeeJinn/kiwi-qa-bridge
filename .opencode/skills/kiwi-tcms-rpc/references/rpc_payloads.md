# RPC payloads — probe results

Status: **empty template**. Fill by running
`docker compose run --rm app python scripts/probe_kiwi.py` against the company
Kiwi server, then hand-sanitize. Until then, no code may depend on these shapes.

Sanitization rules: hosts → `<host>`, ids → `<id>`, usernames → `<user>`,
filenames → `<file>`, base64 → `<base64: N bytes>`. No client screenshots, no
internal IPs, no full attachment URLs.

## Environment

| Fact | Value |
|---|---|
| Kiwi TCMS version | `<probe>` |
| Server reachable from container | `<probe>` |
| `TestExecution.add_attachment` present | `<probe>` |
| `TestExecution.list_attachments` present | `<probe>` |
| Attachment download requires login | `<probe>` |
| Attachment size limit | `<probe>` |

## TestExecutionStatus.filter

Request: `<probe>`
Response (sanitized):

```json
[]
```

## TestExecution.filter

Request: `<probe>`
Response fields: `<probe>`

## TestRun.get

Request: `<probe>`
Response fields: `<probe>`

## TestCase.get

| Field | Present | Format |
|---|---|---|
| summary | `<probe>` | |
| text | `<probe>` | HTML / plain / Markdown |
| notes | `<probe>` | |

Contains `<img>` in text: `<probe>`

## TestCase.list_attachments

Response keys: `<probe>`
Reference images stored as: `<probe>`

## TestExecution.update

Request: `TestExecution.update(<id>, {"status": <id>})`
Result: `<probe>`

## TestExecution.add_comment

Request: `TestExecution.add_comment(<id>, "[probe] connectivity check")`
Result: `<probe>`

## TestExecution.add_attachment

Request: `add_attachment(<id>, "<file>", "<base64: N bytes>")`
Result: `<probe>`
Fallback in use: `<probe>`

## TestCase.add_attachment (fallback)

Request: `add_attachment(<case id>, "Run<id>_Exec<id>_evidence1.png", "<base64: N bytes>")`
Result: `<probe>`
