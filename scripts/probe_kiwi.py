"""One-off probe of the company Kiwi TCMS server.

Answers the unknowns in docs/PLAN.md §10 and writes a sanitized report to
.opencode/skills/kiwi-tcms-rpc/references/rpc_payloads.md.

    docker compose run --rm app python scripts/probe_kiwi.py
    docker compose run --rm app python scripts/probe_kiwi.py --run-id 42 --write-test

Read-only by default. --write-test adds one throwaway comment and one 1x1 PNG
attachment to the first execution of the chosen run; it never changes a status.
Nothing secret is printed or written: hosts, ids, URLs, usernames and test
content are redacted before they reach the report.
"""

from __future__ import annotations

import argparse
import base64
import getpass
import re
import socket
import sys
from datetime import UTC, datetime
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import requests
from tcms_api import TCMS

REQUIRED_STATUSES = ("PASSED", "FAILED", "BLOCKED")
REPORT_PATH = (
    Path(__file__).resolve().parents[1]
    / ".opencode"
    / "skills"
    / "kiwi-tcms-rpc"
    / "references"
    / "rpc_payloads.md"
)
ONE_PX_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff")


# --- sanitizers (unit-tested, keep them pure) ---------------------------------


def sanitize_url(url: str) -> str:
    """Drop the host and replace ids/filenames so a URL can be reported."""
    parts = urlsplit(url)
    cleaned = []
    for segment in parts.path.split("/"):
        if not segment:
            continue
        if segment.isdigit():
            cleaned.append("<id>")
        elif "." in segment:
            cleaned.append("<file>")
        else:
            cleaned.append(segment)
    return "<host>/" + "/".join(cleaned)


def sanitize_text(text: object) -> str:
    """Remove URLs, long tokens and anything that looks like a secret."""
    value = str(text)
    value = re.sub(r"https?://\S+", "<url>", value)
    value = re.sub(r"\b[0-9a-f]{16,}\b", "<hex>", value)
    value = re.sub(r"\b[\w.+-]+@[\w.-]+\.\w+\b", "<email>", value)
    return value[:300]


def truncate_b64(content: bytes) -> str:
    return f"<base64: {len(content)} bytes>"


def normalize_url(raw: str) -> tuple[str, str]:
    """Return (root, xmlrpc) from a base, xml-rpc, or pasted Kiwi page URL."""
    value = raw.strip()
    if "://" not in value:
        value = "http://" + value
    parts = urlsplit(value)
    path = parts.path.rstrip("/")
    for suffix in ("/xml-rpc", "/json-rpc"):
        path = path.removesuffix(suffix)
    # Pasted UI links look like /runs/4/, /case/12/ or /plan/3/; keep any install prefix.
    for marker in (
        "/runs/",
        "/run/",
        "/cases/",
        "/case/",
        "/plans/",
        "/plan/",
        "/testcases/",
        "/accounts/",  # people paste the login page URL
        "/admin/",
        "/x/",
    ):
        path = path.split(marker)[0]
    root = f"{parts.scheme}://{parts.netloc}{path}".rstrip("/")
    return root, root + "/xml-rpc/"


# --- probing helpers ----------------------------------------------------------


def attempt(errors: list[str], label: str, fn):
    try:
        return fn()
    except Exception as exc:  # every RPC failure is reportable
        errors.append(f"{label}: {type(exc).__name__}: {sanitize_text(exc)}")
        return None


def fetch_version(rpc, errors: list[str]) -> str | None:
    return attempt(errors, "KiwiTCMS.version", lambda: rpc.KiwiTCMS.version())


def version_at_least(version: str | None, minimum: tuple[int, int]) -> bool | None:
    if not version:
        return None
    match = re.match(r"(\d+)\.(\d+)", version)
    if not match:
        return None
    return (int(match.group(1)), int(match.group(2))) >= minimum


def fetch_statuses(rpc, errors: list[str]) -> tuple[list[dict], str]:
    for namespace in ("TestExecutionStatus", "TestCaseRunStatus"):
        try:
            rows = getattr(rpc, namespace).filter({})
        except Exception:  # noqa: S112 - try the legacy namespace next
            continue
        if rows:
            return rows, namespace
    errors.append("statuses: neither TestExecutionStatus nor TestCaseRunStatus answered filter({})")
    return [], "unknown"


def fetch_executions(rpc, run_id: int) -> tuple[dict | None, list[dict], list[str]]:
    """Return the working filter payload, the rows, and sanitized error notes."""
    failures: list[str] = []
    for payload in ({"run": run_id}, {"run__pk": run_id}):
        try:
            rows = rpc.TestExecution.filter(payload)
        except Exception as exc:
            failures.append(f"{payload}: {sanitize_text(exc)}")
            continue
        if rows:
            return payload, rows, failures
        failures.append(f"{payload}: 0 rows")
    return None, [], failures


def fetch_by_pk(rpc, namespace: str, pk: int):
    """Kiwi 17 removed `<Namespace>.get`; `filter` works on every supported version."""
    rows = getattr(rpc, namespace).filter({"pk": pk})
    return rows[0] if rows else None


def case_id_of(row: dict) -> int | None:
    value = row.get("case") or row.get("case_id")
    if isinstance(value, dict):
        value = value.get("id")
    if isinstance(value, str) and value.isdigit():
        value = int(value)
    return value if isinstance(value, int) else None


def attachment_urls(attachments: list[dict]) -> list[str]:
    return [a["url"] for a in attachments if str(a.get("url", "")).lower().endswith(IMAGE_EXTS)]


def public_url(url: str, root: str) -> str:
    """Attachments come back with the server's internal host (e.g. web:8443)."""
    base, parts = urlsplit(root), urlsplit(url)
    return urlunsplit((base.scheme, base.netloc, parts.path, parts.query, ""))


def download_probe(url: str, root: str, username: str, password: str) -> dict:
    """Attachment access on this server: nginx 403 unless a Django session is sent."""
    target = public_url(url, root)
    result = {
        "host_rewritten": urlsplit(url).netloc != urlsplit(root).netloc,
        "unauth": None,
        "auth": None,
        "login_endpoint": None,
    }

    def describe(resp: requests.Response) -> str:
        ctype = resp.headers.get("content-type", "?")
        kind = "image" if ctype.startswith("image/") else "not an image"
        return f"HTTP {resp.status_code}, {ctype} ({kind})"

    try:
        resp = requests.get(target, timeout=20, stream=True)
        resp.close()
        result["unauth"] = describe(resp)
        if resp.status_code == 200 and resp.headers.get("content-type", "").startswith("image/"):
            return result
    except Exception as exc:
        result["unauth"] = f"error: {sanitize_text(exc)}"

    for login_path in ("/accounts/login/", "/login/"):
        try:
            session = requests.Session()
            login_page = session.get(root + login_path, timeout=20)
            if login_page.status_code != 200:
                continue
            token = re.search(
                r'name="csrfmiddlewaretoken"\s+value="([^"]+)"', login_page.text
            )
            data = {"username": username, "password": password, "next": "/"}
            if token:
                data["csrfmiddlewaretoken"] = token.group(1)
            session.post(
                root + login_path,
                data=data,
                headers={"Referer": root + login_path},
                timeout=20,
            )
            resp = session.get(target, timeout=20, stream=True)
            resp.close()
            result["auth"] = describe(resp)
            result["login_endpoint"] = login_path
            if resp.status_code == 200:
                break
        except Exception as exc:
            result["auth"] = f"error: {sanitize_text(exc)}"
    return result


def attempt_ok(errors: list[str], label: str, fn) -> bool:
    """Some Kiwi write methods return None on success, so success = no exception."""
    try:
        fn()
        return True
    except Exception as exc:
        errors.append(f"{label}: {type(exc).__name__}: {sanitize_text(exc)}")
        return False


def add_and_count(
    rpc, errors: list[str], namespace: str, target_id: int, filename: str, payload: str
) -> bool:
    """`add_attachment` returns None even when it works, so prove it by listing."""
    api = getattr(rpc, namespace)
    try:
        before = len(api.list_attachments(target_id) or [])
        api.add_attachment(target_id, filename, payload)
        return len(api.list_attachments(target_id) or []) > before
    except Exception as exc:
        errors.append(
            f"{namespace}.add_attachment: {type(exc).__name__}: {sanitize_text(exc)}"
        )
        return False


def write_test(rpc, exec_id: int, case_id: int | None, errors: list[str]) -> dict:
    payload = base64.b64encode(ONE_PX_PNG).decode()
    out: dict = {
        "comment_ok": attempt_ok(
            errors,
            "TestExecution.add_comment",
            lambda: rpc.TestExecution.add_comment(exec_id, "[probe] connectivity check"),
        )
    }
    out["execution_attachment_ok"] = add_and_count(
        rpc, errors, "TestExecution", exec_id, "probe_1x1.png", payload
    )
    if not out["execution_attachment_ok"] and case_id is not None:
        out["case_fallback_ok"] = add_and_count(
            rpc, errors, "TestCase", case_id, f"Run_probe_Exec{exec_id}_evidence1.png", payload
        )
    out["update_skipped"] = "TestExecution.update not called: it rewrites tested_by"
    return out


# --- report -------------------------------------------------------------------


def render_report(facts: dict) -> str:
    def yn(value: object) -> str:
        return "unknown" if value is None else ("yes" if value else "no")

    lines = [
        "# RPC payloads — probe results",
        "",
        "Generated by `scripts/probe_kiwi.py`. Sanitized: no hosts, ids, usernames,",
        "URLs, filenames or test content. Regenerate after any server upgrade.",
        "",
        f"Probe time (UTC): {facts['timestamp']}",
        "",
        "## Environment",
        "",
        "| Fact | Value |",
        "|---|---|",
        f"| Kiwi TCMS version | {facts['version'] or 'unknown'} |",
        f"| Version >= 15.3 | {yn(facts['version_ok_15_3'])} |",
        f"| `TestExecution.add_attachment` present | {yn(facts['add_attachment_ok'])} |",
        f"| `TestExecution.list_attachments` present | {yn(facts['exec_list_attachments_ok'])} |",
        f"| `TestCase.list_attachments` present | {yn(facts['case_list_attachments_ok'])} |",
        f"| Attachment URL host differs from server host | {yn(facts['download'].get('host_rewritten'))} |",
        f"| Attachment readable without login | {facts['download'].get('unauth') or 'not tested'} |",
        f"| Attachment readable with Django session | {facts['download'].get('auth') or 'not tested'} |",
        f"| Login endpoint | {facts['download'].get('login_endpoint') or 'not found'} |",
        "",
        "## Statuses",
        "",
        f"Namespace used: `{facts['status_namespace']}`",
        "",
        "| Name | Present |",
        "|---|---|",
    ]
    names = {str(s.get("name", "")).upper() for s in facts["statuses"]}
    for required in REQUIRED_STATUSES:
        lines.append(f"| {required} | {yn(required in names)} |")
    if facts["missing_statuses"]:
        lines += ["", f"Missing required names: {', '.join(facts['missing_statuses'])}"]

    lines += [
        "",
        "## Run and executions",
        "",
        "| Fact | Value |",
        "|---|---|",
        f"| Execution rows returned | {facts['execution_count']} |",
        f"| Working filter payload | {facts['execution_filter'] or 'unknown'} |",
        f"| Execution fields | {', '.join(facts['execution_fields']) or 'unknown'} |",
        f"| Run fields | {', '.join(facts['run_fields']) or 'unknown'} |",
        "",
        "## Test case",
        "",
        "| Fact | Value |",
        "|---|---|",
        f"| Case fields | {', '.join(facts['case_fields']) or 'unknown'} |",
        f"| Steps field | `{facts['steps_field']}` |",
        f"| Steps length | {facts['steps_length']} |",
        f"| Steps contain HTML `<img>` | {yn(facts['text_has_img'])} |",
        f"| Steps contain Markdown image | {yn(facts['text_has_md_img'])} |",
        "",
        "## Attachments",
        "",
        "| Fact | Value |",
        "|---|---|",
        f"| Case attachment count | {facts['attachment_count']} |",
        f"| Attachment keys | {', '.join(facts['attachment_fields']) or 'unknown'} |",
        f"| Image attachments | {facts['image_attachment_count']} |",
        "",
        "```text",
        f"sample sanitized url: {facts['sample_attachment_url'] or 'none'}",
        "```",
        "",
        "## Write test",
        "",
    ]
    if not facts["write_test"]:
        lines.append("Not run (pass `--write-test` to check comment/attachment writes).")
    else:
        lines += [
            "| Check | Result |",
            "|---|---|",
            f"| add_comment | {yn(facts['write_test'].get('comment_ok'))} |",
            f"| add_attachment (execution) | {yn(facts['write_test'].get('execution_attachment_ok'))} |",
            f"| add_attachment (case fallback) | {yn(facts['write_test'].get('case_fallback_ok'))} |",
            "| update | skipped by design |",
            "",
            "The write test leaves one `[probe] connectivity check` comment and a 1x1 PNG.",
        ]

    if facts["errors"]:
        lines += ["", "## Errors (sanitized)", ""]
        lines += [f"- {error}" for error in facts["errors"]]

    lines += ["", "## Decision", ""]
    if facts["write_test"]:
        if facts["write_test"].get("execution_attachment_ok"):
            lines.append("Mode: `execution` — attach evidence with `TestExecution.add_attachment`.")
        elif facts["write_test"].get("case_fallback_ok"):
            lines.append(
                "Mode: `case-fallback` — attach to the parent TestCase with the naming convention."
            )
        else:
            lines.append("Mode: undecided — neither attachment path worked, see Errors.")
    elif facts["add_attachment_ok"]:
        lines.append(
            "Expected mode: `execution` — method exists; permission is unconfirmed "
            "until `--write-test` runs."
        )
    elif facts["version_ok_15_3"] is False:
        lines.append(
            "Expected mode: `case-fallback` (server < 15.3). Confirm with `--write-test`."
        )
    else:
        lines.append("Mode: undecided — rerun the probe with `--write-test` on the real server.")
    return "\n".join(lines) + "\n"


# --- main ---------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--run-id", type=int, help="test run to inspect")
    parser.add_argument(
        "--write-test",
        action="store_true",
        help="add a throwaway comment and a 1x1 PNG attachment (never changes status)",
    )
    parser.add_argument("--out", type=Path, default=REPORT_PATH, help="report path")
    args = parser.parse_args(argv)

    socket.setdefaulttimeout(30)

    base = input("Kiwi TCMS URL (base URL, e.g. https://kiwi.company.internal): ").strip()
    username = input("Username: ").strip()
    password = getpass.getpass("Password: ")
    run_id = args.run_id or int(input("Test Run ID: ").strip())

    root, xmlrpc_url = normalize_url(base)
    print("\nConnecting (host hidden)...")
    rpc = TCMS(xmlrpc_url, username, password).exec

    errors: list[str] = []
    version = fetch_version(rpc, errors)
    if version is None:
        print("Login failed or KiwiTCMS.version unavailable. Aborting.")
        for error in errors:
            print(" ", error)
        return 2
    print(f"Server version: {version}")

    statuses, status_namespace = fetch_statuses(rpc, errors)
    names = {str(s.get("name", "")).upper() for s in statuses}
    missing = [name for name in REQUIRED_STATUSES if name not in names]
    print(f"Statuses: {', '.join(sorted(names)) or 'none'} (missing: {missing or 'none'})")

    methods = set(
        attempt(errors, "system.listMethods", lambda: rpc.system.listMethods()) or []
    )
    capabilities = {
        "add_attachment": "TestExecution.add_attachment" in methods,
        "exec_list_attachments": "TestExecution.list_attachments" in methods,
        "case_list_attachments": "TestCase.list_attachments" in methods,
    }
    print(
        "Capabilities: "
        + ", ".join(f"{name}={ok}" for name, ok in capabilities.items())
    )

    execution_filter, executions, filter_failures = fetch_executions(rpc, run_id)
    errors += [f"TestExecution.filter {item}" for item in filter_failures]
    print(f"Execution rows for run {run_id}: {len(executions)}")

    run_row = attempt(errors, "TestRun.filter", lambda: fetch_by_pk(rpc, "TestRun", run_id))
    run_fields = sorted(run_row) if isinstance(run_row, dict) else []

    case_row, case_id, steps_field = {}, None, "unknown"
    urls: list[str] = []
    case_list_ok: bool | None = None
    attachment_count, image_count, attachment_fields, sample_url = 0, 0, [], None
    text_has_img = text_has_md_img = False
    steps_length = 0

    if executions:
        case_id = case_id_of(executions[0])
    if case_id is not None:
        case_row = attempt(
            errors, "TestCase.filter", lambda: fetch_by_pk(rpc, "TestCase", case_id)
        ) or {}
        for field in ("text", "notes"):
            if field in case_row:
                steps_field = field
                break
        raw_text = str(case_row.get(steps_field) or "")
        steps_length = len(raw_text)
        lowered = raw_text.lower()
        text_has_img = "<img" in lowered
        text_has_md_img = bool(re.search(r"!\[[^\]]*\]\(", raw_text))
        print(f"Case {case_id}: {steps_length} chars in `{steps_field}` (img={text_has_img})")

        attachments = attempt(
            errors, "TestCase.list_attachments", lambda: rpc.TestCase.list_attachments(case_id)
        )
        case_list_ok = attachments is not None
        attachments = attachments or []
        attachment_count = len(attachments)
        attachment_fields = sorted(attachments[0]) if attachments else []
        urls = attachment_urls(attachments)
        image_count = len(urls)
        sample_url = sanitize_url(urls[0]) if urls else None

    download = {}
    if urls:
        print("Testing attachment download (URL hidden)...")
        download = download_probe(urls[0], root, username, password)
        print(f"  no login: {download.get('unauth')} | cookie login: {download.get('auth')}")
    else:
        print("No image attachments to download-test.")

    exec_list_ok = attempt(
        errors,
        "TestExecution.list_attachments",
        lambda: rpc.TestExecution.list_attachments(executions[0]["id"]),
    ) is not None if executions else None

    write_result = None
    add_attachment_ok: bool | None = capabilities["add_attachment"] or None
    if args.write_test and executions:
        print(
            f"\nAbout to add one comment and one 1x1 PNG to execution {executions[0]['id']}."
        )
        if input("Type 'yes' to continue: ").strip().lower() == "yes":
            write_result = write_test(rpc, executions[0]["id"], case_id, errors)
            add_attachment_ok = bool(write_result.get("execution_attachment_ok"))
            print(f"Write test: {write_result}")

    facts = {
        "timestamp": datetime.now(UTC).strftime("%Y-%m-%d %H:%M UTC"),
        "version": version,
        "version_ok_15_3": version_at_least(version, (15, 3)),
        "add_attachment_ok": add_attachment_ok,
        "exec_list_attachments_ok": capabilities["exec_list_attachments"] or exec_list_ok,
        "case_list_attachments_ok": case_list_ok,
        "download": download,
        "statuses": statuses,
        "status_namespace": status_namespace,
        "missing_statuses": missing,
        "execution_count": len(executions),
        "execution_filter": str({key: "<id>" for key in execution_filter}) if execution_filter else None,
        "execution_fields": sorted(executions[0]) if executions else [],
        "run_fields": run_fields,
        "case_fields": sorted(case_row),
        "steps_field": steps_field,
        "steps_length": steps_length,
        "text_has_img": text_has_img,
        "text_has_md_img": text_has_md_img,
        "attachment_count": attachment_count,
        "attachment_fields": attachment_fields,
        "image_attachment_count": image_count,
        "sample_attachment_url": sample_url,
        "write_test": write_result,
        "errors": errors,
    }

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(render_report(facts), encoding="utf-8", newline="\n")
    print(f"\nSanitized report written to {args.out}")
    if errors:
        print(f"{len(errors)} warning(s); see the Errors section of the report.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
