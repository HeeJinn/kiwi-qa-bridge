"""Kiwi TCMS access: export data, reference images, batch sync. No streamlit."""

from __future__ import annotations

import base64
import re
import socket
from dataclasses import dataclass
from urllib.parse import urlsplit, urlunsplit

import requests
from tcms_api import TCMS

from services import schema
from services.excel_engine import EvidenceImage, ExportRow, strip_html


class KiwiError(Exception):
    """A failure that is safe to show in the UI."""


@dataclass
class SyncResult:
    execution_id: int
    status_written: bool = False
    comment_written: bool = False
    attachments_written: int = 0
    attachment_mode: str = "none"
    error: str | None = None


def normalize_url(raw: str) -> tuple[str, str]:
    value = (raw or "").strip()
    if "://" not in value:
        value = "http://" + value
    parts = urlsplit(value)
    path = parts.path.rstrip("/")
    for suffix in ("/xml-rpc", "/json-rpc"):
        path = path.removesuffix(suffix)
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


def public_media_url(url: str, root: str) -> str:
    base, parts = urlsplit(root), urlsplit(url)
    return urlunsplit((base.scheme, base.netloc, parts.path, parts.query, ""))


class KiwiSession:
    def __init__(self, url: str, username: str, password: str, *, rpc=None, http=None):
        if rpc is None:
            self.root, xmlrpc_url = normalize_url(url)
            socket.setdefaulttimeout(30)
            self.rpc = TCMS(xmlrpc_url, username, password).exec
        else:
            self.root, self.rpc = (url or "").rstrip("/"), rpc
        self._username = username
        self._password = password
        self._http = http or requests.Session()
        self._logged_in = False
        self._methods: set[str] | None = None
        self.attachment_mode = "execution"

    # -- session ---------------------------------------------------------

    def version(self) -> str:
        try:
            return str(self.rpc.KiwiTCMS.version())
        except Exception as exc:
            raise KiwiError(f"Could not connect to Kiwi TCMS: {exc}") from exc

    def capabilities(self) -> set[str]:
        if self._methods is None:
            try:
                self._methods = set(self.rpc.system.listMethods())
            except Exception:
                self._methods = set()
        return self._methods

    def pick_attachment_mode(self) -> str:
        self.attachment_mode = (
            "execution"
            if "TestExecution.add_attachment" in self.capabilities()
            else "case-fallback"
        )
        return self.attachment_mode

    # -- reads -----------------------------------------------------------

    def status_ids(self) -> dict[str, int]:
        try:
            rows = self.rpc.TestExecutionStatus.filter({})
        except Exception as exc:
            raise KiwiError(f"Could not read Kiwi statuses: {exc}") from exc
        return {str(row["name"]).upper(): row["id"] for row in rows}

    def run_info(self, run_id: int) -> dict:
        try:
            rows = self.rpc.TestRun.filter({"pk": run_id})
        except Exception as exc:
            raise KiwiError(f"Could not read test run {run_id}: {exc}") from exc
        if not rows:
            raise KiwiError(f"Test run {run_id} does not exist.")
        return rows[0]

    def executions(self, run_id: int) -> list[dict]:
        try:
            rows = self.rpc.TestExecution.filter({"run": run_id})
        except Exception as exc:
            raise KiwiError(f"Could not read executions of run {run_id}: {exc}") from exc
        return sorted(rows, key=lambda row: row["id"])

    def case(self, case_id: int) -> dict:
        try:
            rows = self.rpc.TestCase.filter({"pk": case_id})
        except Exception as exc:
            raise KiwiError(f"Could not read test case {case_id}: {exc}") from exc
        return rows[0] if rows else {}

    def reference_png(self, case_id: int) -> bytes | None:
        images = self.reference_images(case_id)
        return images[0][1] if images else None

    def reference_images(self, case_id: int) -> list[tuple[str, bytes]]:
        """Every image attached to the case, as (filename, bytes). Raises on a bad download."""
        try:
            attachments = self.rpc.TestCase.list_attachments(case_id)
        except Exception:  # no images is a valid state
            return []
        images: list[tuple[str, bytes]] = []
        for attachment in attachments or []:
            url = str(attachment.get("url", ""))
            if not url.lower().endswith(schema.IMAGE_EXTS):
                continue
            filename = url.rsplit("/", 1)[-1] or "reference.png"
            images.append((filename, self.download(url)))
        return images

    def download(self, url: str) -> bytes:
        self._login()
        try:
            response = self._http.get(public_media_url(url, self.root), timeout=30)
        except requests.RequestException as exc:
            raise KiwiError(f"Reference image download failed: {exc}") from exc
        if response.status_code != 200:
            raise KiwiError(f"Reference image download failed (HTTP {response.status_code}).")
        return response.content

    def _login(self) -> None:
        if self._logged_in:
            return
        login_path = "/accounts/login/"
        try:
            page = self._http.get(self.root + login_path, timeout=30)
            token = re.search(
                r'name="csrfmiddlewaretoken"\s+value="([^"]+)"', page.text
            )
            data = {"username": self._username, "password": self._password, "next": "/"}
            if token:
                data["csrfmiddlewaretoken"] = token.group(1)
            self._http.post(
                self.root + login_path,
                data=data,
                headers={"Referer": self.root + login_path},
                timeout=30,
            )
        except requests.RequestException as exc:
            raise KiwiError("Reference images need a Kiwi web login, which failed.") from exc
        if "sessionid" not in self._http.cookies:
            raise KiwiError("Reference images need a Kiwi web login, which failed.")
        self._logged_in = True

    def export_rows(self, run_id: int) -> tuple[list[ExportRow], list[str]]:
        rows: list[ExportRow] = []
        warnings: list[str] = []
        cases: dict[int, dict] = {}
        for execution in self.executions(run_id):
            case_id = int(execution["case"])
            if case_id not in cases:
                cases[case_id] = self.case(case_id)
            case_row = cases[case_id]
            references: list[tuple[str, bytes]] = []
            try:
                references = self.reference_images(case_id)
            except KiwiError as exc:
                warnings.append(f"Execution {execution['id']}: {exc}")
            rows.append(
                ExportRow(
                    execution_id=execution["id"],
                    case_id=case_id,
                    summary=str(case_row.get("summary") or execution.get("case__summary") or ""),
                    steps_text=strip_html(str(case_row.get("text") or "")),
                    current_status=str(execution.get("status__name") or ""),
                    references=references,
                )
            )
        return rows, warnings

    # -- writes ----------------------------------------------------------

    def sync_row(
        self,
        run_id: int,
        execution_id: int,
        case_id: int | None,
        status: str | None,
        notes: str,
        evidence: list[EvidenceImage],
    ) -> SyncResult:
        result = SyncResult(execution_id=execution_id)
        errors: list[str] = []

        if status:
            try:
                status_id = self.status_ids().get(status.upper())
                if status_id is None:
                    raise KiwiError(f"Kiwi has no status named {status}.")
                self.rpc.TestExecution.update(execution_id, {"status": status_id})
                result.status_written = True
            except Exception as exc:
                errors.append(f"status: {exc}")

        if notes:
            try:
                self.rpc.TestExecution.add_comment(
                    execution_id, f"[Client Validator] {notes}"
                )
                result.comment_written = True
            except Exception as exc:
                errors.append(f"comment: {exc}")

        for index, image in enumerate(evidence, start=1):
            filename = f"Run{run_id}_Exec{execution_id}_evidence{index}.{image.ext}"
            payload = base64.b64encode(image.data).decode()
            try:
                self._attach(execution_id, case_id, filename, payload)
                result.attachments_written += 1
            except Exception as exc:
                errors.append(f"attachment {index}: {exc}")

        result.attachment_mode = self.attachment_mode if evidence else "none"
        result.error = "; ".join(errors) or None
        return result

    def _attach(self, execution_id: int, case_id: int | None, filename: str, payload: str):
        if self.attachment_mode == "execution":
            try:
                self.rpc.TestExecution.add_attachment(execution_id, filename, payload)
                return
            except Exception as exc:
                if "Method not found" not in str(exc):
                    raise
                self.attachment_mode = "case-fallback"
        if case_id is None:
            raise KiwiError("no parent case for attachment fallback")
        self.rpc.TestCase.add_attachment(case_id, filename, payload)
