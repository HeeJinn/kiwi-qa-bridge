from types import SimpleNamespace

from services.excel_engine import EvidenceImage
from services.kiwi_client import KiwiSession, public_media_url


class FakeRpc:
    def __init__(self, *, fail_update=False, missing_exec_attachment=False):
        self.calls = []
        self.fail_update = fail_update
        self.missing_exec_attachment = missing_exec_attachment

        self.TestExecutionStatus = SimpleNamespace(filter=self._statuses)
        self.system = SimpleNamespace(listMethods=self._methods)
        self.TestExecution = SimpleNamespace(
            update=self._update,
            add_comment=self._comment,
            add_attachment=self._exec_attachment,
        )
        self.TestCase = SimpleNamespace(add_attachment=self._case_attachment)

    def _statuses(self, query):
        return [
            {"id": 1, "name": "PASSED"},
            {"id": 2, "name": "FAILED"},
            {"id": 3, "name": "BLOCKED"},
        ]

    def _methods(self):
        methods = ["TestExecution.add_comment", "TestExecution.update"]
        if not self.missing_exec_attachment:
            methods.append("TestExecution.add_attachment")
        return methods

    def _update(self, execution_id, values):
        if self.fail_update:
            raise RuntimeError("permission denied")
        self.calls.append(("update", execution_id, values))

    def _comment(self, execution_id, text):
        self.calls.append(("comment", execution_id, text))

    def _exec_attachment(self, execution_id, filename, payload):
        if self.missing_exec_attachment:
            raise RuntimeError('Method not found: "TestExecution.add_attachment"')
        self.calls.append(("exec_attachment", execution_id, filename))

    def _case_attachment(self, case_id, filename, payload):
        self.calls.append(("case_attachment", case_id, filename))


def make_session(rpc: FakeRpc) -> KiwiSession:
    return KiwiSession("https://kiwi.test", "u", "p", rpc=rpc, http=SimpleNamespace())


def evidence() -> list[EvidenceImage]:
    return [EvidenceImage(data=b"png", ext="png", source_row=2, source_col=7)]


def test_sync_writes_status_comment_and_attachment_in_order():
    rpc = FakeRpc()
    session = make_session(rpc)
    session.pick_attachment_mode()

    result = session.sync_row(9, 55, 56, "FAILED", "button broken", evidence())

    assert [call[0] for call in rpc.calls] == ["update", "comment", "exec_attachment"]
    assert rpc.calls[0][2] == {"status": 2}
    assert rpc.calls[1][2].startswith("[Client Validator] ")
    assert result.status_written and result.comment_written
    assert result.attachments_written == 1
    assert result.attachment_mode == "execution"
    assert result.error is None


def test_failed_status_does_not_block_comment_or_attachment():
    rpc = FakeRpc(fail_update=True)
    session = make_session(rpc)
    session.pick_attachment_mode()

    result = session.sync_row(9, 55, 56, "FAILED", "notes", evidence())

    assert result.status_written is False
    assert result.comment_written is True
    assert result.attachments_written == 1
    assert "status" in result.error


def test_missing_execution_attachment_falls_back_to_case():
    rpc = FakeRpc(missing_exec_attachment=True)
    session = make_session(rpc)
    session.pick_attachment_mode()

    result = session.sync_row(9, 55, 56, None, "", evidence())

    assert [call[0] for call in rpc.calls] == ["case_attachment"]
    assert rpc.calls[0][1] == 56
    assert rpc.calls[0][2] == "Run9_Exec55_evidence1.png"
    assert result.attachments_written == 1
    assert result.attachment_mode == "case-fallback"
    assert result.error is None


def test_no_evidence_reports_none_mode():
    rpc = FakeRpc()
    session = make_session(rpc)
    result = session.sync_row(9, 55, 56, None, "only a note", [])
    assert result.attachment_mode == "none"
    assert result.attachments_written == 0


def test_public_media_url_rewrites_internal_host():
    rewritten = public_media_url(
        "https://web:8443/uploads/attachments/cases/56/a.png",
        "https://kiwi.example.com",
    )
    assert rewritten == "https://kiwi.example.com/uploads/attachments/cases/56/a.png"
