from scripts.probe_kiwi import (
    add_and_count,
    normalize_url,
    public_url,
    sanitize_text,
    sanitize_url,
    truncate_b64,
    version_at_least,
)


def test_normalize_url_accepts_base_and_rpc_forms():
    assert (
        normalize_url("https://kiwi.example.com")[1]
        == "https://kiwi.example.com/xml-rpc/"
    )
    assert (
        normalize_url("https://kiwi.example.com/")[1]
        == "https://kiwi.example.com/xml-rpc/"
    )
    assert normalize_url("https://kiwi.example.com/xml-rpc/")[0] == "https://kiwi.example.com"


def test_normalize_url_drops_dashboard_fragment_and_adds_scheme():
    root, _ = normalize_url("kiwi.example.com:8080/#/run/42")
    assert root == "http://kiwi.example.com:8080"


def test_normalize_url_strips_run_and_case_pages():
    assert normalize_url("https://kiwi.example.com/runs/4/")[0] == "https://kiwi.example.com"
    assert normalize_url("https://host/kiwi/case/12/")[0] == "https://host/kiwi"


def test_normalize_url_strips_the_login_page():
    root, rpc = normalize_url("https://kiwi.example.com/accounts/login/?next=/runs/4/")
    assert root == "https://kiwi.example.com"
    assert rpc == "https://kiwi.example.com/xml-rpc/"
    assert normalize_url("https://host/kiwi/accounts/login/")[0] == "https://host/kiwi"


def test_app_and_probe_normalize_url_agree():
    from services.kiwi_client import normalize_url as app_normalize

    for url in (
        "https://kiwi.example.com",
        "https://kiwi.example.com/xml-rpc/",
        "https://host/kiwi/accounts/login/?next=/runs/4/",
        "https://host/kiwi/case/12/",
        "kiwi.example.com:8080/#/run/42",
    ):
        assert app_normalize(url) == normalize_url(url)


def test_sanitize_url_hides_host_and_ids():
    out = sanitize_url("https://kiwi.internal.example/uploads/attachments/42/evidence.png?x=1")
    assert "kiwi.internal" not in out
    assert "42" not in out
    assert out.startswith("<host>/uploads/attachments/")


def test_sanitize_text_removes_urls_and_emails():
    out = sanitize_text("see http://10.1.2.3/x?y=1 by qa.user@corp.example")
    assert "10.1.2.3" not in out
    assert "qa.user@corp.example" not in out


def test_sanitize_text_truncates():
    assert len(sanitize_text("x" * 1000)) == 300


def test_public_url_rewrites_internal_host_and_keeps_path():
    out = public_url(
        "https://web:8443/uploads/attachments/cases/56/a.jpg", "https://kiwi.example.com"
    )
    assert out == "https://kiwi.example.com/uploads/attachments/cases/56/a.jpg"
    kept = public_url("https://kiwi.example.com/a.png", "https://kiwi.example.com")
    assert kept == "https://kiwi.example.com/a.png"


def test_truncate_b64_reports_length_only():
    assert truncate_b64(b"abc") == "<base64: 3 bytes>"


def test_version_at_least():
    assert version_at_least("15.3", (15, 3)) is True
    assert version_at_least("15.2.1", (15, 3)) is False
    assert version_at_least("16.0", (15, 3)) is True
    assert version_at_least(None, (15, 3)) is None
    assert version_at_least("unknown", (15, 3)) is None


class FakeAttachments:
    """Kiwi's add_attachment returns None on success — the list count is the proof."""

    def __init__(self, fail: bool = False):
        self.rows: list[str] = []
        self.fail = fail

    def list_attachments(self, target_id: int):
        return list(self.rows)

    def add_attachment(self, target_id: int, filename: str, payload: str):
        if self.fail:
            raise RuntimeError("Method not found")
        self.rows.append(filename)
        return None


class FakeExecApi:
    def __init__(self, fail: bool = False):
        self.TestExecution = FakeAttachments(fail)


def test_add_and_count_proves_success_by_listing():
    errors: list[str] = []
    assert add_and_count(FakeExecApi(), errors, "TestExecution", 1, "a.png", "x") is True
    assert errors == []


def test_add_and_count_records_the_failure():
    errors: list[str] = []
    assert add_and_count(FakeExecApi(fail=True), errors, "TestExecution", 1, "a.png", "x") is False
    assert errors[0].startswith("TestExecution.add_attachment:")
