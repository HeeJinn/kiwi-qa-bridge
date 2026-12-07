from scripts.probe_kiwi import (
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
