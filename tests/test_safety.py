from pathlib import Path

from acceptance_invoice_form.safety import scan_repository, scan_text_content


def test_scan_text_content_flags_keyword_and_phone():
    findings = scan_text_content("学校 18620377775", ["学校"])
    assert "text keyword '学校'" in findings
    assert "phone regex" in findings


def test_scan_repository_skips_workspace(tmp_path: Path):
    (tmp_path / "workspace").mkdir()
    (tmp_path / "workspace" / "private.txt").write_text("\u54c8\u5c14\u6ee8\u5de5\u4e1a\u5927\u5b66", encoding="utf-8")
    findings = scan_repository(tmp_path)
    assert findings == []
