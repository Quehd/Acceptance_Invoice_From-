from __future__ import annotations

import re
from pathlib import Path

TEXT_FILE_SUFFIXES = {
    ".md",
    ".txt",
    ".json",
    ".py",
    ".toml",
    ".gitignore",
    ".yml",
    ".yaml",
}

DEFAULT_KEYWORDS = [
    "\u54c8\u5c14\u6ee8\u5de5\u4e1a\u5927\u5b66",
    "\u6df1\u5733\u6821\u533a",
    "\u673a\u5668\u4eba\u4e0e\u5148\u8fdb\u5236\u9020\u5b66\u9662",
    "\u9ec4\u4f1f\u6ee8",
    "18620377775",
    "CB24405040",
    "12440300MB2C762027",
]

PHONE_REGEX = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")

EXCLUDED_PARTS = {
    ".git",
    "__pycache__",
    ".pytest_cache",
    "tests",
    "workspace",
    "user_uploads",
    "private",
}

EXCLUDED_FILES = {
    "check_publish_safety.py",
    "safety.py",
}


def should_skip(root: Path, path: Path) -> bool:
    rel = path.relative_to(root)
    if any(part in EXCLUDED_PARTS for part in rel.parts):
        return True
    if rel.name in EXCLUDED_FILES:
        return True
    return False


def scan_text_content(text: str, keywords: list[str]) -> list[str]:
    findings: list[str] = []
    for keyword in keywords:
        if keyword and keyword in text:
            findings.append(f"text keyword '{keyword}'")
    if PHONE_REGEX.search(text):
        findings.append("phone regex")
    return findings


def scan_filenames(root: Path, keywords: list[str]) -> list[str]:
    findings: list[str] = []
    for path in root.rglob("*"):
        if should_skip(root, path):
            continue
        rel = path.relative_to(root).as_posix()
        for keyword in keywords:
            if keyword and keyword in rel:
                findings.append(f"{rel}: filename keyword '{keyword}'")
        if PHONE_REGEX.search(rel):
            findings.append(f"{rel}: filename phone regex")
    return findings


def scan_text_files(root: Path, keywords: list[str]) -> list[str]:
    findings: list[str] = []
    for path in root.rglob("*"):
        if not path.is_file() or should_skip(root, path):
            continue
        if path.suffix.lower() not in TEXT_FILE_SUFFIXES and path.name not in TEXT_FILE_SUFFIXES:
            continue
        text = path.read_text(encoding="utf-8", errors="ignore")
        for match in scan_text_content(text, keywords):
            findings.append(f"{path.relative_to(root).as_posix()}: {match}")
    return findings


def scan_excel_files(root: Path, keywords: list[str]) -> list[str]:
    findings: list[str] = []
    excel_files = sorted(root.rglob("*.xls")) + sorted(root.rglob("*.xlsx"))
    if not excel_files:
        return findings

    try:
        import pythoncom
        import win32com.client as win32
    except ImportError:
        return ["Excel scan skipped: pywin32 is not installed."]

    pythoncom.CoInitialize()
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False

    try:
        for path in excel_files:
            if should_skip(root, path):
                continue
            workbook = app.Workbooks.Open(str(path.resolve()), ReadOnly=True)
            try:
                for sheet in workbook.Worksheets:
                    used = sheet.UsedRange
                    for row in range(1, int(used.Rows.Count) + 1):
                        for col in range(1, int(used.Columns.Count) + 1):
                            text = str(sheet.Cells(row, col).Text)
                            if not text:
                                continue
                            for keyword in keywords:
                                if keyword and keyword in text:
                                    rel = path.relative_to(root).as_posix()
                                    findings.append(
                                        f"{rel} [{sheet.Name}!R{row}C{col}]: cell keyword '{keyword}'"
                                    )
                            if PHONE_REGEX.search(text):
                                rel = path.relative_to(root).as_posix()
                                findings.append(f"{rel} [{sheet.Name}!R{row}C{col}]: cell phone regex")
            finally:
                workbook.Close(False)
    finally:
        app.Quit()
        pythoncom.CoUninitialize()

    return findings


def scan_repository(root: Path, keywords: list[str] | None = None) -> list[str]:
    normalized_root = root.resolve()
    active_keywords = list(DEFAULT_KEYWORDS)
    if keywords:
        active_keywords.extend(keywords)
    findings: list[str] = []
    findings.extend(scan_filenames(normalized_root, active_keywords))
    findings.extend(scan_text_files(normalized_root, active_keywords))
    findings.extend(scan_excel_files(normalized_root, active_keywords))
    return findings
