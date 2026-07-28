#!/usr/bin/env python3
"""Static repository checks with no third-party dependencies."""

from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]

REQUIRED_FILES = {
    ".editorconfig",
    ".gitignore",
    "README.md",
    "AGENTS.md",
    "CONTRIBUTING.md",
    "SECURITY.md",
    "AI_Metadata/README.md",
    "AI_Metadata/Research/TECHNICAL_EVIDENCE.md",
    "docs/ARCHITECTURE.md",
    "docs/INSTALLATION.md",
    "docs/USAGE.md",
    "docs/LIMITATIONS.md",
    "docs/SOURCES.md",
    "docs/TROUBLESHOOTING.md",
    "examples/DemoOrderLines.csv",
    "examples/demo_order_lines.json",
    "src/sql/001_excel_json_import.sql",
    "src/sql/002_demo_order_lines.sql",
    "src/sql/uninstall.sql",
    "src/vba/ExcelJsonImport.bas",
    "tests/sql/run_all.sql",
    "tests/sql/test_excel_json_import.sql",
}

EXPECTED_DEMO_COLUMNS = [
    "OrderNumber",
    "LineNumber",
    "ProductCode",
    "Quantity",
    "UnitPrice",
    "OrderDate",
    "Note",
]

FORBIDDEN_DEMO_VALUES = {
    "Alice" + " Müller",
    "Bob" + " Schmidt",
    "Clara" + " Fischer",
}


def fail(errors: list[str], message: str) -> None:
    errors.append(message)


def read_text(relative_path: str) -> str:
    return (ROOT / relative_path).read_text(encoding="utf-8")


def validate_required_files(errors: list[str]) -> None:
    missing = sorted(path for path in REQUIRED_FILES if not (ROOT / path).is_file())
    if missing:
        fail(errors, "Missing required files: " + ", ".join(missing))


def validate_text_files(errors: list[str]) -> None:
    text_suffixes = {".md", ".sql", ".bas", ".py", ".yml", ".yaml", ".csv"}

    for path in ROOT.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in text_suffixes:
            continue

        raw = path.read_bytes()
        relative = path.relative_to(ROOT).as_posix()

        if b"\x00" in raw:
            fail(errors, f"NUL byte in text file: {relative}")

        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError as exc:
            fail(errors, f"Invalid UTF-8 in {relative}: {exc}")
            continue

        if not text.endswith("\n"):
            fail(errors, f"Missing final newline: {relative}")

        for line_number, line in enumerate(text.splitlines(), start=1):
            if line.rstrip(" \t") != line:
                fail(errors, f"Trailing whitespace: {relative}:{line_number}")

        for forbidden in FORBIDDEN_DEMO_VALUES:
            if forbidden in text:
                fail(errors, f"Unmarked person-like demo value in {relative}: {forbidden}")


def validate_public_documentation(errors: list[str]) -> None:
    public_files = [ROOT / "README.md", *sorted((ROOT / "docs").glob("*.md"))]
    internal_markers = (
        "AI_Metadata",
        "ChatGPT",
        "Codex",
        "Prompt-Histor",
        "Chat-Export",
    )

    for path in public_files:
        text = path.read_text(encoding="utf-8")
        for marker in internal_markers:
            if marker.casefold() in text.casefold():
                fail(
                    errors,
                    f"Internal authoring marker in public documentation: "
                    f"{path.relative_to(ROOT)} ({marker})",
                )


def validate_local_markdown_links(errors: list[str]) -> None:
    link_pattern = re.compile(r"\[[^\]]+\]\(([^)]+)\)")

    for path in [ROOT / "README.md", *sorted((ROOT / "docs").glob("*.md"))]:
        text = path.read_text(encoding="utf-8")
        for target in link_pattern.findall(text):
            if (
                "://" in target
                or target.startswith("#")
                or target.startswith("mailto:")
            ):
                continue

            local_target = target.split("#", 1)[0]
            resolved = (path.parent / local_target).resolve()

            try:
                resolved.relative_to(ROOT)
            except ValueError:
                fail(errors, f"Link escapes repository: {path.name} -> {target}")
                continue

            if not resolved.exists():
                fail(errors, f"Broken local link: {path.name} -> {target}")


def validate_examples(errors: list[str]) -> None:
    json_path = ROOT / "examples/demo_order_lines.json"
    csv_path = ROOT / "examples/DemoOrderLines.csv"

    with json_path.open(encoding="utf-8") as handle:
        payload = json.load(handle)

    if not isinstance(payload, list) or not payload:
        fail(errors, "JSON example must be a non-empty array.")
    else:
        for index, row in enumerate(payload):
            if list(row.keys()) != EXPECTED_DEMO_COLUMNS:
                fail(errors, f"Unexpected JSON columns in row {index}.")

    with csv_path.open(encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        rows = list(reader)

    if reader.fieldnames != EXPECTED_DEMO_COLUMNS:
        fail(errors, "CSV headers do not match the demo contract.")

    if len(rows) != len(payload):
        fail(errors, "CSV and JSON examples contain different row counts.")


def validate_sql(errors: list[str]) -> None:
    framework_sql = read_text("src/sql/001_excel_json_import.sql")
    demo_sql = read_text("src/sql/002_demo_order_lines.sql")
    combined = framework_sql + "\n" + demo_sql

    required_fragments = (
        "CREATE OR ALTER PROCEDURE ExcelJsonImport.usp_SubmitBatch",
        "HASHBYTES('SHA2_256'",
        "CREATE OR ALTER PROCEDURE ExcelJsonImport.usp_GetImportStatus",
        "CREATE OR ALTER PROCEDURE Demo.usp_ApplyOrderLines",
        "TRY_CONVERT(decimal(18,4)",
        "GRANT EXECUTE",
    )

    for fragment in required_fragments:
        if fragment not in combined:
            fail(errors, f"Missing SQL contract fragment: {fragment}")

    if re.search(r"\bMERGE\b", combined, flags=re.IGNORECASE):
        fail(errors, "SQL implementation must not use MERGE.")

    if "@TargetTable" in combined or "sp_executesql" in combined:
        fail(errors, "Generic client-controlled SQL targets are not allowed.")

    for relative_path in (
        "src/sql/001_excel_json_import.sql",
        "src/sql/002_demo_order_lines.sql",
    ):
        text = read_text(relative_path)
        if re.search(r"^\s*USE\s+", text, flags=re.IGNORECASE | re.MULTILINE):
            fail(errors, f"Deployment script must not select a database: {relative_path}")


def validate_vba(errors: list[str]) -> None:
    vba = read_text("src/vba/ExcelJsonImport.bas")

    if not vba.startswith('Attribute VB_Name = "ExcelJsonImport"\nOption Explicit\n'):
        fail(errors, "VBA module header is invalid.")

    required_fragments = (
        "CreateObject(\"ADODB.Connection\")",
        "Provider=MSOLEDBSQL19;",
        "DataTypeCompatibility=80;",
        "ExcelJsonImport.usp_SubmitBatch",
        "Demo.usp_ApplyOrderLines",
        "Private Function JsonEscape",
        "Private Function CreateImportToken",
    )

    for fragment in required_fragments:
        if fragment not in vba:
            fail(errors, f"Missing VBA contract fragment: {fragment}")

    forbidden_fragments = (
        "Provider=SQLOLEDB;",
        "As ADODB.",
        "Private Const SQL_PASSWORD As String",
        "Private Const SQL_USER As String",
    )

    for fragment in forbidden_fragments:
        if fragment in vba:
            fail(errors, f"Forbidden VBA fragment: {fragment}")

    if len(re.findall(r"^\s*(?:Public|Private)\s+Sub\b", vba, re.MULTILINE)) != len(
        re.findall(r"^\s*End Sub\s*$", vba, re.MULTILINE)
    ):
        fail(errors, "Unbalanced VBA Sub blocks.")

    if len(
        re.findall(r"^\s*(?:Public|Private)\s+Function\b", vba, re.MULTILINE)
    ) != len(re.findall(r"^\s*End Function\s*$", vba, re.MULTILINE)):
        fail(errors, "Unbalanced VBA Function blocks.")

    for line_number, line in enumerate(vba.splitlines(), start=1):
        if len(line) > 1023:
            fail(errors, f"VBA physical line exceeds 1023 characters: {line_number}")


def validate_rules(errors: list[str]) -> None:
    agents = read_text("AGENTS.md")
    required_rule_fragments = (
        "Datenschutz und Vertraulichkeit",
        "Dokumentationsgrenzen",
        "Evidence-first",
        "KI-generierte Commit Messages",
        "Branch- und Pull-Request-Hygiene",
        "Codex:",
    )

    for fragment in required_rule_fragments:
        if fragment not in agents:
            fail(errors, f"Missing repository rule: {fragment}")


def main() -> int:
    errors: list[str] = []

    validate_required_files(errors)
    if errors:
        for error in errors:
            print(f"ERROR: {error}", file=sys.stderr)
        return 1

    validate_text_files(errors)
    validate_public_documentation(errors)
    validate_local_markdown_links(errors)
    validate_examples(errors)
    validate_sql(errors)
    validate_vba(errors)
    validate_rules(errors)

    if errors:
        for error in errors:
            print(f"ERROR: {error}", file=sys.stderr)
        print(f"{len(errors)} validation error(s).", file=sys.stderr)
        return 1

    print("Repository validation passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
