#!/usr/bin/env python3
"""Export VBA modules and the Alphabets table from amnro.xlsm to vba-export/ for git diffs.

Usage:
  uv run --with xlide-mcp --with openpyxl python3 scripts/export_vba.py
  uv run --with xlide-mcp --with openpyxl python3 scripts/export_vba.py --check
"""
import argparse
import csv
import io
import pathlib
import sys
import openpyxl
import pyopenvba

REPO_ROOT = pathlib.Path(__file__).resolve().parent.parent
WB_PATH = REPO_ROOT / "amnro.xlsm"
EXPORT_DIR = REPO_ROOT / "vba-export"


def ext_for_module(name: str, src: str, form_names: set[str]) -> str:
    if name in form_names:
        return ".frm"
    if "Attribute VB_Base" in src or name == "ThisWorkbook" or name.startswith("Sheet"):
        return ".cls"
    return ".bas"


def normalize_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n") + "\n"


def build_expected_files() -> dict[str, str]:
    expected: dict[str, str] = {}
    with pyopenvba.ExcelFile(WB_PATH) as ef:
        form_names = {f.name for f in ef.forms()}
        for name, src in sorted(ef.vba_modules().items()):
            ext = ext_for_module(name, src, form_names)
            expected[f"{name}{ext}"] = normalize_newlines(src)

    wb = openpyxl.load_workbook(WB_PATH, data_only=True)
    if "Alphabets" in wb.sheetnames:
        ws = wb["Alphabets"]
        buf = io.StringIO()
        writer = csv.writer(buf, lineterminator="\n")
        for row in ws.iter_rows(values_only=True):
            if any(v is not None for v in row):
                writer.writerow(["" if v is None else v for v in row])
        expected["alphabets.csv"] = buf.getvalue()
    return expected


def main() -> int:
    parser = argparse.ArgumentParser(description="Export or check VBA modules and Alphabets CSV.")
    parser.add_argument("--check", action="store_true", help="Verify vba-export/ matches amnro.xlsm without writing.")
    args = parser.parse_args()

    expected = build_expected_files()

    if args.check:
        mismatches = []
        if not EXPORT_DIR.exists():
            print("ERROR: vba-export/ does not exist.", file=sys.stderr)
            return 1
        actual_names = {p.name for p in EXPORT_DIR.iterdir() if p.is_file()}
        expected_names = set(expected.keys())
        for extra in sorted(actual_names - expected_names):
            mismatches.append(f"extra file: {extra}")
        for missing in sorted(expected_names - actual_names):
            mismatches.append(f"missing file: {missing}")
        for fname, exp_content in sorted(expected.items()):
            fpath = EXPORT_DIR / fname
            if fpath.exists():
                act_content = normalize_newlines(fpath.read_text(encoding="utf-8"))
                if act_content != exp_content:
                    mismatches.append(f"differs: {fname}")
        if mismatches:
            print("vba-export/ is out of sync with amnro.xlsm:", file=sys.stderr)
            for m in mismatches:
                print(" ", m, file=sys.stderr)
            return 1
        print(f"OK: vba-export/ matches amnro.xlsm ({len(expected)} files).")
        return 0

    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    for existing in list(EXPORT_DIR.iterdir()):
        if existing.is_file() and existing.name not in expected:
            existing.unlink()
    for fname, content in sorted(expected.items()):
        (EXPORT_DIR / fname).write_text(content, encoding="utf-8")
    print(f"Exported {len(expected)} files to {EXPORT_DIR}.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
