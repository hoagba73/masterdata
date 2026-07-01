"""Inspect Excel workbook structure for pipeline development."""
import json
import os
import sys
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

DATA_DIR = Path(r"E:\Works\Data")
INPUT_DIR = DATA_DIR / "MS NBF"

FILES = {
    "input_sample": INPUT_DIR / "1. Cầu nâng hàng số 1.xlsx",
    "checklist": DATA_DIR / "Copy of Check list làm Inspection Form_110526.xlsx",
    "macro": DATA_DIR / "Macro_Honda_v1.7.xlsm",
    "mxloader": DATA_DIR / "MS NBF" / "MxLoader_MS NBF 25 Máy_Tho.xlsx",
}

OUT = Path(__file__).resolve().parent.parent / "output" / "inspect_report.json"


def sample_sheet(ws, max_rows: int = 6, max_cols: int = 15):
    rows = []
    for row in ws.iter_rows(min_row=1, max_row=max_rows, max_col=max_cols, values_only=True):
        rows.append([str(c) if c is not None else None for c in row])
    return rows


def inspect_workbook(key: str, path: Path) -> dict:
    info = {"key": key, "path": str(path), "exists": path.exists()}
    if not path.exists():
        return info

    wb = openpyxl.load_workbook(
        path,
        read_only=True,
        data_only=False,
        keep_vba=path.suffix.lower() == ".xlsm",
    )
    info["sheets"] = []
    for sn in wb.sheetnames:
        ws = wb[sn]
        info["sheets"].append(
            {
                "name": sn,
                "max_row": ws.max_row,
                "max_col": ws.max_column,
                "sample": sample_sheet(ws),
            }
        )
    wb.close()
    return info


def main():
    report = {k: inspect_workbook(k, p) for k, p in FILES.items()}
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
