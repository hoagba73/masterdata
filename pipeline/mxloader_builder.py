"""Build MxLoader workbook from macro output using Check List IF_NEW rules."""
from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from pipeline.config import DEFAULTS, DEFAULT_MXLOADER_TEMPLATE, MACRO_HEADERS
from pipeline.formula_engine import apply_nhap_formulas, groupid


def _macro_row_to_nhap_dict(macro_row: list[Any]) -> dict[str, Any]:
    return {
        "asset": macro_row[0],
        "B": macro_row[1],
        "M": macro_row[2],
        "N": macro_row[3],
        "T": macro_row[4],
        "S": macro_row[5],
        "U": macro_row[6],
        "AJ": macro_row[7] if len(macro_row) > 7 else None,
        "AK": macro_row[8] if len(macro_row) > 8 else None,
        "AL": macro_row[9] if len(macro_row) > 9 else None,
        "AM": macro_row[10] if len(macro_row) > 10 else None,
        "freq": macro_row[11] if len(macro_row) > 11 else None,
        "frequnit": macro_row[12] if len(macro_row) > 12 else None,
        "zatt": macro_row[13] if len(macro_row) > 13 else None,
    }


def _write_nhap_rows(ws: Worksheet, rows: list[dict[str, Any]], start_row: int = 3) -> None:
    col_map = {
        "A": 1, "B": 2, "C": 3, "D": 4, "E": 5, "F": 6, "G": 7, "H": 8,
        "I": 9, "J": 10, "K": 11, "L": 12, "M": 13, "N": 14, "O": 15,
        "P": 16, "Q": 17, "R": 18, "S": 19, "T": 20, "U": 21, "V": 22,
        "AJ": 36, "AK": 37, "AL": 38, "AM": 39,
    }
    for offset, row in enumerate(rows):
        r = start_row + offset
        for key, col in col_map.items():
            if key in row and row[key] is not None and row[key] != "":
                ws.cell(r, col, row[key])


def _clear_sheet_data(ws: Worksheet, start_row: int = 3) -> None:
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)


def _copy_values_only(src: Worksheet, dst: Worksheet, start_row: int = 3) -> None:
    _clear_sheet_data(dst, start_row)
    for r in range(start_row, src.max_row + 1):
        for c in range(1, src.max_column + 1):
            val = src.cell(r, c).value
            if isinstance(val, str) and val.startswith("="):
                continue
            dst.cell(r, c, val)


def _build_hm_rows(nd_rows: list[dict[str, Any]], defaults: dict[str, Any]) -> list[dict[str, Any]]:
    ng_rows = [r for r in nd_rows if str(r.get("U") or "").upper() == "NG"]
    seen: set[tuple[Any, Any, Any]] = set()
    hm_rows: list[dict[str, Any]] = []
    qnum = defaults["HM_QUESTIONNUM_START"]

    for row in ng_rows:
        key = (row.get("A"), row.get("B"), row.get("M"))
        if key in seen:
            continue
        seen.add(key)
        hm = {
            "A": row.get("A"),
            "B": row.get("B"),
            "D": defaults["STATUS"],
            "E": defaults["REVISION"],
            "F": defaults["TYPE"],
            "G": row.get("G"),
            "H": defaults["ORGID"],
            "I": qnum,
            "K": 0,
            "M": row.get("M"),
        }
        hm_rows.append(hm)
        qnum += 1

    prev: dict[str, Any] = {}
    for i, row in enumerate(hm_rows):
        if i == 0:
            row["J"] = 1
            row["L"] = 1
        else:
            gid = groupid(
                int(row.get("A") or 0),
                int(prev.get("A") or 0),
                str(row.get("M") or ""),
                str(prev.get("M") or ""),
                int(prev.get("J") or 1),
            )
            row["J"] = gid
            row["L"] = gid
        prev = row
    return hm_rows


def _build_condition_rows(nd_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    se_rows = [r for r in nd_rows if str(r.get("S") or "").upper() == "SE"]
    cond: list[dict[str, Any]] = []
    for row in se_rows:
        cond.append({
            "A": row.get("A"),
            "B": row.get("B"),
            "D": row.get("D"),
            "E": row.get("E"),
            "F": row.get("F"),
            "G": row.get("G"),
            "H": row.get("H"),
            "AA": row.get("I"),
            "AB": row.get("O"),
            "AF": 0,
            "AG": 0,
            "AI": 0,
            "AJ": row.get("AJ"),
            "AK": row.get("AK"),
            "AL": row.get("AL"),
            "AM": row.get("AM"),
        })
    return cond


def _build_macro_nhap(macro_rows: list[list[Any]]) -> list[list[Any]]:
    seen: set[tuple[Any, ...]] = set()
    out: list[list[Any]] = []
    for row in macro_rows:
        key = (row[0], row[1], row[11], row[12], row[13])
        if key in seen:
            continue
        seen.add(key)
        out.append([row[0], row[1], row[11], row[12], row[13]])
    return out


def build_mxloader(
    macro_rows: list[list[Any]],
    template_path: Path = DEFAULT_MXLOADER_TEMPLATE,
    output_path: Path | None = None,
    defaults: dict[str, Any] | None = None,
) -> tuple[Path, list[dict[str, Any]]]:
    defaults = {**DEFAULTS, **(defaults or {})}
    if output_path is None:
        output_path = template_path.parent / "MxLoader_Output.xlsx"

    shutil.copy2(template_path, output_path)
    wb = openpyxl.load_workbook(output_path)

    # Sheet Macro
    macro_sheet_name = "Macro"
    for name in ["Macro", "Tổng hợp Macro", "Tổng hợp Macro máy"]:
        if name in wb.sheetnames:
            macro_sheet_name = name
            break
    if macro_sheet_name not in wb.sheetnames:
        print(f"Lỗi: Không tìm thấy sheet {macro_sheet_name}")
        return

    macro_ws = wb[macro_sheet_name]
    _clear_sheet_data(macro_ws, 2)
    macro_ws.cell(1, 1, "Mã tài sản")
    for i, header in enumerate(MACRO_HEADERS, start=1):
        macro_ws.cell(1, i, header)
    for i, row in enumerate(macro_rows, start=2):
        for j, val in enumerate(row, start=1):
            macro_ws.cell(i, j, val)

    # Macro_nháp
    if "Macro_nháp" in wb.sheetnames:
        mn = wb["Macro_nháp"]
        _clear_sheet_data(mn, 2)
        mn.cell(1, 1, "Mã tài sản")
        mn.cell(1, 2, "NAME")
        mn.cell(1, 3, "FREQUENCY")
        mn.cell(1, 4, "FREQUNIT")
        mn.cell(1, 5, "ZATT_CHUKI")
        for i, row in enumerate(_build_macro_nhap(macro_rows), start=2):
            for j, val in enumerate(row, start=1):
                mn.cell(i, j, val)

    # nháp
    nhap_dicts = [_macro_row_to_nhap_dict(r) for r in macro_rows]
    nhap_dicts = apply_nhap_formulas(nhap_dicts, defaults)
    nhap_ws = wb["nháp"]
    _clear_sheet_data(nhap_ws, 3)
    _write_nhap_rows(nhap_ws, nhap_dicts, start_row=3)

    # ND - copy nháp values, remove column M later is manual in checklist;
    # we copy without M by writing to ND directly
    if "ND" in wb.sheetnames:
        nd_ws = wb["ND"]
        _clear_sheet_data(nd_ws, 3)
        for offset, row in enumerate(nhap_dicts):
            r = 3 + offset
            nd_ws.cell(r, 1, row.get("A"))
            nd_ws.cell(r, 2, row.get("B"))
            nd_ws.cell(r, 4, row.get("D"))
            nd_ws.cell(r, 5, row.get("E"))
            nd_ws.cell(r, 6, row.get("F"))
            nd_ws.cell(r, 7, row.get("G"))
            nd_ws.cell(r, 8, row.get("H"))
            nd_ws.cell(r, 9, row.get("I"))
            nd_ws.cell(r, 10, row.get("J"))
            nd_ws.cell(r, 11, row.get("K"))
            nd_ws.cell(r, 12, row.get("L"))
            nd_ws.cell(r, 14, row.get("N"))
            nd_ws.cell(r, 15, row.get("O"))
            nd_ws.cell(r, 16, row.get("P"))
            nd_ws.cell(r, 17, row.get("Q"))
            nd_ws.cell(r, 18, row.get("R"))
            nd_ws.cell(r, 19, row.get("S"))
            nd_ws.cell(r, 20, row.get("T"))
            nd_ws.cell(r, 21, row.get("U"))
            nd_ws.cell(r, 22, row.get("V"))

    # HM
    hm_rows = _build_hm_rows(nhap_dicts, defaults)
    if "HM" in wb.sheetnames and hm_rows:
        hm_ws = wb["HM"]
        _clear_sheet_data(hm_ws, 3)
        _write_nhap_rows(hm_ws, hm_rows, start_row=3)

    # Condition
    cond_rows = _build_condition_rows(nhap_dicts)
    for sheet_name in ("Condition", "Condition Thông Số", "Condition thông số"):
        if sheet_name in wb.sheetnames:
            cws = wb[sheet_name]
            _clear_sheet_data(cws, 3)
            _write_nhap_rows(cws, cond_rows, start_row=3)
            break

    wb.save(output_path)
    wb.close()
    return output_path, nhap_dicts
