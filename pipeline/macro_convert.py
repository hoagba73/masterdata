"""Port of Macro_Honda ConvertData VBA for batch cầu nâng hàng files."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl

from pipeline.config import DEFAULT_MACRO_FILE, MACRO_HEADERS

_SPACE_RE = re.compile(r" {2,}")


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    return _SPACE_RE.sub(" ", str(value).replace("\r", " ").replace("\n", " ").strip())


def _split_label(cell_value: Any) -> str:
    text = _cell_str(cell_value)
    if ":" in text:
        return text.split(":", 1)[1].strip()
    return text


def _merged_value(ws, row: int, col: int) -> Any:
    cell = ws.cell(row=row, column=col)
    for merged in ws.merged_cells.ranges:
        if cell.coordinate in merged:
            return ws.cell(merged.min_row, merged.min_col).value
    return cell.value


def _load_master(macro_path: Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(macro_path, read_only=True, data_only=True)
    ws = wb["Master Data"]

    freq_map: dict[str, tuple[int, str, str]] = {}
    freq_defs = [
        (2, 1, "DAYS"),
        (3, 1, "WEEKS"),
        (4, 1, "MONTHS"),
        (5, 2, "MONTHS"),
        (6, 3, "MONTHS"),
        (7, 4, "MONTHS"),
        (8, 6, "MONTHS"),
        (9, 1, "YEARS"),
        (10, 2, "YEARS"),
        (11, 3, "YEARS"),
    ]
    for row_num, qty, unit in freq_defs:
        label = ws.cell(row_num, 4).value
        if label:
            freq_map[str(label).strip().lower()] = (qty, unit, str(label).upper())

    master = {
        "prefixB": _cell_str(ws.cell(2, 1).value),
        "prefixC": _cell_str(ws.cell(3, 1).value),
        "prefixD": _cell_str(ws.cell(4, 1).value),
        "prefixE1": _cell_str(ws.cell(5, 1).value),
        "prefixE2": _cell_str(ws.cell(6, 1).value),
        "valueE": _cell_str(ws.cell(2, 2).value),
        "valueSpec": _cell_str(ws.cell(3, 2).value),
        "termMechanic": _cell_str(ws.cell(2, 3).value),
        "termElectric": _cell_str(ws.cell(3, 3).value),
        "termInspection": _cell_str(ws.cell(4, 3).value),
        "freq_map": freq_map,
    }
    wb.close()
    return master


def _detect_sheet_type(sh_name: str, master: dict[str, Any], a5_value: str) -> str:
    if sh_name.lower() == master["termMechanic"].lower():
        return master["termMechanic"]
    if master["termElectric"].lower() in sh_name.lower():
        return master["termElectric"]
    if master["termInspection"].lower() in sh_name.lower():
        return master["termInspection"]
    return a5_value.strip()


def _frequency_for_row(ws, row: int, master: dict[str, Any]) -> tuple[int, str, str]:
    for col in range(10, 21):
        if _cell_str(ws.cell(row, col).value):
            frequency = _cell_str(ws.cell(4, col).value)
            return master["freq_map"].get(frequency.lower(), (0, "", ""))
    return (0, "", "")


def convert_workbook(input_path: Path, master: dict[str, Any]) -> list[list[Any]]:
    wb = openpyxl.load_workbook(input_path, data_only=True)
    output: list[list[Any]] = []
    prev_item = ""

    for sh in wb.worksheets:
        sh_name = sh.title.strip()
        a5 = _cell_str(sh.cell(5, 1).value)
        type_from_file = _detect_sheet_type(sh_name, master, a5)
        if not type_from_file:
            continue

        machine_name = _split_label(sh.cell(1, 1).value)
        machine_code = _split_label(sh.cell(1, 4).value)
        prev_item = ""

        for r in range(5, sh.max_row + 1):
            min_val = _cell_str(sh.cell(r, 7).value)
            max_val = _cell_str(sh.cell(r, 8).value)
            unit_val = _cell_str(sh.cell(r, 9).value)
            rela_count = 4 if (min_val or max_val) else 3
            time_qty, time_unit, upper_time = _frequency_for_row(sh, r, master)

            item_raw = _cell_str(_merged_value(sh, r, 3))
            if item_raw:
                prev_item = item_raw
            else:
                item_raw = prev_item
            hang_muc = f"{master['prefixC']}: {item_raw}"

            noi_dung = f"{master['prefixD']}: {_cell_str(_merged_value(sh, r, 4))}"
            method_raw = _cell_str(sh.cell(r, 5).value)
            standard_raw = _cell_str(sh.cell(r, 6).value)
            method_std = (
                f"{master['prefixE1']}: {method_raw}_"
                f"{master['prefixE2']}: {standard_raw}"
            )

            freq_label = ""
            for col in range(10, 21):
                if _cell_str(sh.cell(r, col).value):
                    freq_label = _cell_str(sh.cell(4, col).value)
                    break
            name = f"{master['prefixB']} {type_from_file}_{machine_name}_{freq_label}"

            for j in range(1, rela_count + 1):
                row = [None] * len(MACRO_HEADERS)
                row[0] = machine_code
                row[1] = name
                row[2] = hang_muc
                row[3] = noi_dung

                if j == 1:
                    if rela_count == 4:
                        row[4] = f"{master['valueSpec']} ({unit_val})"
                        row[5] = "SE"
                        row[6] = ""
                    else:
                        row[4] = method_std
                        row[5] = "SO"
                        row[6] = "OK"
                elif j == 2:
                    row[4] = method_std
                    row[5] = "SO"
                    row[6] = "NG" if rela_count == 3 else "OK"
                elif j == 3:
                    if rela_count == 4:
                        row[4] = method_std
                        row[5] = "SO"
                        row[6] = "NG"
                    else:
                        row[4] = master["valueE"]
                        row[5] = "TR"
                        row[6] = ""
                else:
                    row[4] = master["valueE"]
                    row[5] = "TR"
                    row[6] = ""

                if row[5] == "SE":
                    if min_val and max_val:
                        row[7], row[9] = ">", "<"
                    elif min_val:
                        row[7] = "="
                    elif max_val:
                        row[9] = "="
                    row[8] = sh.cell(r, 7).value
                    row[10] = sh.cell(r, 8).value

                row[11] = time_qty or None
                row[12] = time_unit or None
                row[13] = upper_time or None
                output.append(row)

    wb.close()
    return output


def convert_batch(
    input_files: list[Path],
    macro_path: Path = DEFAULT_MACRO_FILE,
) -> list[list[Any]]:
    master = _load_master(macro_path)
    combined: list[list[Any]] = []
    for path in input_files:
        combined.extend(convert_workbook(path, master))
    combined.sort(key=lambda r: (str(r[0] or ""), str(r[1] or "")))
    return combined


def save_macro_output(rows: list[list[Any]], output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Convert")
    ws.append(MACRO_HEADERS)
    for row in rows:
        ws.append(row)
    wb.save(output_path)
    wb.close()
    return output_path
