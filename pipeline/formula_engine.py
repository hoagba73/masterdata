"""Evaluate Check List IF_NEW numbering rules in Python."""
from __future__ import annotations

from typing import Any
from .ai_module import validate_and_fix_row


def group_seq(group_id: Any, sequence: Any) -> str:
    gid = str(int(group_id)) if group_id is not None else "0"
    seq = str(int(sequence)) if sequence is not None else "0"
    if len(seq) == 1:
        suffix = ".00"
    elif len(seq) == 2:
        suffix = ".0"
    else:
        suffix = "."
    return f"{gid}{suffix}{seq}"


def inspformnum(curr_name: str, prev_name: str, prev_num: int) -> int:
    return prev_num if curr_name == prev_name else prev_num + 1


def inspquestionnum(
    curr_form: int,
    prev_form: int,
    curr_m: str,
    prev_m: str,
    curr_n: str,
    prev_n: str,
    prev_q: int,
) -> int:
    if curr_form != prev_form or curr_m != prev_m or curr_n != prev_n:
        return prev_q + 1
    return prev_q


def groupid(curr_form: int, prev_form: int, curr_m: str, prev_m: str, prev_gid: int) -> int:
    if curr_form != prev_form:
        return 1
    return prev_gid if curr_m == prev_m else prev_gid + 1


def sequence_num(
    curr_form: int,
    prev_form: int,
    curr_gid: int,
    prev_gid: int,
    curr_n: str,
    prev_n: str,
    prev_seq: int,
) -> int:
    if curr_gid != prev_gid:
        return 1
    if curr_n == prev_n:
        return prev_seq
    if curr_form != prev_form:
        return 1
    return prev_seq + 1


def inspfieldnum(curr_s: str, prev_s: str, prev_field: int) -> int:
    return prev_field + 1 if curr_s != prev_s else prev_field


def required(fieldtype: str) -> int | str:
    if fieldtype in ("SE", "SO"):
        return 1
    if fieldtype == "TR":
        return 0
    return ""


def field_sequence(fieldtypes: list[str], index: int) -> int | str:
    """Simplified IF_NEW step 11 alternate formula."""
    ft = fieldtypes[index]
    if ft == "SE":
        return 1
    if ft == "SO":
        start = 0
        for i in range(index, -1, -1):
            if fieldtypes[i] == "TR":
                start = i + 1
                break
        has_se = any(fieldtypes[j] == "SE" for j in range(start, index + 1))
        return 2 if has_se else 1
    if ft == "TR":
        start = 0
        for i in range(index, -1, -1):
            if fieldtypes[i] == "TR":
                start = i + 1
                break
        has_se = any(fieldtypes[j] == "SE" for j in range(start, index + 1))
        return 3 if has_se else 2
    return ""


def option_sequence(option: str) -> int | str:
    if option == "OK":
        return 1
    if option == "NG":
        return 2
    return ""


def detect_siteid(asset_code: str, default: str = "NBF_2R") -> str:
    code = (asset_code or "").upper()
    if code.startswith("PTF"):
        return "PTF_2R"
    if code.startswith("NBF"):
        return "NBF_2R"
    return default


def apply_nhap_formulas(rows: list[dict[str, Any]], defaults: dict[str, Any]) -> list[dict[str, Any]]:
    if not rows:
        return rows

    fieldtypes = [str(r.get("S") or "") for r in rows]
    prev: dict[str, Any] = {}
    inspform_raw = str(defaults["INSPFORMNUM_START"])
    padding = len(inspform_raw)
    inspform = int(inspform_raw)
    question = defaults["INSPQUESTIONNUM_START"]
    fieldnum = defaults["INSPFIELDNUM_START"]

    for i, row in enumerate(rows):
        name = str(row.get("B") or "")
        asset = str(row.get("asset") or "")
        m_val = str(row.get("M") or "")
        n_val = str(row.get("N") or "")
        s_val = str(row.get("S") or "")

        if i == 0:
            row["A"] = str(inspform).zfill(padding)
            row["I"] = question
            row["J"] = 1
            row["K"] = 1
            row["L"] = group_seq(1, 1)
            row["O"] = fieldnum
        else:
            inspform = inspformnum(name, str(prev.get("B") or ""), int(prev.get("A") or inspform))
            question = inspquestionnum(
                inspform,
                int(prev.get("A") or inspform),
                m_val,
                str(prev.get("M") or ""),
                n_val,
                str(prev.get("N") or ""),
                int(prev.get("I") or question),
            )
            gid = groupid(
                inspform,
                int(prev.get("A") or inspform),
                m_val,
                str(prev.get("M") or ""),
                int(prev.get("J") or 1),
            )
            seq = sequence_num(
                inspform,
                int(prev.get("A") or inspform),
                gid,
                int(prev.get("J") or 1),
                n_val,
                str(prev.get("N") or ""),
                int(prev.get("K") or 1),
            )
            fieldnum = inspfieldnum(s_val, str(prev.get("S") or ""), int(prev.get("O") or fieldnum))

            row["A"] = str(inspform).zfill(padding)
            row["I"] = question
            row["J"] = gid
            row["K"] = seq
            row["L"] = group_seq(gid, seq)
            row["O"] = fieldnum

        row = validate_and_fix_row(row, "ALN")
        
        row["D"] = defaults["STATUS"]
        row["E"] = defaults["REVISION"]
        row["G"] = detect_siteid(asset, defaults.get("SITEID_NBF", "NBF_2R"))
        row["H"] = defaults["ORGID"]
        row["P"] = required(s_val)
        row["Q"] = 1
        row["R"] = field_sequence(fieldtypes, i)
        row["V"] = option_sequence(str(row.get("U") or ""))

        prev = row.copy()
        rows[i] = row

    return rows
