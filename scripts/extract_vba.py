from pathlib import Path

from oletools.olevba import VBA_Parser

macro = Path(r"E:\Works\Data\Macro_Honda_v1.7.xlsm")
out = Path(__file__).resolve().parent.parent / "output" / "macro_vba_full.txt"
out.parent.mkdir(parents=True, exist_ok=True)

lines: list[str] = []
vbap = VBA_Parser(str(macro))
for _, _, macro_name, vba_code in vbap.extract_macros():
    lines.append(f"=== {macro_name} ===")
    lines.extend(vba_code.splitlines())
    lines.append("")
vbap.close()

out.write_text("\n".join(lines), encoding="utf-8")
print(f"Wrote {out} ({len(lines)} lines)")