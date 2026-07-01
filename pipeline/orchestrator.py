"""End-to-end ETL orchestrator for cầu nâng hàng batch processing."""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from pipeline.ai_reporter import generate_insights
from pipeline.config import (
    DEFAULT_CHECKLIST_FILE,
    DEFAULT_INPUT_DIR,
    DEFAULT_MACRO_FILE,
    DEFAULT_MXLOADER_TEMPLATE,
    OUTPUT_DIR,
)
from pipeline.macro_convert import convert_batch, save_macro_output
from pipeline.mxloader_builder import build_mxloader


LogFn = Callable[[str, str], None]


@dataclass
class PipelineResult:
    success: bool
    input_files: list[str]
    macro_output: str | None = None
    mxloader_output: str | None = None
    validation_report: dict[str, Any] = field(default_factory=dict)
    logs: list[dict[str, str]] = field(default_factory=list)
    ai_insights: list[str] = field(default_factory=list)
    error: str | None = None


def _default_log(text: str, level: str = "info") -> None:
    try:
        print(f"[{level.upper()}] {text}")
    except UnicodeEncodeError:
        print(f"[{level.upper()}] {text.encode('ascii', 'replace').decode('ascii')}")


def discover_cau_nang_files(input_dir: Path = DEFAULT_INPUT_DIR) -> list[Path]:
    files = sorted(input_dir.glob("*.xlsx"))
    return [f for f in files if "cầu nâng" in f.name.lower() or "cau nang" in f.name.lower()]


def run_pipeline(
    input_files: list[Path] | None = None,
    input_dir: Path = DEFAULT_INPUT_DIR,
    macro_path: Path = DEFAULT_MACRO_FILE,
    checklist_path: Path = DEFAULT_CHECKLIST_FILE,
    mxloader_template: Path = DEFAULT_MXLOADER_TEMPLATE,
    output_dir: Path = OUTPUT_DIR,
    defaults_override: dict[str, Any] | None = None,
    log: LogFn = _default_log,
) -> PipelineResult:
    logs: list[dict[str, str]] = []

    def add_log(text: str, level: str = "info") -> None:
        entry = {
            "time": datetime.now().strftime("%H:%M:%S"),
            "text": text,
            "type": level,
        }
        logs.append(entry)
        log(text, level)

    try:
        output_dir.mkdir(parents=True, exist_ok=True)

        if input_files is None:
            input_files = discover_cau_nang_files(input_dir)

        if not input_files:
            raise FileNotFoundError(f"Không tìm thấy file cầu nâng hàng trong {input_dir}")

        add_log(f"System initialized. {len(input_files)} input file(s) queued.", "info")
        add_log("[EXTRACT] Loading Master Data from Macro_Honda...", "info")

        if not macro_path.exists():
            raise FileNotFoundError(f"Macro file not found: {macro_path}")
        if not checklist_path.exists():
            raise FileNotFoundError(f"Checklist file not found: {checklist_path}")
        if not mxloader_template.exists():
            raise FileNotFoundError(f"MxLoader template not found: {mxloader_template}")

        add_log("[EXTRACT] Converting Cơ/Điện sheets (Macro ConvertData logic)...", "info")
        macro_rows = convert_batch(input_files, macro_path)
        add_log(
            f"[EXTRACT] Parsed {len(macro_rows)} rows from {len(input_files)} file(s).",
            "success",
        )

        macro_out = output_dir / "Macro_Output.xlsx"
        save_macro_output(macro_rows, macro_out)
        add_log(f"[EXTRACT] Macro data saved: {macro_out.name}", "success")

        add_log('[TRANSFORM] Applying rules from "Check List IF_NEW"...', "info")
        mxloader_out = output_dir / "MxLoader_Output.xlsx"
        _, nhap_dicts = build_mxloader(
            macro_rows,
            template_path=mxloader_template,
            output_path=mxloader_out,
            defaults=defaults_override,
        )
        add_log("[TRANSFORM] nháp / ND / HM / Condition sheets populated.", "success")

        add_log("[LOAD] MxLoader output generated.", "success")

        inspform_nums = [int(r.get("A", 0)) for r in nhap_dicts if r.get("A")]
        inspformnum_range = {
            "start": min(inspform_nums) if inspform_nums else None,
            "end": max(inspform_nums) if inspform_nums else None,
        }

        validation = {
            "input_file_count": len(input_files),
            "macro_row_count": len(macro_rows),
            "checklist_source": str(checklist_path),
            "inspformnum_range": inspformnum_range,
            "errors": [],
            "warnings": [],
        }
        report_path = output_dir / "Validation_Report.json"
        report_path.write_text(json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8")

        log_path = output_dir / "Processing_Log.txt"
        log_path.write_text(
            "\n".join(f"[{e['time']}] {e['text']}" for e in logs),
            encoding="utf-8",
        )
        
        ai_insights = generate_insights(nhap_dicts)

        add_log("Pipeline processing finished successfully.", "success")

        return PipelineResult(
            success=True,
            input_files=[str(p) for p in input_files],
            macro_output=str(macro_out),
            mxloader_output=str(mxloader_out),
            validation_report=validation,
            logs=logs,
        )
    except Exception as exc:
        add_log(f"Pipeline failed: {exc}", "warning")
        return PipelineResult(
            success=False,
            input_files=[str(p) for p in (input_files or [])],
            logs=logs,
            error=str(exc),
        )
