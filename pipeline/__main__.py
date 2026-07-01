"""CLI: python -m pipeline [--input-dir PATH] [--files file1.xlsx ...]"""
from __future__ import annotations

import argparse
from pathlib import Path

from pipeline.config import DEFAULT_INPUT_DIR
from pipeline.orchestrator import discover_cau_nang_files, run_pipeline


def main() -> int:
    parser = argparse.ArgumentParser(description="AMS Data Pipeline - Cầu nâng hàng batch ETL")
    parser.add_argument("--input-dir", type=Path, default=DEFAULT_INPUT_DIR)
    parser.add_argument("--files", nargs="*", type=Path, help="Specific input xlsx files")
    args = parser.parse_args()

    files = args.files if args.files else None
    if files is None:
        files = discover_cau_nang_files(args.input_dir)
        print(f"Discovered {len(files)} cầu nâng hàng file(s) in {args.input_dir}")

    result = run_pipeline(input_files=files)
    if result.success:
        print(f"\nMacro output : {result.macro_output}")
        print(f"MxLoader out : {result.mxloader_output}")
        return 0
    print(f"\nError: {result.error}")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
