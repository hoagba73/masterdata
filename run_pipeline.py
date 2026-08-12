"""
run_pipeline.py
Chạy pipeline ngầm: Tool Hạng Mục → KQBD Bảo Dưỡng → Kiểm Định
Không cần giao diện đồ họa (headless).

Sử dụng:
    python run_pipeline.py [--wonum 100000] [--siteid PTF_2R] [--inspformnum 1]
"""

import sys
import os
import time
import argparse
from pathlib import Path
from datetime import datetime

_ROOT = Path(__file__).parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

INPUT_DIR   = Path(r"D:\data chạy tool\input hạng mục\68 máy LPDC + 1 máy khu sửa khuôn\68 máy LPDC + 1 máy khu sửa khuôn")
OUT_ROOT    = Path(r"D:\data chạy tool\output pipeline")
TIMESTAMP   = datetime.now().strftime("%Y%m%d_%H%M%S")
OUT_DIR     = OUT_ROOT / TIMESTAMP

parser = argparse.ArgumentParser()
parser.add_argument("--wonum",       type=int, default=1)
parser.add_argument("--siteid",      type=str, default="PTF_2R")
parser.add_argument("--inspformnum", type=int, default=1)
args = parser.parse_args()

WONUM       = args.wonum
SITEID      = args.siteid
INSPFORMNUM = args.inspformnum

LOG_FILE = OUT_ROOT / f"pipeline_log_{TIMESTAMP}.txt"

def log(msg, level="INFO"):
    ts = datetime.now().strftime("%H:%M:%S")
    line = f"[{ts}] [{level}] {msg}"
    print(line, flush=True)
    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")

def progress(msg):
    log(msg, "STEP")

def step1_hang_muc():
    log("=" * 60)
    log("BUOC 1: TOOL HANG MUC")
    input_files = sorted(INPUT_DIR.glob("*.xlsx"))
    if not input_files:
        raise FileNotFoundError(f"Khong tim thay file Excel trong {INPUT_DIR}")
    log(f"  Tim thay {len(input_files)} file Excel dau vao.")
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = OUT_DIR / f"HangMuc_Output_{TIMESTAMP}.xlsx"
    from Tool_hangmuc.hangmuc_builder import process_hangmuc
    t0 = time.time()
    n_forms = process_hangmuc(
        input_paths=[str(f) for f in input_files],
        output_path=str(output_path),
        start_inspformnum=INSPFORMNUM,
        site_id=SITEID,
        progress_callback=progress,
        cancel_check=None,
    )
    log(f"OK Buoc 1: {n_forms} inspection forms | {time.time()-t0:.1f}s")
    log(f"   File: {output_path}")
    return output_path

def step2_kqbd(hang_muc_file):
    log("=" * 60)
    log("BUOC 2: TOOL KQBD BAO DUONG")
    from pipeline.wo_builder import process_wo_sheets
    out_dir_kqbd = OUT_DIR / "kqbd_bao_duong"
    out_dir_kqbd.mkdir(parents=True, exist_ok=True)
    output_path = out_dir_kqbd / f"KQBD_BaoDuong_{TIMESTAMP}.xlsx"
    t0 = time.time()
    wo_count = process_wo_sheets(
        input_path=hang_muc_file,
        output_path=output_path,
        start_wonum=WONUM,
        site_id=SITEID,
        progress_callback=progress,
        cancel_check=None,
    )
    final_path = output_path
    if wo_count and wo_count > 0:
        last_wonum = WONUM + wo_count - 1
        new_name = f"KQBD_BaoDuong_{TIMESTAMP}_WO_{WONUM}-{last_wonum}.xlsx"
        final_path = out_dir_kqbd / new_name
        if output_path.exists():
            output_path.rename(final_path)
    log(f"OK Buoc 2 | {time.time()-t0:.1f}s | {final_path}")
    return final_path

def step3_kiem_dinh(hang_muc_file):
    log("=" * 60)
    log("BUOC 3: TOOL KIEM DINH")
    from pipeline.kiemdinh_builder import process_wo_sheets as process_kiemdinh
    out_dir_kd = OUT_DIR / "kiem_dinh"
    out_dir_kd.mkdir(parents=True, exist_ok=True)
    output_path = out_dir_kd / f"KiemDinh_{TIMESTAMP}.xlsx"
    t0 = time.time()
    process_kiemdinh(
        input_path=hang_muc_file,
        output_path=output_path,
        start_wonum=WONUM,
        site_id=SITEID,
        progress_callback=progress,
        cancel_check=None,
    )
    log(f"OK Buoc 3 | {time.time()-t0:.1f}s | {output_path}")
    return output_path

if __name__ == "__main__":
    t_total = time.time()
    log("=" * 60)
    log(f"BAT DAU PIPELINE | SITEID={SITEID} | WONUM={WONUM} | INSPFORMNUM={INSPFORMNUM}")
    try:
        hm = step1_hang_muc()
        kq = step2_kqbd(hm)
        kd = step3_kiem_dinh(hm)
        total = time.time() - t_total
        log("=" * 60)
        log(f"PIPELINE HOAN TAT THANH CONG | {total:.1f}s")
        log(f"  Output folder : {OUT_DIR}")
        log(f"  Hang Muc      : {hm.name}")
        log(f"  KQBD BD       : {kq.name}")
        log(f"  Kiem Dinh     : {kd.name}")
        log(f"  Log           : {LOG_FILE}")
    except Exception as e:
        import traceback
        log(f"PIPELINE THAT BAI: {e}", "ERROR")
        log(traceback.format_exc(), "ERROR")
        sys.exit(1)
