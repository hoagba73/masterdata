"""FastAPI server for AMS Data Pipeline."""
from __future__ import annotations

import shutil
import uuid
from pathlib import Path

from fastapi import FastAPI, File, UploadFile, Form, HTTPException, BackgroundTasks
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import tempfile
import openpyxl

from pipeline.config import OUTPUT_DIR, UPLOAD_DIR
from pipeline.orchestrator import run_pipeline

app = FastAPI(title="AMS Data Pipeline API")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/api/health")
def health():
    return {"status": "ready"}


@app.post("/api/process")
async def process_files(
    files: list[UploadFile] = File(...),
    inspformnum_start: str = Form("115055")
):
    job_id = uuid.uuid4().hex[:12]
    job_upload = UPLOAD_DIR / job_id
    job_output = OUTPUT_DIR / job_id
    job_upload.mkdir(parents=True, exist_ok=True)
    job_output.mkdir(parents=True, exist_ok=True)

    saved: list[Path] = []
    for uf in files:
        dest = job_upload / uf.filename
        with dest.open("wb") as f:
            shutil.copyfileobj(uf.file, f)
        saved.append(dest)

    result = run_pipeline(
        input_files=saved,
        output_dir=job_output,
        defaults_override={"INSPFORMNUM_START": inspformnum_start}
    )

    if not result.success:
        return {
            "success": False,
            "error": result.error,
            "logs": result.logs,
        }

    artifacts = []
    for name in ("MxLoader_Output.xlsx", "Macro_Output.xlsx", "Validation_Report.json", "Processing_Log.txt"):
        path = job_output / name
        if path.exists():
            artifacts.append({"name": name, "url": f"/api/download/{job_id}/{name}"})

    return {
        "success": True,
        "jobId": job_id,
        "logs": result.logs,
        "artifacts": artifacts,
        "stats": result.validation_report,
        "ai_insights": result.ai_insights,
    }


@app.get("/api/download/{job_id}/{filename}")
def download(job_id: str, filename: str):
    path = OUTPUT_DIR / job_id / filename
    if not path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(path, filename=filename)


@app.get("/api/preview/{job_id}/{filename}")
def preview_excel(job_id: str, filename: str, sheet: str | None = None, limit: int = 0):
    path = OUTPUT_DIR / job_id / filename
    if not path.exists() or not path.suffix.endswith(".xlsx"):
        raise HTTPException(status_code=404, detail="File not found or not excel")

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheets = wb.sheetnames
        target_sheet = sheet if sheet in sheets else sheets[0]
        ws = wb[target_sheet]

        data = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if limit > 0 and i >= limit:
                break
            data.append(list(row))
            
        wb.close()
        
        return {
            "success": True,
            "filename": filename,
            "sheets": sheets,
            "current_sheet": target_sheet,
            "data": data,
            "limit": limit
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


def cleanup_job(job_id: str, temp_dir: Path):
    job_upload = UPLOAD_DIR / job_id
    job_output = OUTPUT_DIR / job_id
    if job_upload.exists():
        shutil.rmtree(job_upload, ignore_errors=True)
    if job_output.exists():
        shutil.rmtree(job_output, ignore_errors=True)
    if temp_dir.exists():
        shutil.rmtree(temp_dir, ignore_errors=True)


@app.get("/api/export/{job_id}")
def export_zip(job_id: str, background_tasks: BackgroundTasks):
    job_upload = UPLOAD_DIR / job_id
    job_output = OUTPUT_DIR / job_id
    
    if not job_upload.exists() and not job_output.exists():
        raise HTTPException(status_code=404, detail="Job not found")
        
    temp_dir = Path(tempfile.mkdtemp())
    zip_path = temp_dir / f"Export_{job_id}"
    
    export_folder = temp_dir / "export"
    input_folder = export_folder / "input"
    output_folder = export_folder / "output"
    
    input_folder.mkdir(parents=True)
    output_folder.mkdir(parents=True)
    
    if job_upload.exists():
        for f in job_upload.iterdir():
            if f.is_file():
                shutil.copy2(f, input_folder / f.name)
                
    if job_output.exists():
        for f in job_output.iterdir():
            if f.is_file():
                shutil.copy2(f, output_folder / f.name)
                
    shutil.make_archive(str(zip_path), 'zip', export_folder)
    
    background_tasks.add_task(cleanup_job, job_id, temp_dir)
    
    return FileResponse(
        str(zip_path) + ".zip",
        filename=f"Export_{job_id}.zip",
        media_type="application/zip"
    )
