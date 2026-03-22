from fastapi import FastAPI, UploadFile, File, BackgroundTasks, HTTPException
from fastapi.responses import JSONResponse, FileResponse
from uuid import uuid4
from pathlib import Path
import shutil
from typing import List, Optional

from app.tasks import run_check
from app.storage import create_task_dirs, BASE_TASKS_DIR
from fastapi import FastAPI

import app.bootstrap

app = FastAPI(title="Report Checker")

@app.post("/upload", status_code=202)
async def upload_documents(
    background_tasks: BackgroundTasks,
    methodologies: List[UploadFile] = File(...),   # можно загрузить несколько методичек
    report: UploadFile = File(...),               # ожидаем .xlsx
    attachments: Optional[List[UploadFile]] = File(...)  # доп. файлы
):
    # 1) простой валидационный чек типа
    if not report.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="Report must be an Excel file (.xlsx/.xls)")
    
    for methodology in methodologies:
        if not methodology.filename.lower().endswith((".docx", ".doc")):
            raise HTTPException(status_code=400, detail="Methodologies must be a Word file (.docx/.doc)")
    
    for attachment in attachments:
        if not attachment.filename.lower().endswith((".docx", ".doc", ".xlsx", ".xls")):
            raise HTTPException(status_code=400, detail="Attachments must be a Word file (.docx/.doc) or an Excel file (.xlsx/.xls)")

    task_id = str(uuid4())

    task_dir = create_task_dirs(task_id)

    # 2) сохраняем методички (несколько)
    methods_dir = task_dir / "methodologies"
    methods_dir.mkdir(exist_ok=True)
    saved_methods = []
    for ufile in methodologies:
        dest = methods_dir / ufile.filename
        with open(dest, "wb") as f:
            shutil.copyfileobj(ufile.file, f)
        saved_methods.append(dest)

    # 3) сохраняем отчет
    report_path = task_dir / "report.xlsx"
    with open(report_path, "wb") as f:
        shutil.copyfileobj(report.file, f)

    # 4) сохраняем приложения (опционально)
    attach_dir = task_dir / "attachments"
    attach_dir.mkdir(exist_ok=True)
    for ufile in attachments:
        dest = attach_dir / ufile.filename
        with open(dest, "wb") as f:
            shutil.copyfileobj(ufile.file, f)


    # 5) запускаем фоновую обработку (не блокирует)
    background_tasks.add_task(run_check, task_id)

    return JSONResponse({"task_id": task_id, "message": "Task created"}, status_code=202)


@app.get("/status/{task_id}")
def get_status(task_id: str):
    task_dir = BASE_TASKS_DIR / task_id
    if not task_dir.exists():
        return {"status": "not_found"}
    if (task_dir / "done.txt").exists():
        return {"status": "finished"}
    # можно вернуть прогресс, если хочешь — см. tasks.py
    return {"status": "processing"}



@app.get("/result/{task_id}")
def get_result(task_id: str):
    task_dir = BASE_TASKS_DIR / task_id
    if not task_dir.exists():
        raise HTTPException(status_code=404, detail="task not found")

    results_dir = task_dir / "results"
    if not results_dir.exists():
        return {"status": "not_ready", "files": []}

    files = list(results_dir.glob("*.xlsx"))
    if not files:
        return {"status": "not_ready", "files": []}

    return {"status": "ready", "files": files}


@app.get("/download/{task_id}/{filename}")
def download_file(task_id: str, filename: str):
    task_dir = BASE_TASKS_DIR / task_id
    if not task_dir.exists():
        raise HTTPException(status_code=404, detail="task not found")

    results_dir = task_dir / "results"
    if not results_dir.exists():
        raise HTTPException(status_code=404, detail="results not ready")

    file_path = results_dir / filename

    # защита от ../../ атак
    if not file_path.resolve().is_file() or results_dir.resolve() not in file_path.resolve().parents:
        raise HTTPException(status_code=404, detail="file not found")

    return FileResponse(
        path=file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
