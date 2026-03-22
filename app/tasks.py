from pathlib import Path
from app.pipeline import check_report
from app.storage import BASE_TASKS_DIR
import traceback
import json

def run_check(task_id: str):
    task_dir = BASE_TASKS_DIR / task_id
    methods_dir = task_dir / "methodologies"
    report_path = task_dir / "report.xlsx"
    attachments_dir = task_dir / "attachments"
    output_dir = task_dir / "results"

    try:
        # method_files = [p for p in methods_dir.iterdir() if p.is_file()]
        # вызываем главный пайплайн: он должен принимать список методичек, путь к xlsx отчету и папку приложений
        out = check_report(
            method_paths=methods_dir,
            report_path=report_path,
            attachments_dir=attachments_dir,
            output_dir=output_dir,
            task_id=task_id
        )
        # (task_dir / "done.txt").write_text("done")
        (task_dir / "done.txt").write_text(json.dumps(out, ensure_ascii=False, indent=4), encoding="utf-8")
    except Exception as e:
        # записать логи ошибки, чтобы можно было посмотреть
        (task_dir / "error.txt").write_text(
            traceback.format_exc(), 
            encoding='utf-8'
        )
