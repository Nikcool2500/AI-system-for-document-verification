from pathlib import Path

BASE = Path("data")
BASE_TASKS_DIR = BASE / "tasks"

def create_task_dirs(task_id: str) -> Path:
    task_dir = BASE_TASKS_DIR / task_id
    task_dir.mkdir(parents=True, exist_ok=True)
    (task_dir / "methodologies").mkdir(exist_ok=True)
    (task_dir / "attachments").mkdir(exist_ok=True)
    (task_dir / "results").mkdir(exist_ok=True)
    return task_dir
