"""
jobstore.py — Disk persistence for TIAB screening jobs.

Every job is written to disk as it runs, so a server restart (redeploy, crash)
does not lose progress: on startup jobs are reloaded and unfinished ones resume
from the first record without a result.

Layout under DATA_DIR (default <repo>/data; on Railway point DATA_DIR at a
mounted volume, otherwise the container filesystem is wiped on redeploy):

  jobs/<job_id>/job.json       config + status — NEVER the API key
  jobs/<job_id>/records.json   input records (title/abstract/id)
  jobs/<job_id>/results.jsonl  one finished record per line, append-only
"""
import json
import os
import shutil
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

DATA_DIR = Path(os.getenv("DATA_DIR") or Path(__file__).resolve().parent.parent / "data")
JOBS_DIR = DATA_DIR / "jobs"

# In-memory-only fields: secrets, bulky data and runtime state.
_TRANSIENT_FIELDS = {"api_key", "records", "results", "concurrency_stats", "_active"}

_write_lock = threading.Lock()


def _job_dir(job_id: str) -> Path:
    return JOBS_DIR / job_id


def _atomic_write_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


def save_meta(job_id: str, job: Dict[str, Any]) -> None:
    meta = {k: v for k, v in job.items() if k not in _TRANSIENT_FIELDS}
    meta["id"] = job_id
    try:
        with _write_lock:
            _atomic_write_json(_job_dir(job_id) / "job.json", meta)
    except Exception as e:  # persistence must never kill a running job
        print(f"[jobstore] could not save job {job_id}: {e}")


def save_records(job_id: str, records: List[Dict[str, Any]]) -> None:
    _atomic_write_json(_job_dir(job_id) / "records.json", records)


def load_records(job_id: str) -> List[Dict[str, Any]]:
    p = _job_dir(job_id) / "records.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else []


def append_result(job_id: str, entry: Dict[str, Any]) -> None:
    try:
        with open(_job_dir(job_id) / "results.jsonl", "a", encoding="utf-8") as fh:
            fh.write(json.dumps(entry, ensure_ascii=False) + "\n")
            fh.flush()
    except Exception as e:
        print(f"[jobstore] could not append result for job {job_id}: {e}")


def load_results(job_id: str) -> List[Dict[str, Any]]:
    p = _job_dir(job_id) / "results.jsonl"
    out: List[Dict[str, Any]] = []
    if not p.exists():
        return out
    with open(p, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                out.append(json.loads(line))
            except Exception:
                pass  # partial last line from a crash mid-write
    return out


def count_results(job_id: str) -> int:
    p = _job_dir(job_id) / "results.jsonl"
    if not p.exists():
        return 0
    with open(p, encoding="utf-8") as fh:
        return sum(1 for line in fh if line.strip())


def delete_job(job_id: str) -> None:
    shutil.rmtree(_job_dir(job_id), ignore_errors=True)


def load_all_meta() -> Dict[str, Dict[str, Any]]:
    """Read every job.json on disk (records/results stay on disk until needed)."""
    jobs: Dict[str, Dict[str, Any]] = {}
    if not JOBS_DIR.exists():
        return jobs
    for d in JOBS_DIR.iterdir():
        p = d / "job.json"
        if not p.is_file():
            continue
        try:
            meta = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            continue
        job_id = meta.pop("id", d.name)
        meta["processed"] = count_results(job_id)
        jobs[job_id] = meta
    return jobs


def now() -> float:
    return time.time()
