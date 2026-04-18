from __future__ import annotations

import json
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from threading import Lock
from typing import Any, Generator

_LOCK = Lock()
_DB_PATH: Path | None = None

_DEFAULT_DB_PATH = Path(__file__).resolve().parents[2] / "outputs" / "onlytest.db"


def init_db(path: Path | None = None) -> None:
    global _DB_PATH
    _DB_PATH = path or _DEFAULT_DB_PATH
    _DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with _conn() as c:
        c.executescript("""
            CREATE TABLE IF NOT EXISTS jobs (
                job_id       TEXT PRIMARY KEY,
                job_type     TEXT    NOT NULL DEFAULT 'run',
                status       TEXT    NOT NULL DEFAULT 'queued',
                processed    INTEGER NOT NULL DEFAULT 0,
                total        INTEGER NOT NULL DEFAULT 0,
                message      TEXT    NOT NULL DEFAULT '',
                error        TEXT    NOT NULL DEFAULT '',
                output_path  TEXT    NOT NULL DEFAULT '',
                chatbot_url  TEXT    NOT NULL DEFAULT '',
                agent_id     TEXT    NOT NULL DEFAULT '',
                tester       TEXT    NOT NULL DEFAULT '',
                batch_size   INTEGER NOT NULL DEFAULT 20,
                question_column TEXT NOT NULL DEFAULT 'question',
                resume_from_partial INTEGER NOT NULL DEFAULT 0,
                created_at   TEXT    NOT NULL DEFAULT '',
                updated_at   TEXT    NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS job_rows (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                job_id          TEXT    NOT NULL,
                excel_row       INTEGER NOT NULL,
                stt             INTEGER NOT NULL DEFAULT 0,
                question        TEXT    NOT NULL DEFAULT '',
                expected_answer TEXT    NOT NULL DEFAULT '',
                actual_output   TEXT    NOT NULL DEFAULT '',
                accuracy        TEXT    NOT NULL DEFAULT '',
                actual_result   TEXT    NOT NULL DEFAULT '',
                processing_time TEXT    NOT NULL DEFAULT '',
                note            TEXT    NOT NULL DEFAULT '',
                data_type       TEXT    NOT NULL DEFAULT '',
                updated_at      TEXT    NOT NULL DEFAULT '',
                UNIQUE(job_id, excel_row)
            );
            CREATE INDEX IF NOT EXISTS idx_jr_job ON job_rows(job_id);
        """)
    _migrate_json_states()


@contextmanager
def _conn() -> Generator[sqlite3.Connection, None, None]:
    assert _DB_PATH is not None, "DB not initialized — call init_db() first"
    conn = sqlite3.connect(str(_DB_PATH), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def _now() -> str:
    return datetime.utcnow().isoformat(timespec="seconds") + "Z"


def upsert_job(job_id: str, **kw: Any) -> None:
    kw["updated_at"] = _now()
    kw.setdefault("created_at", kw["updated_at"])
    cols = list(kw.keys())
    vals = [kw[c] for c in cols]
    sql = (
        f"INSERT INTO jobs (job_id,{','.join(cols)}) VALUES (?{',?' * len(cols)}) "
        f"ON CONFLICT(job_id) DO UPDATE SET {','.join(f'{c}=excluded.{c}' for c in cols)}"
    )
    with _LOCK, _conn() as c:
        c.execute(sql, [job_id] + vals)


def update_job(job_id: str, **kw: Any) -> None:
    kw["updated_at"] = _now()
    sql = f"UPDATE jobs SET {','.join(f'{k}=?' for k in kw)} WHERE job_id=?"
    with _LOCK, _conn() as c:
        c.execute(sql, [*kw.values(), job_id])


def get_job(job_id: str) -> dict[str, Any] | None:
    with _conn() as c:
        row = c.execute("SELECT * FROM jobs WHERE job_id=?", [job_id]).fetchone()
    return dict(row) if row else None


def list_jobs(limit: int = 50) -> list[dict[str, Any]]:
    with _conn() as c:
        rows = c.execute(
            "SELECT * FROM jobs ORDER BY created_at DESC LIMIT ?", [limit]
        ).fetchall()
    return [dict(r) for r in rows]


def upsert_row(job_id: str, excel_row: int, **kw: Any) -> None:
    kw["updated_at"] = _now()
    cols = list(kw.keys())
    vals = [kw[c] for c in cols]
    sql = (
        f"INSERT INTO job_rows (job_id,excel_row,{','.join(cols)}) VALUES (?,?{',?' * len(cols)}) "
        f"ON CONFLICT(job_id,excel_row) DO UPDATE SET {','.join(f'{c}=excluded.{c}' for c in cols)}"
    )
    with _LOCK, _conn() as c:
        c.execute(sql, [job_id, excel_row] + vals)


def update_row_review(job_id: str, excel_row: int, accuracy: str, actual_result: str, note: str) -> None:
    now = _now()
    with _LOCK, _conn() as c:
        c.execute(
            "UPDATE job_rows SET accuracy=?,actual_result=?,note=?,updated_at=? WHERE job_id=? AND excel_row=?",
            [accuracy, actual_result, note, now, job_id, excel_row],
        )


def get_rows(job_id: str) -> list[dict[str, Any]]:
    with _conn() as c:
        rows = c.execute(
            "SELECT * FROM job_rows WHERE job_id=? ORDER BY excel_row", [job_id]
        ).fetchall()
    return [dict(r) for r in rows]


def compute_stats(job_id: str) -> dict[str, Any]:
    from onlytest.services.excel_runner import ACCURACY_OPTIONS, ACTUAL_RESULT_OPTIONS

    rows = get_rows(job_id)
    total = len(rows)
    accuracy_dist: dict[str, int] = {opt: 0 for opt in ACCURACY_OPTIONS}
    result_dist: dict[str, int] = {opt: 0 for opt in ACTUAL_RESULT_OPTIONS}
    for r in rows:
        acc = r.get("accuracy", "")
        if acc in accuracy_dist:
            accuracy_dist[acc] += 1
        res = r.get("actual_result", "")
        if res in result_dist:
            result_dist[res] += 1
    passed = result_dist.get("Pass", 0)
    failed = result_dist.get("Fail", 0)
    pass_rate = round(passed / total * 100, 1) if total > 0 else 0.0
    return {
        "total": total,
        "accuracy": accuracy_dist,
        "actual_result": result_dist,
        "passed": passed,
        "failed": failed,
        "pass_rate": pass_rate,
    }


def _migrate_json_states() -> None:
    if _DB_PATH is None:
        return
    json_dir = _DB_PATH.parent / "job_states"
    if not json_dir.exists():
        return
    for json_file in json_dir.glob("*.json"):
        try:
            data = json.loads(json_file.read_text(encoding="utf-8"))
            job_id = str(data.get("job_id", json_file.stem)).strip()
            if not job_id:
                continue
            if get_job(job_id):
                continue
            upsert_job(
                job_id,
                job_type="run",
                status=str(data.get("status", "done")),
                processed=int(data.get("processed", 0)),
                total=int(data.get("total", 0)),
                message=str(data.get("message", "")),
                error=str(data.get("error", "")),
                output_path=str(data.get("output_path", "")),
            )
        except Exception:
            pass
