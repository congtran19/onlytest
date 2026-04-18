from __future__ import annotations

import asyncio
import html
import json
import logging
import re
import shutil
import tempfile
import uuid
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path
from threading import Lock
from typing import Any
from urllib.parse import quote

import pandas as pd
from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from openpyxl import load_workbook
from pydantic import BaseModel

from onlytest.services import db as _db
from onlytest.services.excel_runner import (
    ACCURACY_OPTIONS,
    ACTUAL_RESULT_OPTIONS,
    run_questions_from_file,
)

# ---------------------------------------------------------------------------
# App lifecycle
# ---------------------------------------------------------------------------

@asynccontextmanager
async def lifespan(app: FastAPI):
    _db.init_db()
    yield


app = FastAPI(title="Chat Test API", version="3.0.0", lifespan=lifespan)

JOBS: dict[str, dict[str, Any]] = {}
JOBS_LOCK = Lock()
BASE_DIR = Path(__file__).resolve().parents[2]
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

class _SuppressStatusFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        try:
            msg = record.getMessage()
        except Exception:
            return True
        return "GET /api/status/" not in msg


logging.getLogger("uvicorn.access").addFilter(_SuppressStatusFilter())

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _safe_remove(path: Path) -> None:
    try:
        if path.is_file():
            path.unlink(missing_ok=True)
        elif path.is_dir():
            shutil.rmtree(path, ignore_errors=True)
    except Exception:
        pass


def _find_output_by_job_id(job_id: str) -> Path | None:
    p = OUTPUT_DIR / f"chat_test_result_{job_id}.xlsx"
    return p if p.exists() else None


def _now_iso() -> str:
    return datetime.utcnow().isoformat(timespec="seconds") + "Z"


def _safe_int(v: Any, default: int = 0) -> int:
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _normalize_checkbox(v: str | bool | None) -> bool:
    if isinstance(v, bool):
        return v
    if v is None:
        return False
    return str(v).strip().lower() in {"1", "true", "on", "yes"}


def _resolve_job_runtime(job_id: str) -> dict[str, Any] | None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job:
            return {
                "job_id": job_id,
                "status": job.get("status", ""),
                "message": job.get("message", ""),
                "processed": _safe_int(job.get("processed", 0)),
                "total": _safe_int(job.get("total", 0)),
                "error": job.get("error", ""),
                "updated_at": _now_iso(),
            }

    db_job = _db.get_job(job_id)
    if db_job:
        status = db_job.get("status", "")
        if status in {"queued", "running"}:
            db_job["status"] = "interrupted"
            _db.update_job(job_id, status="interrupted",
                           message="Job bị gián đoạn. Có thể resume.")
        return db_job

    output_path = _find_output_by_job_id(job_id)
    if output_path and output_path.exists():
        return {
            "job_id": job_id,
            "status": "done",
            "message": "Job đã xong từ phiên trước.",
            "processed": 0,
            "total": 0,
            "error": "",
            "output_path": str(output_path),
        }
    return None


def _get_output_path_for_job(job_id: str) -> Path | None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job:
            p = Path(job["output_path"])
            if p.exists():
                return p
    db_job = _db.get_job(job_id)
    if db_job:
        op = db_job.get("output_path", "").strip()
        if op:
            p = Path(op)
            if p.exists():
                return p
    return _find_output_by_job_id(job_id)


def _to_asset_src(raw: str) -> str:
    src = (raw or "").strip()
    if src.startswith(("http://", "https://", "/assets/")):
        return src
    return "/assets/" + quote(src, safe="/._-")


def _render_answer_html(text: str) -> str:
    if text is None:
        return ""
    escaped = html.escape(str(text))
    escaped = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)").sub(
        lambda m: (
            f'<img src="{_to_asset_src(html.unescape(m.group(2)))}" '
            f'alt="{html.escape(html.unescape(m.group(1)))}" '
            'style="max-width:min(420px,100%);max-height:300px;object-fit:contain;'
            'border-radius:10px;border:1px solid #dfe7f2;margin:8px 0;display:block;" />'
        ),
        escaped,
    )
    escaped = re.compile(
        r"(?m)^(https?://[^\s<>\"]+\.(?:png|jpg|jpeg|gif|webp|bmp|svg)(?:\?[^\s<>\"]*)?)$"
    ).sub(
        lambda m: (
            f'<img src="{html.unescape(m.group(1))}" alt="image" '
            'style="max-width:min(420px,100%);max-height:300px;object-fit:contain;'
            'border-radius:10px;border:1px solid #dfe7f2;margin:8px 0;display:block;" />'
        ),
        escaped,
    )
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
    escaped = escaped.replace("\n", "<br/>")
    return escaped


def _rows_from_db(job_id: str) -> list[dict[str, Any]]:
    raw = _db.get_rows(job_id)
    result = []
    for r in raw:
        result.append({
            "excel_row": r["excel_row"],
            "stt": r["stt"],
            "question": r.get("question", ""),
            "expected_answer": r.get("expected_answer", ""),
            "answer_html": _render_answer_html(r.get("actual_output", "")),
            "actual_result": r.get("actual_result", ""),
            "accuracy": r.get("accuracy", ""),
            "note": r.get("note", ""),
        })
    return result


def _rows_from_excel(output_path: Path) -> list[dict[str, Any]]:
    df = pd.read_excel(output_path)
    if "Câu hỏi" not in df.columns or "Kết quả đầu ra thực tế (API)" not in df.columns:
        return []

    def _cell(v: Any) -> str:
        return "" if pd.isna(v) else str(v).strip()

    rows = []
    for idx, row in df.iterrows():
        q = _cell(row.get("Câu hỏi", ""))
        a = _cell(row.get("Kết quả đầu ra thực tế (API)", ""))
        if not q and not a:
            continue
        raw_stt = row.get("STT", idx + 1)
        stt = idx + 1 if pd.isna(raw_stt) else raw_stt
        rows.append({
            "excel_row": int(idx) + 2,
            "stt": stt,
            "question": q,
            "expected_answer": _cell(row.get("Câu trả lời chuẩn", "")),
            "answer_html": _render_answer_html(a),
            "actual_result": _cell(row.get("Kết quả thực tế", "")),
            "accuracy": _cell(row.get("Độ chính xác", "")),
            "note": _cell(row.get("Ghi chú câu trả lời thực tế", "")),
        })
    return rows


# ---------------------------------------------------------------------------
# Job execution
# ---------------------------------------------------------------------------

def _make_row_callback(job_id: str):
    counter = {"excel_row": 1}  # starts at 2 (row 1 = header), incremented below

    def callback(row_dict: dict) -> None:
        counter["excel_row"] += 1
        _db.upsert_row(
            job_id=job_id,
            excel_row=counter["excel_row"],
            stt=_safe_int(row_dict.get("STT", counter["excel_row"] - 1)),
            question=str(row_dict.get("Câu hỏi", "")),
            expected_answer=str(row_dict.get("Câu trả lời chuẩn", "")),
            actual_output=str(row_dict.get("Kết quả đầu ra thực tế (API)", "")),
            accuracy=str(row_dict.get("Độ chính xác", "")),
            actual_result=str(row_dict.get("Kết quả thực tế", "")),
            processing_time=str(row_dict.get("Thời gian xử lý", "")),
            note=str(row_dict.get("Ghi chú câu trả lời thực tế", "")),
            data_type=str(row_dict.get("Loại dữ liệu", "")),
        )

    return callback


async def _execute_job(job_id: str) -> None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
    if not job:
        return

    temp_dir: Path = job["temp_dir"]
    input_path: Path = job["input_path"]
    output_path: Path = job["output_path"]

    def _progress(processed: int, total: int) -> None:
        with JOBS_LOCK:
            current = JOBS.get(job_id)
            if not current:
                return
            current["processed"] = processed
            current["total"] = total
            current["message"] = f"Đang xử lý câu {processed}/{total}"
        _db.update_job(job_id, status="running", processed=processed, total=total,
                       message=f"Đang xử lý câu {processed}/{total}")

    try:
        with JOBS_LOCK:
            JOBS[job_id]["status"] = "running"
            JOBS[job_id]["message"] = "Đang đọc file input..."
        _db.update_job(job_id, status="running", message="Đang đọc file input...")

        row_cb = _make_row_callback(job_id)

        await asyncio.to_thread(
            run_questions_from_file,
            input_path=str(input_path),
            question_column=job["question_column"],
            expected_answer_column=job["expected_answer_column"],
            input_sheet_name=job["input_sheet_name"],
            output_excel_path=str(output_path),
            data_type=job["data_type"],
            tester=job["tester"],
            accuracy_default=job["accuracy_default"],
            append=False,
            resume_from_partial=job["resume_from_partial"],
            batch_size=job["batch_size"],
            save_progress_each_batch=job["save_progress_each_batch"],
            save_progress_each_question=True,
            progress_callback=_progress,
            base_url=job.get("chatbot_url") or None,
            agent_id=job.get("agent_id") or None,
            row_callback=row_cb,
        )

        msg = "Không có dữ liệu hợp lệ."
        with JOBS_LOCK:
            current = JOBS.get(job_id)
            if current:
                total = current.get("total", 0)
                processed = current.get("processed", 0)
                msg = "Không có dữ liệu hợp lệ." if total == 0 else f"Hoàn tất {processed}/{total} câu"
                current["status"] = "done"
                current["message"] = msg
        _db.update_job(job_id, status="done", message=msg, output_path=str(output_path))
    except Exception as exc:
        with JOBS_LOCK:
            current = JOBS.get(job_id)
            if current:
                current["status"] = "error"
                current["error"] = str(exc)
                current["message"] = "Job thất bại"
        _db.update_job(job_id, status="error", error=str(exc), message="Job thất bại")
        _safe_remove(temp_dir)


# ---------------------------------------------------------------------------
# API models
# ---------------------------------------------------------------------------

class ReviewUpdate(BaseModel):
    actual_result: str | None = None
    accuracy: str | None = None
    note: str | None = None


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.get("/", response_class=HTMLResponse)
def index() -> str:
    logo_file = BASE_DIR / "logo.jpg"
    try:
        lv = str(int(logo_file.stat().st_mtime))
    except OSError:
        lv = str(int(datetime.utcnow().timestamp()))
    logo_src = f"/assets/logo.jpg?v={lv}"

    workmark_src = ""
    for wn in ("logo_workmark.png", "workmark.png", "wordmark.png", "logo_wordmark.png", "logo_text.png"):
        wf = BASE_DIR / wn
        if not wf.exists():
            continue
        try:
            wv = str(int(wf.stat().st_mtime))
        except OSError:
            wv = str(int(datetime.utcnow().timestamp()))
        workmark_src = f"/assets/{wn}?v={wv}"
        break

    right_icon_html = (
        '<div style="padding:6px;background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.28);border-radius:12px;">'
        f'<img src="{workmark_src}" alt="OnlyTest Workmark" '
        'style="height:70px;max-width:min(320px,46vw);object-fit:contain;display:block;border-radius:8px;" /></div>'
    ) if workmark_src else ""

    page = r"""<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <title>OnlyTest - Chat Test Platform</title>
  <style>
    :root{--bg:#f6f8fb;--card:#fff;--ink:#13233a;--muted:#5d6b7b;--brand:#1368ce;--brand2:#00a7b7;--ok:#1d9f5a;--err:#ce2f49;--line:#e4e8ef;}
    *{box-sizing:border-box;}
    body{margin:0;font-family:"Segoe UI","Helvetica Neue",sans-serif;color:var(--ink);background:radial-gradient(circle at 10% 10%,#e7f2ff,transparent 45%),radial-gradient(circle at 90% 0%,#dcfffa,transparent 35%),var(--bg);}
    .wrap{max-width:1100px;margin:20px auto;padding:0 14px;}
    .hero{background:linear-gradient(120deg,#0f4da0,#0d8db6);color:#fff;border-radius:18px;padding:18px 22px;box-shadow:0 10px 24px rgba(17,59,115,.25);margin-bottom:14px;}
    .hero h1{margin:0 0 4px;font-size:24px;}
    .hero p{margin:0;opacity:.95;font-size:14px;}
    /* Tabs */
    .tab-bar{display:flex;gap:4px;border-bottom:2px solid var(--line);margin-bottom:0;}
    .tab-btn{background:none;border:1px solid transparent;border-bottom:none;border-radius:10px 10px 0 0;padding:10px 20px;font-size:14px;font-weight:600;color:var(--muted);cursor:pointer;transition:all .15s;}
    .tab-btn:hover{background:#f0f5ff;color:var(--brand);}
    .tab-btn.active{background:#fff;color:var(--brand);border-color:var(--line);border-bottom-color:#fff;margin-bottom:-2px;}
    .panel{background:var(--card);border:1px solid var(--line);border-radius:0 16px 16px 16px;padding:16px;box-shadow:0 6px 20px rgba(24,40,72,.06);}
    .tab-panel{display:none;}.tab-panel.active{display:block;}
    /* Forms */
    .form-shell{display:grid;gap:10px;}
    .form-block{border:1px solid #e7ecf4;border-radius:12px;padding:10px;background:#fafcff;}
    .block-title{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:#4f6381;font-weight:700;margin-bottom:8px;}
    .grid2{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;}
    .grid3{display:grid;grid-template-columns:repeat(3,minmax(180px,1fr));gap:10px;}
    label{display:grid;gap:4px;font-size:12px;color:var(--muted);}
    input,select,textarea{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:8px;font-size:13px;color:var(--ink);background:#fff;font-family:inherit;}
    input[type="file"]{padding:6px;}
    input:focus,select:focus,textarea:focus{border-color:#80b7ff;box-shadow:0 0 0 3px rgba(19,104,206,.15);outline:none;}
    .row{margin-top:4px;display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
    .btn{border:0;border-radius:10px;padding:9px 14px;font-size:14px;color:#fff;background:linear-gradient(120deg,var(--brand),var(--brand2));cursor:pointer;white-space:nowrap;}
    .btn.ghost{color:#234;background:#e8eef7;}
    .btn.ok{background:var(--ok);}
    .btn.sm{padding:6px 10px;font-size:12px;}
    .btn:disabled{opacity:.45;cursor:not-allowed;}
    /* Badges */
    .badge{display:inline-block;padding:4px 10px;border-radius:999px;font-size:12px;font-weight:600;}
    .badge.running{background:#fff5da;color:#9a6700;}
    .badge.done{background:#ddf7e7;color:#116b37;}
    .badge.interrupted{background:#ffe7cc;color:#9a4e00;}
    .badge.error{background:#ffe4ea;color:#971b35;}
    .badge.reload{background:#e8f0ff;color:#1368ce;}
    /* Progress */
    .track{margin-top:8px;width:100%;height:14px;border-radius:999px;background:#edf1f7;overflow:hidden;}
    .bar{height:100%;width:0%;background:linear-gradient(120deg,#15a1df,#14bf99);transition:width .25s ease;}
    /* Status section */
    .status-section{margin-top:14px;}
    .line-text{margin-top:6px;color:var(--muted);font-size:13px;}
    .err-text{margin-top:8px;color:var(--err);font-size:13px;white-space:pre-wrap;}
    /* Download */
    .dl-row{margin-top:12px;display:flex;gap:8px;flex-wrap:wrap;align-items:center;}
    .dl-btn{color:#fff;background:var(--ok);text-decoration:none;padding:9px 13px;border-radius:10px;display:inline-block;font-size:14px;}
    .dl-btn.view-btn{background:#1368ce;}
    .dl-btn.disabled{background:#a8b5c6;pointer-events:none;cursor:not-allowed;}
    /* Review cards */
    .card{margin-top:10px;background:#fff;border:1px solid #dde6f0;border-radius:12px;}
    .card.pending{border-left:6px solid #f59e0b;background:#fffaf2;}
    .card.saved{border-left:6px solid #16a34a;background:#f3fff8;}
    .card>summary{list-style:none;cursor:pointer;padding:10px 12px;display:flex;align-items:center;gap:8px;}
    .card>summary::-webkit-details-marker{display:none;}
    .caret{width:9px;height:9px;border-right:2px solid #4c5f79;border-bottom:2px solid #4c5f79;transform:rotate(-45deg);transition:transform .2s;flex-shrink:0;}
    details[open]>.card>summary .caret,details.card[open]>summary .caret{transform:rotate(45deg);}
    .card-q{margin:0;font-size:14px;font-weight:600;flex:1;color:#112640;}
    .card-content{border-top:1px solid #e3e9f3;padding:10px 12px 12px;}
    .clabel{margin:0 0 4px;font-size:11px;color:#5d6b7b;font-weight:600;text-transform:uppercase;}
    .answer{line-height:1.55;font-size:13px;}
    .answer strong{color:#0e3f7f;}
    .rev-grid{display:grid;grid-template-columns:repeat(2,minmax(140px,1fr));gap:8px;margin-top:10px;}
    .rev-grid label{font-size:12px;color:#5d6b7b;display:grid;gap:3px;}
    .rev-grid select{padding:7px;border:1px solid #d3dceb;border-radius:8px;}
    .note-wrap{margin-top:8px;}
    .note-wrap label{font-size:12px;color:#5d6b7b;display:grid;gap:3px;}
    .note-wrap textarea{min-height:70px;resize:vertical;padding:7px;border:1px solid #d3dceb;border-radius:8px;font-size:13px;}
    .save-btn{margin-top:8px;padding:7px 12px;border:0;border-radius:8px;background:#1368ce;color:#fff;cursor:pointer;font-size:13px;}
    .save-btn:disabled{opacity:.5;cursor:not-allowed;}
    .saved-txt{margin-left:8px;font-size:12px;color:#1d9f5a;}
    .state-badge{font-size:11px;padding:2px 8px;border-radius:999px;}
    .state-badge.pending{background:#fff1d6;color:#9a6700;}
    .state-badge.saved{background:#d9f7e5;color:#116b37;}
    /* Stats */
    .stats-panel{margin-top:12px;padding:14px;background:#f8fbff;border:1px solid #dde6f0;border-radius:12px;display:none;}
    .stats-panel.visible{display:block;}
    .stats-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:12px;}
    .stat-card{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px;text-align:center;}
    .stat-val{font-size:22px;font-weight:700;color:var(--brand);}
    .stat-lbl{font-size:11px;color:var(--muted);margin-top:2px;}
    .stats-table{width:100%;border-collapse:collapse;font-size:13px;}
    .stats-table th{background:#1f4e78;color:#fff;padding:7px 10px;text-align:left;}
    .stats-table td{padding:6px 10px;border-bottom:1px solid #edf1f7;}
    .bar-row{display:flex;align-items:center;gap:8px;}
    .mini-bar{height:10px;border-radius:4px;background:#1368ce;min-width:2px;transition:width .3s;}
    /* Recent jobs */
    .jobs-table{width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;}
    .jobs-table th{background:#edf1f7;padding:6px 10px;text-align:left;font-size:12px;color:#4f6381;}
    .jobs-table td{padding:6px 10px;border-bottom:1px solid #edf1f7;}
    .jobs-table tr:hover td{background:#f5f8ff;cursor:pointer;}
    .hint{font-size:12px;color:var(--muted);margin:0 0 6px;}
    /* Reload paste */
    .paste-area{width:100%;min-height:100px;font-size:13px;font-family:monospace;padding:8px;border:1px solid var(--line);border-radius:8px;resize:vertical;}
    .preview-box{margin-top:10px;padding:12px;border:1px solid var(--line);border-radius:10px;min-height:60px;background:#fff;font-size:14px;line-height:1.55;display:none;}
    /* Toolbar */
    .toolbar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px;}
    .pill{font-size:12px;padding:4px 8px;border-radius:999px;background:#e8eef7;color:#39506d;}
    .empty-msg{margin-top:12px;color:var(--muted);font-size:14px;}
    .sep{border:none;border-top:1px solid var(--line);margin:12px 0;}
    @media(max-width:700px){.grid3,.grid2{grid-template-columns:1fr;}.stats-grid{grid-template-columns:repeat(2,1fr);}}
  </style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;">
      <div style="display:flex;align-items:center;gap:16px;flex:1;min-width:240px;">
        <img src="__LOGO_SRC__" alt="logo" style="width:52px;height:52px;border-radius:50%;object-fit:cover;box-shadow:0 4px 12px rgba(17,59,115,.4);"/>
        <div>
          <h1>OnlyTest</h1>
          <p>Upload CSV/Excel câu hỏi, gọi chatbot theo batch, đánh giá và thống kê kết quả.</p>
        </div>
      </div>
      __RIGHT_ICON__
    </div>
  </div>

  <!-- Tab Bar -->
  <div class="tab-bar">
    <button class="tab-btn active" id="btn-run" onclick="showTab('run')">🚀 Chạy Test</button>
    <button class="tab-btn" id="btn-review" onclick="showTab('review')">📋 Đánh giá</button>
    <button class="tab-btn" id="btn-reload" onclick="showTab('reload')">📂 Tải lại kết quả</button>
  </div>

  <!-- ===== TAB 1: RUN ===== -->
  <div class="tab-panel active panel" id="panel-run">
    <form id="job-form" class="form-shell">
      <div class="form-block">
        <div class="block-title">File Input</div>
        <label>File câu hỏi (CSV hoặc Excel — chỉ cần 1 cột câu hỏi)
          <input type="file" name="input_file" accept=".xlsx,.xlsm,.xls,.csv" required/>
        </label>
      </div>

      <div class="form-block">
        <div class="block-title">Cấu Hình Chatbot</div>
        <div class="grid2">
          <label>URL Chatbot
            <input type="text" name="chatbot_url" placeholder="http://10.100.140.70:8211"/>
          </label>
          <label>Agent ID
            <input type="text" name="agent_id" placeholder="pos_web_agent"/>
          </label>
        </div>
      </div>

      <div class="form-block">
        <div class="block-title">Cấu Hình Test</div>
        <div class="grid3">
          <label>Tên cột câu hỏi
            <input type="text" name="question_column" value="question"/>
          </label>
          <label>Tên Tester
            <input type="text" name="tester" value=""/>
          </label>
          <label>Sheet name (để trống = sheet đầu)
            <input type="text" name="input_sheet_name" value=""/>
          </label>
          <input type="hidden" name="batch_size" value="20"/>
        </div>
      </div>

      <div class="form-block">
        <div class="block-title">Resume / Session</div>
        <div class="row">
          <label class="check" style="display:inline-flex;align-items:center;gap:6px;font-size:13px;color:var(--ink);">
            <input type="checkbox" id="resume-check" name="resume_from_partial" style="width:16px;height:16px;"/>
            Resume từ job dang dở
          </label>
          <label style="flex:1;min-width:260px;">Session ID (nhập Job ID để resume)
            <input id="resume-job-id" type="text" name="resume_job_id" placeholder="VD: a1b2c3d4..." disabled/>
          </label>
          <label style="display:inline-flex;align-items:center;gap:6px;font-size:13px;color:var(--ink);">
            <input type="checkbox" name="save_progress_each_batch" checked style="width:16px;height:16px;"/> Lưu tiến độ theo batch
          </label>
          <button class="btn" id="submit-btn" type="submit">Bắt đầu test</button>
        </div>
      </div>
    </form>

    <!-- Session ID reminder box — shown immediately when job starts -->
    <div id="session-reminder" style="display:none;margin-top:14px;padding:12px 14px;background:#fffbe6;border:2px solid #f59e0b;border-radius:12px;">
      <div style="display:flex;align-items:flex-start;gap:10px;flex-wrap:wrap;">
        <span style="font-size:20px;line-height:1;">⚠️</span>
        <div style="flex:1;min-width:220px;">
          <div style="font-weight:700;font-size:14px;color:#92400e;margin-bottom:4px;">Lưu lại Session ID để không mất tiến trình!</div>
          <div style="font-size:12px;color:#78350f;margin-bottom:8px;">Nếu bạn tắt trình duyệt hoặc thoát trang, hãy dùng Session ID này để resume hoặc xem lại kết quả.</div>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <code id="session-id-display" style="background:#fff;border:1px solid #f59e0b;border-radius:6px;padding:5px 10px;font-size:13px;font-family:monospace;word-break:break-all;flex:1;min-width:180px;"></code>
            <button onclick="copySessionId()" id="copy-session-btn" style="border:0;border-radius:8px;padding:6px 12px;background:#f59e0b;color:#fff;font-weight:600;font-size:13px;cursor:pointer;white-space:nowrap;">📋 Copy</button>
          </div>
        </div>
      </div>
    </div>

    <div class="status-section" id="run-status" style="display:none;margin-top:10px;">
      <div class="row">
        <span class="badge running" id="run-badge">RUNNING</span>
      </div>
      <div class="track"><div class="bar" id="run-bar"></div></div>
      <div class="line-text" id="run-progress">0 / 0 câu</div>
      <div class="line-text" id="run-message"></div>
      <div class="err-text" id="run-error"></div>
    </div>

    <div class="dl-row" id="run-dl-row">
      <a id="run-dl-link" class="dl-btn disabled" href="#">Tải Excel kết quả</a>
      <a id="run-view-link" class="dl-btn view-btn disabled" href="#" target="_blank">Xem & Đánh giá</a>
      <button class="btn ghost sm" id="run-to-review-btn" style="display:none;" onclick="switchToReview()">Mở tab Đánh giá</button>
    </div>
  </div>

  <!-- ===== TAB 2: REVIEW ===== -->
  <div class="tab-panel panel" id="panel-review">
    <div class="form-block" style="margin-bottom:12px;">
      <div class="block-title">Chọn Job để đánh giá</div>
      <div class="row">
        <label style="flex:1;min-width:240px;">Session ID / Job ID
          <input id="review-job-id-input" type="text" placeholder="Nhập job ID hoặc chọn bên dưới"/>
        </label>
        <button class="btn" onclick="loadReview()">Tải kết quả</button>
        <button class="btn ghost" onclick="refreshJobs()">Làm mới danh sách</button>
      </div>
      <div id="recent-jobs-area" style="margin-top:10px;">
        <p class="hint">Đang tải danh sách job gần đây...</p>
      </div>
    </div>

    <div id="review-area" style="display:none;">
      <div class="toolbar">
        <span class="badge" id="rv-badge">-</span>
        <span class="pill" id="rv-progress">0/0</span>
        <span class="pill" id="rv-job-id" style="font-family:monospace;font-size:11px;"></span>
      </div>
      <div class="row" style="margin-bottom:10px;">
        <button class="btn" id="calc-btn" onclick="calculateStats()">📊 Tính kết quả</button>
        <a id="rv-dl-link" class="dl-btn disabled" href="#" style="font-size:13px;">Tải Excel</a>
        <a id="rv-view-link" class="dl-btn view-btn" href="#" target="_blank" style="display:none;font-size:13px;">Trang review riêng</a>
      </div>

      <!-- Stats panel -->
      <div class="stats-panel" id="stats-panel">
        <strong style="font-size:15px;">Thống kê kết quả</strong>
        <div class="stats-grid" id="stats-summary" style="margin-top:10px;"></div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:10px;">
          <div>
            <div class="block-title">Độ chính xác</div>
            <table class="stats-table"><thead><tr><th>Mức</th><th>Số câu</th><th>Tỉ lệ</th></tr></thead>
            <tbody id="stats-acc-body"></tbody></table>
          </div>
          <div>
            <div class="block-title">Kết quả thực tế</div>
            <table class="stats-table"><thead><tr><th>Kết quả</th><th>Số câu</th><th>Tỉ lệ</th></tr></thead>
            <tbody id="stats-res-body"></tbody></table>
          </div>
        </div>
      </div>

      <div id="rv-cards"></div>
      <div id="rv-empty" class="empty-msg">Chưa có dữ liệu.</div>
    </div>
  </div>

  <!-- ===== TAB 3: RELOAD ===== -->
  <div class="tab-panel panel" id="panel-reload">
    <div class="form-block">
      <div class="block-title">Tải lại file Excel đã xuất để review lại</div>
      <p class="hint">Upload file Excel kết quả đã xuất trước đây để xem lại và đánh giá lại.</p>
      <div class="grid2">
        <label>File Excel kết quả (đã có dữ liệu)
          <input type="file" id="reload-file" accept=".xlsx,.xlsm,.xls"/>
        </label>
        <label>Tên Tester (tuỳ chọn)
          <input type="text" id="reload-tester" placeholder="Tên người review"/>
        </label>
      </div>
      <div class="row" style="margin-top:8px;">
        <button class="btn" id="reload-btn" onclick="handleReloadUpload()">Tải lên & Mở đánh giá</button>
        <span id="reload-status" style="font-size:13px;color:var(--muted);"></span>
      </div>
    </div>

    <hr class="sep"/>

    <div class="form-block">
      <div class="block-title">Render câu trả lời Markdown</div>
      <p class="hint">Dán nội dung câu trả lời vào đây để xem cách hiển thị (hỗ trợ **bold**, ảnh markdown).</p>
      <textarea id="md-input" class="paste-area" placeholder="Dán câu trả lời markdown vào đây..."></textarea>
      <div class="row" style="margin-top:8px;">
        <button class="btn ghost" onclick="renderMarkdownPreview()">Render</button>
        <button class="btn ghost sm" onclick="clearMarkdown()">Xoá</button>
      </div>
      <div class="preview-box answer" id="md-preview"></div>
    </div>
  </div>
</div>

<script>
// ===== GLOBALS =====
const POLL_MS = 2500;
const ACTIVE_JOB_KEY = 'onlytest_active_job_id';
let runPollTimer = null;
let runActiveJobId = null;
let reviewActiveJobId = null;
let reviewPollTimer = null;
let reviewAccuracyOptions = [];
let reviewResultOptions = [];
const reviewExpandedRows = new Set();
const savedRowsKey = (jid) => 'review_saved_' + jid;
let reviewSavedRows = new Set();

// ===== TAB MANAGEMENT =====
function showTab(name) {
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('panel-' + name).classList.add('active');
  document.getElementById('btn-' + name).classList.add('active');
  if (name === 'review') onTabReviewShow();
}

function switchToReview() {
  const jid = runActiveJobId || (localStorage.getItem(ACTIVE_JOB_KEY)||'').trim();
  if (jid) {
    document.getElementById('review-job-id-input').value = jid;
    showTab('review');
    loadReview(jid);
  } else {
    showTab('review');
  }
}

// ===== RUN TAB =====
const resumeCheck = document.getElementById('resume-check');
const resumeJobInput = document.getElementById('resume-job-id');
resumeCheck.addEventListener('change', () => {
  resumeJobInput.disabled = !resumeCheck.checked;
  if (!resumeCheck.checked) resumeJobInput.value = '';
});

function setRunBadge(mode, text) {
  const b = document.getElementById('run-badge');
  b.className = 'badge ' + mode;
  b.textContent = text;
}

function showSessionReminder(jobId) {
  if (!jobId) return;
  const box = document.getElementById('session-reminder');
  const display = document.getElementById('session-id-display');
  if (box && display) {
    display.textContent = jobId;
    box.style.display = 'block';
  }
}

function copySessionId() {
  const display = document.getElementById('session-id-display');
  if (!display) return;
  navigator.clipboard.writeText(display.textContent).then(() => {
    const btn = document.getElementById('copy-session-btn');
    if (btn) { btn.textContent = '✅ Đã copy'; setTimeout(() => { btn.textContent = '📋 Copy'; }, 2000); }
  }).catch(() => {
    // Fallback for older browsers
    const ta = document.createElement('textarea');
    ta.value = display.textContent;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    document.body.removeChild(ta);
    const btn = document.getElementById('copy-session-btn');
    if (btn) { btn.textContent = '✅ Đã copy'; setTimeout(() => { btn.textContent = '📋 Copy'; }, 2000); }
  });
}

function setRunViewLinks(jobId) {
  const dl = document.getElementById('run-dl-link');
  const vl = document.getElementById('run-view-link');
  const tb = document.getElementById('run-to-review-btn');
  if (!jobId) return;
  vl.href = '/api/view/' + jobId;
  vl.classList.remove('disabled');
  tb.style.display = 'inline-block';
  showSessionReminder(jobId);
}

async function pollRunStatus(jobId) {
  try {
    const res = await fetch('/api/status/' + jobId);
    if (!res.ok) throw new Error('Không lấy được trạng thái.');
    const d = await res.json();
    localStorage.setItem(ACTIVE_JOB_KEY, jobId);
    runActiveJobId = jobId;
    setRunViewLinks(jobId);
    const proc = Number(d.processed||0), tot = Number(d.total||0);
    const pct = tot > 0 ? Math.min(100, Math.round(proc/tot*100)) : 0;
    document.getElementById('run-status').style.display = 'block';
    document.getElementById('run-progress').textContent = proc + ' / ' + tot + ' câu';
    document.getElementById('run-message').textContent = d.message || '';
    document.getElementById('run-bar').style.width = pct + '%';
    if (d.status === 'running' || d.status === 'queued') {
      setRunBadge('running', (d.status||'running').toUpperCase());
      runPollTimer = setTimeout(() => pollRunStatus(jobId).catch(e => {
        setRunBadge('error','ERROR');
        document.getElementById('run-error').textContent = e.message;
        document.getElementById('submit-btn').disabled = false;
      }), POLL_MS);
      return;
    }
    document.getElementById('submit-btn').disabled = false;
    clearTimeout(runPollTimer); runPollTimer = null;
    if (d.status === 'done') {
      setRunBadge('done','DONE');
      const dl = document.getElementById('run-dl-link');
      dl.href = '/api/download/' + jobId;
      dl.classList.remove('disabled');
    } else if (d.status === 'interrupted') {
      setRunBadge('interrupted','INTERRUPTED');
      resumeCheck.checked = true; resumeJobInput.disabled = false; resumeJobInput.value = jobId;
    } else if (d.status === 'error') {
      setRunBadge('error','ERROR');
      document.getElementById('run-error').textContent = d.error || 'Có lỗi xảy ra.';
    }
  } catch(e) {
    document.getElementById('run-error').textContent = String(e.message||e);
    document.getElementById('submit-btn').disabled = false;
  }
}

document.getElementById('job-form').addEventListener('submit', async (e) => {
  e.preventDefault();
  clearTimeout(runPollTimer); runPollTimer = null;
  const btn = document.getElementById('submit-btn');
  btn.disabled = true;
  document.getElementById('run-error').textContent = '';
  document.getElementById('run-dl-link').className = 'dl-btn disabled';
  document.getElementById('run-dl-link').href = '#';
  document.getElementById('run-view-link').className = 'dl-btn view-btn disabled';
  document.getElementById('session-reminder').style.display = 'none';
  document.getElementById('session-id-display').textContent = '';
  document.getElementById('run-status').style.display = 'block';
  setRunBadge('running','RUNNING');
  document.getElementById('run-bar').style.width = '0%';
  document.getElementById('run-progress').textContent = '0 / 0 câu';
  document.getElementById('run-message').textContent = 'Đang khởi tạo job...';
  const fd = new FormData(document.getElementById('job-form'));
  try {
    const res = await fetch('/api/start', {method:'POST', body:fd});
    const d = await res.json();
    if (!res.ok) throw new Error(d.detail||'Không thể bắt đầu job.');
    showSessionReminder(d.job_id);
    await pollRunStatus(d.job_id);
  } catch(e) {
    btn.disabled = false;
    setRunBadge('error','ERROR');
    document.getElementById('run-error').textContent = String(e.message||e);
  }
});

// On load, restore last job
(async () => {
  const jid = (localStorage.getItem(ACTIVE_JOB_KEY)||'').trim();
  if (!jid) return;
  try { await pollRunStatus(jid); } catch(_) {}
})();

// ===== REVIEW TAB =====
function onTabReviewShow() {
  refreshJobs();
  const jid = document.getElementById('review-job-id-input').value.trim();
  if (!jid) {
    const stored = (localStorage.getItem(ACTIVE_JOB_KEY)||'').trim();
    if (stored) {
      document.getElementById('review-job-id-input').value = stored;
      loadReview(stored);
    }
  }
}

async function refreshJobs() {
  const area = document.getElementById('recent-jobs-area');
  area.innerHTML = '<p class="hint">Đang tải...</p>';
  try {
    const res = await fetch('/api/jobs');
    const d = await res.json();
    const jobs = d.jobs || [];
    if (!jobs.length) { area.innerHTML = '<p class="hint">Chưa có job nào.</p>'; return; }
    let html = '<table class="jobs-table"><thead><tr><th>Session ID</th><th>Loại</th><th>Tester</th><th>Trạng thái</th><th>Tiến độ</th><th>Thời gian</th></tr></thead><tbody>';
    jobs.forEach(j => {
      const st = j.status || '-';
      const cls = st === 'done' ? 'done' : st === 'error' ? 'error' : st === 'running' ? 'running' : '';
      const prog = j.total > 0 ? j.processed + '/' + j.total : '-';
      const t = (j.created_at||'').replace('T',' ').replace('Z','');
      const type = j.job_type === 'reload' ? '📂 Reload' : '🚀 Run';
      html += '<tr onclick="pickJob(\'' + j.job_id + '\')">' +
        '<td style="font-family:monospace;font-size:11px;">' + j.job_id.substring(0,16) + '...</td>' +
        '<td>' + type + '</td>' +
        '<td>' + escHtml(j.tester||'-') + '</td>' +
        '<td><span class="badge ' + cls + '" style="font-size:11px;">' + st + '</span></td>' +
        '<td>' + prog + '</td>' +
        '<td style="font-size:11px;">' + t + '</td>' +
        '</tr>';
    });
    html += '</tbody></table>';
    area.innerHTML = html;
  } catch(e) {
    area.innerHTML = '<p class="hint" style="color:var(--err);">Lỗi: ' + e.message + '</p>';
  }
}

function pickJob(jid) {
  document.getElementById('review-job-id-input').value = jid;
  loadReview(jid);
}

async function loadReview(jid) {
  jid = jid || document.getElementById('review-job-id-input').value.trim();
  if (!jid) { alert('Vui lòng nhập Session ID / Job ID'); return; }
  clearTimeout(reviewPollTimer); reviewPollTimer = null;
  reviewActiveJobId = jid;
  reviewSavedRows = new Set(
    JSON.parse(localStorage.getItem(savedRowsKey(jid))||'[]').map(Number).filter(isFinite)
  );
  document.getElementById('review-area').style.display = 'block';
  document.getElementById('rv-job-id').textContent = jid;
  document.getElementById('rv-dl-link').href = '/api/download/' + jid;
  document.getElementById('rv-dl-link').classList.remove('disabled');
  document.getElementById('rv-view-link').href = '/api/view/' + jid;
  document.getElementById('rv-view-link').style.display = 'inline-block';
  document.getElementById('stats-panel').classList.remove('visible');
  await fetchReviewData(jid);
}

async function fetchReviewData(jid) {
  try {
    const res = await fetch('/api/review/' + jid);
    const d = await res.json();
    if (!res.ok) throw new Error(d.detail||'Lỗi tải dữ liệu');
    reviewAccuracyOptions = d.accuracy_options || reviewAccuracyOptions;
    reviewResultOptions = d.actual_result_options || reviewResultOptions;
    const st = d.status || '-';
    const badge = document.getElementById('rv-badge');
    badge.className = 'badge ' + (st === 'done' ? 'done' : st === 'running' || st === 'queued' ? 'running' : st === 'reload' ? 'reload' : 'interrupted');
    badge.textContent = st.toUpperCase();
    document.getElementById('rv-progress').textContent = (d.processed||0) + '/' + (d.total||0);
    renderReviewCards(d.rows || []);
    if (st === 'running' || st === 'queued') {
      reviewPollTimer = setTimeout(() => fetchReviewData(jid), 2000);
    }
  } catch(e) {
    document.getElementById('rv-empty').textContent = 'Lỗi: ' + e.message;
    document.getElementById('rv-empty').style.display = 'block';
  }
}

function renderReviewCards(rows) {
  const el = document.getElementById('rv-cards');
  const empty = document.getElementById('rv-empty');
  if (!rows.length) { el.innerHTML = ''; empty.style.display = 'block'; return; }
  empty.style.display = 'none';
  // collect current expanded
  const exp = new Set();
  document.querySelectorAll('details.card[open]').forEach(d => {
    const r = Number(d.dataset.row||0); if (r) exp.add(r);
  });
  el.innerHTML = rows.map(row => {
    const isSaved = reviewSavedRows.has(Number(row.excel_row));
    const isOpen = exp.has(Number(row.excel_row));
    return '<details class="card ' + (isSaved?'saved':'pending') + '" data-row="' + row.excel_row + '" id="rvcard-' + row.excel_row + '" ' + (isOpen?'open':'') + ' ontoggle="onRvCardToggle(' + row.excel_row + ',this.open)">' +
      '<summary>' +
        '<span class="caret"></span>' +
        '<span style="font-size:11px;color:#5d6b7b;min-width:30px;">#' + (row.stt||row.excel_row) + '</span>' +
        '<p class="card-q">' + escHtml(row.question||'') + '</p>' +
        '<span id="rvstate-' + row.excel_row + '" class="state-badge ' + (isSaved?'saved':'pending') + '">' + (isSaved?'Đã lưu':'Chưa lưu') + '</span>' +
      '</summary>' +
      '<div class="card-content">' +
        '<p class="clabel">Câu hỏi</p><p style="font-size:14px;font-weight:600;margin:0 0 8px;">' + escHtml(row.question||'') + '</p>' +
        (row.expected_answer ? '<p class="clabel">Câu trả lời chuẩn</p><p style="font-size:13px;margin:0 0 8px;">' + escHtml(row.expected_answer) + '</p>' : '') +
        '<p class="clabel">Câu trả lời từ API</p>' +
        '<div class="answer">' + (row.answer_html||'<em style="color:#888">Chưa có</em>') + '</div>' +
        '<div class="rev-grid">' +
          '<label>Kết quả thực tế<select id="rvres-' + row.excel_row + '" onchange="markRvDirty(' + row.excel_row + ')">' + optHtml(reviewResultOptions, row.actual_result||'') + '</select></label>' +
          '<label>Độ chính xác<select id="rvacc-' + row.excel_row + '" onchange="markRvDirty(' + row.excel_row + ')">' + optHtml(reviewAccuracyOptions, row.accuracy||'') + '</select></label>' +
        '</div>' +
        '<div class="note-wrap"><label>Ghi chú<textarea id="rvnote-' + row.excel_row + '" oninput="markRvDirty(' + row.excel_row + ')" placeholder="Nhập ghi chú...">' + escHtml(row.note||'') + '</textarea></label></div>' +
        '<button class="save-btn" onclick="saveRvRow(' + row.excel_row + ')">Lưu đánh giá</button>' +
        '<span id="rvsaved-' + row.excel_row + '" class="saved-txt"></span>' +
      '</div>' +
    '</details>';
  }).join('');
}

function optHtml(options, selected) {
  const norm = options.includes(selected) ? selected : '__none__';
  return ['<option value="__none__"' + (norm==='__none__'?' selected':'') + '>-- Chọn --</option>',
    ...options.map(o => '<option value="' + escHtml(o) + '"' + (o===selected?' selected':'') + '>' + escHtml(o) + '</option>')
  ].join('');
}

function onRvCardToggle(row, isOpen) {
  if (isOpen) reviewExpandedRows.add(Number(row));
  else reviewExpandedRows.delete(Number(row));
}

function markRvDirty(excelRow) {
  const n = Number(excelRow);
  reviewSavedRows.delete(n);
  localStorage.setItem(savedRowsKey(reviewActiveJobId), JSON.stringify([...reviewSavedRows]));
  const card = document.getElementById('rvcard-' + n);
  const badge = document.getElementById('rvstate-' + n);
  if (card) { card.classList.remove('saved','pending'); card.classList.add('pending'); }
  if (badge) { badge.className = 'state-badge pending'; badge.textContent = 'Chưa lưu'; }
}

async function saveRvRow(excelRow) {
  const jid = reviewActiveJobId;
  if (!jid) return;
  const res_sel = document.getElementById('rvres-' + excelRow);
  const acc_sel = document.getElementById('rvacc-' + excelRow);
  const note_ta = document.getElementById('rvnote-' + excelRow);
  const savedTxt = document.getElementById('rvsaved-' + excelRow);
  savedTxt.textContent = 'Đang lưu...';
  try {
    const r = await fetch('/api/review/' + jid + '/' + excelRow, {
      method: 'POST',
      headers: {'Content-Type':'application/json'},
      body: JSON.stringify({
        actual_result: res_sel.value === '__none__' ? '' : res_sel.value,
        accuracy: acc_sel.value === '__none__' ? '' : acc_sel.value,
        note: note_ta ? note_ta.value : ''
      })
    });
    const d = await r.json();
    if (!r.ok) throw new Error(d.detail||'Lưu thất bại');
    const n = Number(excelRow);
    reviewSavedRows.add(n);
    localStorage.setItem(savedRowsKey(jid), JSON.stringify([...reviewSavedRows]));
    const card = document.getElementById('rvcard-' + n);
    const badge = document.getElementById('rvstate-' + n);
    if (card) { card.classList.remove('saved','pending'); card.classList.add('saved'); }
    if (badge) { badge.className = 'state-badge saved'; badge.textContent = 'Đã lưu'; }
    savedTxt.textContent = 'Đã lưu';
    const details = document.getElementById('rvcard-' + n);
    if (details && details.open) { details.open = false; reviewExpandedRows.delete(n); }
  } catch(e) {
    savedTxt.textContent = String(e.message||e);
  }
}

async function calculateStats() {
  const jid = reviewActiveJobId;
  if (!jid) return;
  const btn = document.getElementById('calc-btn');
  btn.disabled = true; btn.textContent = '⏳ Đang tính...';
  try {
    const res = await fetch('/api/stats/' + jid);
    const d = await res.json();
    if (!res.ok) throw new Error(d.detail||'Lỗi');
    // Summary cards
    const total = d.total || 0;
    const passed = d.passed || 0;
    const failed = d.failed || 0;
    const prate = d.pass_rate || 0;
    document.getElementById('stats-summary').innerHTML =
      statCard(total, 'Tổng câu') +
      statCard(passed, 'Pass', '#1d9f5a') +
      statCard(failed, 'Fail', '#ce2f49') +
      statCard(prate + '%', 'Pass rate', prate>=80?'#1d9f5a':prate>=50?'#f59e0b':'#ce2f49');
    // Accuracy table
    const acc = d.accuracy || {};
    let accHtml = '';
    Object.entries(acc).forEach(([k,v]) => {
      const pct = total > 0 ? (v/total*100).toFixed(1) : '0.0';
      accHtml += '<tr><td>' + escHtml(k) + '</td><td>' + v + '</td><td>' +
        '<div class="bar-row"><div class="mini-bar" style="width:' + Math.min(80,Number(pct)) + 'px;"></div>' + pct + '%</div></td></tr>';
    });
    document.getElementById('stats-acc-body').innerHTML = accHtml;
    // Result table
    const res2 = d.actual_result || {};
    let resHtml = '';
    Object.entries(res2).forEach(([k,v]) => {
      const pct = total > 0 ? (v/total*100).toFixed(1) : '0.0';
      const col = k==='Pass'?'#1d9f5a':'#ce2f49';
      resHtml += '<tr><td style="color:' + col + ';font-weight:600;">' + escHtml(k) + '</td><td>' + v + '</td><td>' +
        '<div class="bar-row"><div class="mini-bar" style="width:' + Math.min(80,Number(pct)) + 'px;background:' + col + '"></div>' + pct + '%</div></td></tr>';
    });
    document.getElementById('stats-res-body').innerHTML = resHtml;
    document.getElementById('stats-panel').classList.add('visible');
  } catch(e) {
    alert('Lỗi tính kết quả: ' + e.message);
  } finally {
    btn.disabled = false; btn.textContent = '📊 Tính kết quả';
  }
}

function statCard(val, lbl, color) {
  return '<div class="stat-card"><div class="stat-val" style="' + (color?'color:'+color:'') + '">' + val + '</div><div class="stat-lbl">' + lbl + '</div></div>';
}

// ===== RELOAD TAB =====
async function handleReloadUpload() {
  const fileInput = document.getElementById('reload-file');
  const tester = document.getElementById('reload-tester').value;
  const status = document.getElementById('reload-status');
  if (!fileInput.files.length) { alert('Vui lòng chọn file Excel'); return; }
  const btn = document.getElementById('reload-btn');
  btn.disabled = true;
  status.textContent = 'Đang tải lên...';
  const fd = new FormData();
  fd.append('input_file', fileInput.files[0]);
  fd.append('tester', tester);
  try {
    const res = await fetch('/api/reload', {method:'POST', body:fd});
    const d = await res.json();
    if (!res.ok) throw new Error(d.detail||'Tải lên thất bại');
    status.textContent = 'Thành công! Đang mở tab đánh giá...';
    document.getElementById('review-job-id-input').value = d.job_id;
    showTab('review');
    loadReview(d.job_id);
  } catch(e) {
    status.textContent = 'Lỗi: ' + e.message;
  } finally {
    btn.disabled = false;
  }
}

function renderMarkdownPreview() {
  const text = document.getElementById('md-input').value;
  const preview = document.getElementById('md-preview');
  preview.innerHTML = renderMd(text);
  preview.style.display = 'block';
}

function clearMarkdown() {
  document.getElementById('md-input').value = '';
  const p = document.getElementById('md-preview');
  p.innerHTML = ''; p.style.display = 'none';
}

function renderMd(text) {
  let t = text.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  // markdown image
  t = t.replace(/!\[([^\]]*)\]\(([^)]+)\)/g, (_,alt,src) =>
    '<img src="' + src + '" alt="' + alt + '" style="max-width:min(420px,100%);max-height:300px;object-fit:contain;border-radius:10px;border:1px solid #dfe7f2;margin:8px 0;display:block;"/>');
  // plain image lines
  t = t.replace(/(?:^|\n)(https?:\/\/[^\s<>"]+\.(?:png|jpg|jpeg|gif|webp|bmp|svg)(?:\?[^\s<>"]*)?)(?=\n|$)/g,
    (_,src) => '\n<img src="' + src + '" alt="image" style="max-width:min(420px,100%);max-height:300px;object-fit:contain;border-radius:10px;border:1px solid #dfe7f2;margin:8px 0;display:block;"/>');
  // bold
  t = t.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
  // newlines
  t = t.replace(/\n/g, '<br/>');
  return t;
}

// ===== UTILS =====
function escHtml(v) {
  return String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}
</script>
</body>
</html>
"""
    return page.replace("__LOGO_SRC__", logo_src).replace("__RIGHT_ICON__", right_icon_html)


# ---------------------------------------------------------------------------
# POST /api/start
# ---------------------------------------------------------------------------

@app.post("/api/start")
async def start_job(
    input_file: UploadFile = File(...),
    question_column: str = Form("question"),
    expected_answer_column: str = Form("expected_answer"),
    input_sheet_name: str = Form(""),
    data_type: str = Form("HDSD"),
    tester: str = Form(""),
    accuracy_default: str = Form(""),
    batch_size: int = Form(20),
    save_progress_each_batch: str | bool = Form("true"),
    resume_from_partial: str | bool = Form("false"),
    resume_job_id: str = Form(""),
    chatbot_url: str = Form(""),
    agent_id: str = Form(""),
):
    if batch_size <= 0:
        raise HTTPException(400, "batch_size phải > 0")

    ext = Path(input_file.filename or "").suffix.lower()
    if ext not in {".xlsx", ".xlsm", ".xls", ".csv"}:
        raise HTTPException(400, "Chỉ hỗ trợ file .xlsx/.xlsm/.xls/.csv")

    resume_enabled = _normalize_checkbox(resume_from_partial)
    resume_job_id = resume_job_id.strip()
    if resume_enabled and not resume_job_id:
        raise HTTPException(400, "Bật resume thì cần nhập Session ID")
    if resume_enabled and not re.fullmatch(r"[a-fA-F0-9]{8,64}", resume_job_id):
        raise HTTPException(400, "Session ID không hợp lệ")

    job_id = resume_job_id.lower() if resume_enabled else uuid.uuid4().hex

    with JOBS_LOCK:
        existing = JOBS.get(job_id)
        if existing and existing.get("status") in {"queued", "running"}:
            raise HTTPException(409, "Job đang chạy, không thể resume")

    output_path = OUTPUT_DIR / f"chat_test_result_{job_id}.xlsx"
    if resume_enabled and not output_path.exists():
        raise HTTPException(404, "Không tìm thấy file partial để resume")

    temp_dir = Path(tempfile.mkdtemp(prefix="chat_test_"))
    input_path = temp_dir / f"input{ext}"
    try:
        input_path.write_bytes(await input_file.read())
    finally:
        await input_file.close()

    with JOBS_LOCK:
        JOBS[job_id] = {
            "status": "queued",
            "message": "Đã tạo job",
            "processed": 0,
            "total": 0,
            "error": "",
            "temp_dir": temp_dir,
            "input_path": input_path,
            "output_path": output_path,
            "question_column": question_column.strip() or "question",
            "expected_answer_column": expected_answer_column.strip() or "expected_answer",
            "input_sheet_name": input_sheet_name.strip() or 0,
            "data_type": data_type,
            "tester": tester,
            "accuracy_default": accuracy_default,
            "batch_size": int(batch_size),
            "save_progress_each_batch": _normalize_checkbox(save_progress_each_batch),
            "resume_from_partial": resume_enabled,
            "chatbot_url": chatbot_url.strip(),
            "agent_id": agent_id.strip(),
        }

    _db.upsert_job(
        job_id,
        job_type="run",
        status="queued",
        message="Đã tạo job",
        chatbot_url=chatbot_url.strip(),
        agent_id=agent_id.strip(),
        tester=tester,
        batch_size=int(batch_size),
        question_column=question_column.strip() or "question",
        resume_from_partial=resume_enabled,
        output_path=str(output_path),
    )

    asyncio.create_task(_execute_job(job_id))
    return JSONResponse({"job_id": job_id})


# ---------------------------------------------------------------------------
# GET /api/status/{job_id}
# ---------------------------------------------------------------------------

@app.get("/api/status/{job_id}")
def job_status(job_id: str):
    runtime = _resolve_job_runtime(job_id)
    if not runtime:
        raise HTTPException(404, "Không tìm thấy job")
    return {
        "job_id": job_id,
        "status": runtime.get("status", ""),
        "message": runtime.get("message", ""),
        "processed": _safe_int(runtime.get("processed", 0)),
        "total": _safe_int(runtime.get("total", 0)),
        "error": runtime.get("error", ""),
        "updated_at": runtime.get("updated_at", ""),
    }


# ---------------------------------------------------------------------------
# GET /api/download/{job_id}
# ---------------------------------------------------------------------------

@app.get("/api/download/{job_id}")
def download_result(job_id: str, background_tasks: BackgroundTasks):
    with JOBS_LOCK:
        job = JOBS.get(job_id)

    if not job:
        output_path = _find_output_by_job_id(job_id)
        if not output_path:
            raise HTTPException(404, "Không tìm thấy file output")
        return FileResponse(str(output_path),
                            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            filename=output_path.name)

    if job["status"] not in {"done"}:
        # Allow downloading partial for reload jobs
        db_job = _db.get_job(job_id)
        if not db_job or db_job.get("job_type") != "reload":
            raise HTTPException(400, "Job chưa hoàn tất")

    output_path = Path(job["output_path"])
    if not output_path.exists():
        raise HTTPException(404, "Không thấy file output")

    def _cleanup(key: str) -> None:
        with JOBS_LOCK:
            j = JOBS.pop(key, None)
        if j:
            _safe_remove(j["temp_dir"])

    background_tasks.add_task(_cleanup, job_id)
    return FileResponse(str(output_path),
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename=output_path.name)


# ---------------------------------------------------------------------------
# GET /api/review/{job_id}  &  POST /api/review/{job_id}/{excel_row}
# ---------------------------------------------------------------------------

@app.get("/api/review/{job_id}")
def get_review_data(job_id: str):
    runtime = _resolve_job_runtime(job_id)
    status = runtime.get("status", "not_found") if runtime else "not_found"
    processed = _safe_int(runtime.get("processed", 0)) if runtime else 0
    total = _safe_int(runtime.get("total", 0)) if runtime else 0
    message = str(runtime.get("message", "")) if runtime else ""

    if status == "not_found":
        raise HTTPException(404, "Không tìm thấy job")

    # Prefer DB rows (faster, always current)
    db_rows = _db.get_rows(job_id)
    if db_rows:
        rows = _rows_from_db(job_id)
    else:
        output_path = _get_output_path_for_job(job_id)
        rows = _rows_from_excel(output_path) if output_path and output_path.exists() else []

    if total == 0 and rows:
        total = len(rows)
        processed = len(rows)

    return {
        "job_id": job_id,
        "status": status,
        "processed": processed,
        "total": total,
        "message": message,
        "accuracy_options": ACCURACY_OPTIONS,
        "actual_result_options": ACTUAL_RESULT_OPTIONS,
        "rows": rows,
    }


@app.post("/api/review/{job_id}/{excel_row}")
def update_review_row(job_id: str, excel_row: int, payload: ReviewUpdate):
    output_path = _get_output_path_for_job(job_id)

    actual_result = (payload.actual_result or "").strip()
    accuracy = (payload.accuracy or "").strip()
    note = (payload.note or "").strip()

    if actual_result and actual_result not in ACTUAL_RESULT_OPTIONS:
        raise HTTPException(400, "Giá trị Kết quả thực tế không hợp lệ")
    if accuracy and accuracy not in ACCURACY_OPTIONS:
        raise HTTPException(400, "Giá trị Độ chính xác không hợp lệ")

    # Always write to DB
    _db.update_row_review(job_id, excel_row, accuracy=accuracy,
                          actual_result=actual_result, note=note)

    # Also write to Excel if file exists
    if output_path and output_path.exists() and excel_row >= 2:
        try:
            wb = load_workbook(output_path)
            ws = wb.active
            if excel_row <= ws.max_row:
                hmap: dict[str, int] = {}
                for ci in range(1, ws.max_column + 1):
                    h = ws.cell(1, ci).value
                    if isinstance(h, str):
                        hmap[h.strip()] = ci
                rc = hmap.get("Kết quả thực tế")
                ac = hmap.get("Độ chính xác")
                nc = hmap.get("Ghi chú câu trả lời thực tế")
                if rc:
                    ws.cell(excel_row, rc, actual_result)
                if ac:
                    ws.cell(excel_row, ac, accuracy)
                if nc:
                    ws.cell(excel_row, nc, note)
                wb.save(output_path)
        except Exception:
            pass

    return {"ok": True, "excel_row": excel_row}


# ---------------------------------------------------------------------------
# GET /api/jobs
# ---------------------------------------------------------------------------

@app.get("/api/jobs")
def list_jobs_api():
    return {"jobs": _db.list_jobs(limit=50)}


# ---------------------------------------------------------------------------
# GET /api/stats/{job_id}
# ---------------------------------------------------------------------------

@app.get("/api/stats/{job_id}")
def get_stats(job_id: str):
    if not _db.get_job(job_id):
        # Try building from Excel
        output_path = _find_output_by_job_id(job_id)
        if not output_path:
            raise HTTPException(404, "Không tìm thấy job")
        rows = _rows_from_excel(output_path)
        total = len(rows)
        acc_dist = {o: 0 for o in ACCURACY_OPTIONS}
        res_dist = {o: 0 for o in ACTUAL_RESULT_OPTIONS}
        for r in rows:
            if r["accuracy"] in acc_dist:
                acc_dist[r["accuracy"]] += 1
            if r["actual_result"] in res_dist:
                res_dist[r["actual_result"]] += 1
        passed = res_dist.get("Pass", 0)
        return {"total": total, "accuracy": acc_dist, "actual_result": res_dist,
                "passed": passed, "failed": res_dist.get("Fail", 0),
                "pass_rate": round(passed / total * 100, 1) if total > 0 else 0.0}
    return _db.compute_stats(job_id)


# ---------------------------------------------------------------------------
# POST /api/reload
# ---------------------------------------------------------------------------

@app.post("/api/reload")
async def reload_result(
    input_file: UploadFile = File(...),
    tester: str = Form(""),
):
    ext = Path(input_file.filename or "").suffix.lower()
    if ext not in {".xlsx", ".xlsm", ".xls"}:
        raise HTTPException(400, "Chỉ hỗ trợ file Excel .xlsx/.xlsm/.xls để reload")

    job_id = uuid.uuid4().hex
    temp_dir = Path(tempfile.mkdtemp(prefix="reload_"))
    input_path = temp_dir / f"input{ext}"
    try:
        input_path.write_bytes(await input_file.read())
    finally:
        await input_file.close()

    try:
        df = pd.read_excel(input_path)
    except Exception as exc:
        _safe_remove(temp_dir)
        raise HTTPException(400, f"Không đọc được file Excel: {exc}") from exc

    output_path = OUTPUT_DIR / f"chat_test_result_{job_id}.xlsx"
    shutil.copy(input_path, output_path)
    _safe_remove(temp_dir)

    _db.upsert_job(
        job_id,
        job_type="reload",
        status="done",
        output_path=str(output_path),
        tester=tester,
        processed=len(df),
        total=len(df),
        message=f"Đã tải lên {len(df)} câu từ file",
    )

    def cell(row: Any, col: str) -> str:
        v = row.get(col, "")
        return "" if pd.isna(v) else str(v).strip()

    for idx, row in df.iterrows():
        _db.upsert_row(
            job_id=job_id,
            excel_row=int(idx) + 2,
            stt=int(idx) + 1,
            question=cell(row, "Câu hỏi"),
            expected_answer=cell(row, "Câu trả lời chuẩn"),
            actual_output=cell(row, "Kết quả đầu ra thực tế (API)"),
            accuracy=cell(row, "Độ chính xác"),
            actual_result=cell(row, "Kết quả thực tế"),
            processing_time=cell(row, "Thời gian xử lý"),
            note=cell(row, "Ghi chú câu trả lời thực tế"),
            data_type=cell(row, "Loại dữ liệu"),
        )

    # Register in memory so download endpoint works
    with JOBS_LOCK:
        JOBS[job_id] = {
            "status": "done",
            "message": f"Reload {len(df)} câu",
            "processed": len(df),
            "total": len(df),
            "error": "",
            "temp_dir": temp_dir,
            "input_path": input_path,
            "output_path": output_path,
        }

    return JSONResponse({"job_id": job_id, "total": len(df)})


# ---------------------------------------------------------------------------
# GET /assets  &  GET /api/view/{job_id}  &  POST /run-test
# ---------------------------------------------------------------------------

@app.get("/assets/{asset_path:path}")
def serve_asset(asset_path: str):
    normalized = Path(asset_path).as_posix().lstrip("/")
    candidate = (BASE_DIR / normalized).resolve()
    try:
        candidate.relative_to(BASE_DIR)
    except ValueError as exc:
        raise HTTPException(400, "Đường dẫn ảnh không hợp lệ") from exc
    if not candidate.exists() or not candidate.is_file():
        raise HTTPException(404, "Không tìm thấy ảnh")
    return FileResponse(str(candidate))


@app.get("/api/view/{job_id}", response_class=HTMLResponse)
def view_result(job_id: str):
    return f"""<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <title>Review {job_id}</title>
  <style>
    body{{font-family:"Segoe UI",sans-serif;margin:0;background:#f4f7fb;color:#14243b;}}
    .wrap{{max-width:980px;margin:20px auto;padding:0 12px;}}
    .top{{background:linear-gradient(120deg,#0f4da0,#0d8db6);color:white;border-radius:14px;padding:16px;}}
    .card{{margin-top:12px;background:white;border:1px solid #dde6f0;border-radius:12px;}}
    .card.pending{{border-left:6px solid #f59e0b;background:#fffaf2;}}
    .card.saved{{border-left:6px solid #16a34a;background:#f3fff8;}}
    .card>summary{{list-style:none;cursor:pointer;padding:12px 14px;display:flex;align-items:center;gap:10px;}}
    .card>summary::-webkit-details-marker{{display:none;}}
    .caret{{width:10px;height:10px;border-right:2px solid #4c5f79;border-bottom:2px solid #4c5f79;transform:rotate(-45deg);transition:transform .2s ease;}}
    details[open]>summary .caret{{transform:rotate(45deg);}}
    .card-q{{margin:0;font-size:15px;font-weight:600;flex:1;color:#112640;}}
    .card-content{{border-top:1px solid #e3e9f3;padding:12px 14px 14px;}}
    .lbl{{font-size:12px;color:#5d6b7b;font-weight:600;margin:0 0 4px;}}
    .answer{{line-height:1.55;font-size:14px;}}
    .answer strong{{color:#0e3f7f;}}
    .rev-grid{{display:grid;grid-template-columns:repeat(2,minmax(160px,1fr));gap:10px;margin-top:12px;}}
    .rev-grid label{{font-size:12px;color:#5d6b7b;display:grid;gap:4px;}}
    .rev-grid select{{padding:8px;border:1px solid #d3dceb;border-radius:8px;}}
    .note-wrap{{margin-top:10px;}}
    .note-wrap label{{font-size:12px;color:#5d6b7b;display:grid;gap:4px;}}
    .note-wrap textarea{{width:100%;min-height:78px;resize:vertical;padding:8px;border:1px solid #d3dceb;border-radius:8px;font-family:inherit;font-size:13px;}}
    .save-btn{{margin-top:10px;padding:8px 12px;border:0;border-radius:8px;background:#1368ce;color:#fff;cursor:pointer;}}
    .save-btn:disabled{{opacity:.5;cursor:not-allowed;}}
    .saved{{margin-left:8px;font-size:12px;color:#1d9f5a;}}
    .toolbar{{margin-top:12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;}}
    .pill{{font-size:12px;padding:4px 8px;border-radius:999px;background:#e8eef7;color:#39506d;}}
    .state-badge{{font-size:11px;padding:2px 8px;border-radius:999px;}}
    .state-badge.pending{{background:#fff1d6;color:#9a6700;}}
    .state-badge.saved{{background:#d9f7e5;color:#116b37;}}
    .bottom-actions{{margin:18px 0 26px;display:flex;gap:10px;}}
    .bottom-actions a{{text-decoration:none;color:#fff;background:#1d9f5a;padding:10px 14px;border-radius:8px;}}
    .bottom-actions a.disabled{{background:#a8b5c6;pointer-events:none;}}
  </style>
</head>
<body>
<main class="wrap">
  <header class="top">
    <h2 style="margin:0 0 4px;">Review kết quả realtime</h2>
    <small>Job ID: {job_id}</small>
    <div class="toolbar">
      <span class="pill" id="job-status">status: loading</span>
      <span class="pill" id="job-progress">0/0</span>
    </div>
  </header>
  <div id="cards"></div>
  <div id="empty" style="margin-top:16px;color:#5d6b7b;">Đang chờ dữ liệu...</div>
  <div class="bottom-actions">
    <a id="dl-link" class="disabled" href="/api/download/{job_id}">Tải Excel kết quả</a>
    <a href="/" style="background:#1368ce;">← Trang chính</a>
  </div>
</main>
<script>
const jobId = {job_id!r};
localStorage.setItem("onlytest_active_job_id", jobId);
const cardsEl = document.getElementById("cards");
const emptyEl = document.getElementById("empty");
const statusEl = document.getElementById("job-status");
const progressEl = document.getElementById("job-progress");
const dlLink = document.getElementById("dl-link");
let pollTimer = null, isSaving = false;
let accuracyOptions = [], resultOptions = [];
const expandedRows = new Set();
const savedKey = "review_saved_" + jobId;
const savedRows = new Set(JSON.parse(localStorage.getItem(savedKey)||"[]").map(Number).filter(isFinite));

function optHtml(options, selected) {{
  const norm = options.includes(selected) ? selected : '__none__';
  return ['<option value="__none__"'+(norm==='__none__'?' selected':'')+'>-- Chọn --</option>',
    ...options.map(o=>'<option value="'+o+'"'+(o===selected?' selected':'')+'>'+o+'</option>')
  ].join('');
}}
function esc(v){{return String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}}
function setRowState(er,state){{
  const c=document.getElementById('card-'+er),b=document.getElementById('state-'+er);
  if(!c||!b)return;
  c.classList.remove('pending','saved');b.classList.remove('pending','saved');
  c.classList.add(state);b.classList.add(state);
  b.textContent=state==='saved'?'Đã lưu':'Chưa lưu';
}}
function markDirty(er){{
  savedRows.delete(Number(er));
  localStorage.setItem(savedKey,JSON.stringify([...savedRows]));
  setRowState(Number(er),'pending');
}}
async function saveRow(er){{
  isSaving=true;
  const rs=document.getElementById('result-'+er),as=document.getElementById('accuracy-'+er),ni=document.getElementById('note-'+er),st=document.getElementById('saved-'+er);
  st.textContent='Đang lưu...';
  try{{
    const r=await fetch('/api/review/'+jobId+'/'+er,{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{actual_result:rs.value==='__none__'?'':rs.value,accuracy:as.value==='__none__'?'':as.value,note:ni?ni.value:''}})}});
    const d=await r.json();
    if(!r.ok)throw new Error(d.detail||'Lưu thất bại');
    savedRows.add(Number(er));localStorage.setItem(savedKey,JSON.stringify([...savedRows]));
    setRowState(Number(er),'saved');st.textContent='Đã lưu';
    const det=document.getElementById('card-'+er);
    if(det&&det.open){{det.open=false;expandedRows.delete(Number(er));}}
  }}catch(e){{st.textContent=String(e.message||e);setRowState(Number(er),'pending');}}
  finally{{isSaving=false;}}
}}
function renderRows(rows){{
  expandedRows.clear();
  document.querySelectorAll('details.card[open]').forEach(d=>{{const r=Number(d.dataset.row||0);if(r)expandedRows.add(r);}});
  if(!rows.length){{cardsEl.innerHTML='';emptyEl.style.display='block';return;}}
  emptyEl.style.display='none';
  cardsEl.innerHTML=rows.map(row=>`
    <details data-row="${{row.excel_row}}" id="card-${{row.excel_row}}" class="card ${{savedRows.has(Number(row.excel_row))?'saved':'pending'}}" ${{expandedRows.has(Number(row.excel_row))?'open':''}} ontoggle="if(this.open)expandedRows.add(${{row.excel_row}});else expandedRows.delete(${{row.excel_row}})">
      <summary>
        <span class="caret"></span>
        <span style="font-size:11px;color:#5d6b7b;min-width:28px;">#${{row.stt||row.excel_row}}</span>
        <p class="card-q">${{esc(row.question||'')}}</p>
        <span id="state-${{row.excel_row}}" class="state-badge ${{savedRows.has(Number(row.excel_row))?'saved':'pending'}}">${{savedRows.has(Number(row.excel_row))?'Đã lưu':'Chưa lưu'}}</span>
      </summary>
      <div class="card-content">
        <p class="lbl">Câu hỏi</p><h3 style="margin:0 0 8px;font-size:16px;">${{esc(row.question||'')}}</h3>
        <p class="lbl">Câu trả lời</p><div class="answer">${{row.answer_html||''}}</div>
        <div class="rev-grid">
          <label>Kết quả thực tế<select id="result-${{row.excel_row}}" onchange="markDirty(${{row.excel_row}})">${{optHtml(resultOptions,row.actual_result||'')}}</select></label>
          <label>Độ chính xác<select id="accuracy-${{row.excel_row}}" onchange="markDirty(${{row.excel_row}})">${{optHtml(accuracyOptions,row.accuracy||'')}}</select></label>
        </div>
        <div class="note-wrap"><label>Ghi chú<textarea id="note-${{row.excel_row}}" oninput="markDirty(${{row.excel_row}})" placeholder="Nhập ghi chú...">${{esc(row.note||'')}}</textarea></label></div>
        <button class="save-btn" onclick="saveRow(${{row.excel_row}})">Lưu đánh giá</button>
        <span id="saved-${{row.excel_row}}" class="saved"></span>
      </div>
    </details>`).join('');
}}
async function fetchReview(){{
  try{{
    const r=await fetch('/api/review/'+jobId);
    const d=await r.json();
    if(!r.ok)throw new Error(d.detail||'Lỗi');
    accuracyOptions=d.accuracy_options||accuracyOptions;
    resultOptions=d.actual_result_options||resultOptions;
    statusEl.textContent='status: '+d.status;
    progressEl.textContent=(d.processed||0)+'/'+(d.total||0);
    if(d.status==='done')dlLink.classList.remove('disabled');
    const ae=document.activeElement;
    const editing=ae&&(ae.tagName==='SELECT'||ae.tagName==='TEXTAREA'||ae.tagName==='BUTTON');
    if(!isSaving&&!editing)renderRows(d.rows||[]);
    if(d.status==='running'||d.status==='queued')pollTimer=setTimeout(fetchReview,2000);
  }}catch(e){{emptyEl.textContent=String(e.message||e);pollTimer=setTimeout(fetchReview,2000);}}
}}
fetchReview();
window.saveRow=saveRow;window.markDirty=markDirty;
</script>
</body>
</html>
"""


@app.post("/run-test")
async def run_test_compat(
    background_tasks: BackgroundTasks,
    input_file: UploadFile = File(...),
    question_column: str = Form("question"),
    expected_answer_column: str = Form("expected_answer"),
    input_sheet_name: str = Form(""),
    data_type: str = Form("HDSD"),
    tester: str = Form(""),
    accuracy_default: str = Form(""),
    batch_size: int = Form(20),
    save_progress_each_batch: bool = Form(True),
    chatbot_url: str = Form(""),
    agent_id: str = Form(""),
):
    if batch_size <= 0:
        raise HTTPException(400, "batch_size phải > 0")

    ext = Path(input_file.filename or "").suffix.lower()
    if ext not in {".xlsx", ".xlsm", ".xls", ".csv"}:
        raise HTTPException(400, "Chỉ hỗ trợ .xlsx/.xlsm/.xls/.csv")

    temp_dir = Path(tempfile.mkdtemp(prefix="compat_"))
    input_path = temp_dir / f"input{ext}"
    output_path = OUTPUT_DIR / (
        f"chat_test_result_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:8]}.xlsx"
    )

    try:
        input_path.write_bytes(await input_file.read())
        await asyncio.to_thread(
            run_questions_from_file,
            input_path=str(input_path),
            question_column=question_column.strip() or "question",
            expected_answer_column=expected_answer_column.strip() or "expected_answer",
            input_sheet_name=input_sheet_name.strip() or 0,
            output_excel_path=str(output_path),
            data_type=data_type,
            tester=tester,
            accuracy_default=accuracy_default,
            append=False,
            batch_size=batch_size,
            save_progress_each_batch=save_progress_each_batch,
            base_url=chatbot_url.strip() or None,
            agent_id=agent_id.strip() or None,
        )
    except Exception as exc:
        _safe_remove(temp_dir)
        raise HTTPException(400, str(exc)) from exc
    finally:
        await input_file.close()

    background_tasks.add_task(_safe_remove, temp_dir)
    return FileResponse(str(output_path),
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename=output_path.name)
