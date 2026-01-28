from __future__ import annotations

import io
import os
import secrets
import zipfile
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from app.xls_nfa import (
    FIELD_CONDITION,
    FIELD_LOCATION,
    FIELD_READY,
    FIELD_RESPONSIBLE,
    FIELD_SERIAL,
    FIELD_USER,
    FIELD_YEAR,
    apply_updates_xls,
    iter_nfa_rows,
)


@dataclass
class Session:
    files: Dict[str, bytes] = field(default_factory=dict)  # filename -> bytes
    rows: Dict[str, List[Dict]] = field(default_factory=dict)  # filename -> parsed rows
    updates_main: Dict[str, Dict[int, Dict[str, str]]] = field(default_factory=dict)  # filename -> row -> field -> value
    updates_status: Dict[str, Dict[int, Dict[str, str]]] = field(default_factory=dict)  # filename -> row -> field -> value


SESSIONS: Dict[str, Session] = {}


app = FastAPI(title="XLS NFA filler", version="0.1.0")

static_dir = os.path.join(os.path.dirname(__file__), "static")
app.mount("/static", StaticFiles(directory=static_dir), name="static")


FIELDS = [FIELD_YEAR, FIELD_SERIAL, FIELD_CONDITION, FIELD_LOCATION, FIELD_READY, FIELD_RESPONSIBLE, FIELD_USER]


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    with open(os.path.join(static_dir, "index.html"), "r", encoding="utf-8") as f:
        return f.read()


@app.post("/api/upload_zip")
async def upload_zip(file: UploadFile = File(...)) -> JSONResponse:
    if not file.filename.lower().endswith(".zip"):
        raise HTTPException(400, "Upload a .zip containing .xls files")
    data = await file.read()
    z = zipfile.ZipFile(io.BytesIO(data))
    session = Session()
    for info in z.infolist():
        if info.is_dir():
            continue
        name = info.filename
        if not name.lower().endswith(".xls"):
            continue
        base = os.path.basename(name)
        session.files[base] = z.read(info)
    if not session.files:
        raise HTTPException(400, "No .xls files found inside the zip")

    # parse rows
    for fname, b in session.files.items():
        import xlrd

        book = xlrd.open_workbook(file_contents=b)
        session.rows[fname] = iter_nfa_rows(book)
        session.updates_main[fname] = {}
        session.updates_status[fname] = {}

    sid = secrets.token_urlsafe(16)
    SESSIONS[sid] = session
    return JSONResponse({"session_id": sid, "files": sorted(session.files.keys())})


@app.post("/api/upload_files")
async def upload_files(files: List[UploadFile] = File(...)) -> JSONResponse:
    """
    Upload multiple .xls files directly (without zip).
    """
    if not files:
        raise HTTPException(400, "No files")
    session = Session()
    for f in files:
        if not f.filename.lower().endswith(".xls"):
            continue
        data = await f.read()
        base = os.path.basename(f.filename)
        # avoid collisions
        if base in session.files:
            stem, ext = os.path.splitext(base)
            i = 2
            while f"{stem} ({i}){ext}" in session.files:
                i += 1
            base = f"{stem} ({i}){ext}"
        session.files[base] = data
    if not session.files:
        raise HTTPException(400, "No .xls files uploaded")

    for fname, b in session.files.items():
        import xlrd

        book = xlrd.open_workbook(file_contents=b)
        session.rows[fname] = iter_nfa_rows(book)
        session.updates_main[fname] = {}
        session.updates_status[fname] = {}

    sid = secrets.token_urlsafe(16)
    SESSIONS[sid] = session
    return JSONResponse({"session_id": sid, "files": sorted(session.files.keys())})


@app.get("/api/files")
def list_files(session_id: str) -> JSONResponse:
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")
    return JSONResponse({"files": sorted(s.files.keys())})


@app.get("/api/file_rows")
def file_rows(session_id: str, filename: str) -> JSONResponse:
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")
    if filename not in s.files:
        raise HTTPException(404, "Unknown file")
    rows = s.rows.get(filename, [])
    # overlay updates into returned rows
    out = []
    for r in rows:
        rr = dict(r)
        # overlay updates from both tables
        rim = rr.get("row_index_main")
        ris = rr.get("row_index_status")
        if rim is not None:
            u = s.updates_main.get(filename, {}).get(rim)
            if u:
                rr.update(u)
        if ris is not None:
            u = s.updates_status.get(filename, {}).get(ris)
            if u:
                # map internal status->ready
                if "status" in u and "ready" not in u:
                    rr["ready"] = u["status"]
                rr.update({k: v for k, v in u.items() if k != "status"})
        out.append(rr)
    return JSONResponse({"filename": filename, "rows": out, "fields": FIELDS})


@app.get("/api/all_rows")
def all_rows(session_id: str) -> JSONResponse:
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")
    out = {}
    for filename in sorted(s.files.keys()):
        rows = s.rows.get(filename, [])
        merged = []
        for r in rows:
            rr = dict(r)
            rim = rr.get("row_index_main")
            ris = rr.get("row_index_status")
            if rim is not None:
                u = s.updates_main.get(filename, {}).get(rim)
                if u:
                    rr.update(u)
            if ris is not None:
                u = s.updates_status.get(filename, {}).get(ris)
                if u:
                    if "status" in u and "ready" not in u:
                        rr["ready"] = u["status"]
                    rr.update({k: v for k, v in u.items() if k != "status"})
            merged.append(rr)
        out[filename] = merged
    return JSONResponse({"files": sorted(s.files.keys()), "fields": FIELDS, "rows_by_file": out})


@app.post("/api/update_cell")
async def update_cell(
    session_id: str = Form(...),
    filename: str = Form(...),
    row_index: int = Form(...),
    field: str = Form(...),
    value: str = Form(""),
) -> JSONResponse:
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")
    if filename not in s.files:
        raise HTTPException(404, "Unknown file")
    if field not in FIELDS:
        raise HTTPException(400, "Unknown field")
    # Route field to the correct table:
    # - main table: year/serial/condition/location
    # - status table: ready/responsible/user
    main_fields = {FIELD_YEAR, FIELD_SERIAL, FIELD_CONDITION, FIELD_LOCATION}
    status_fields = {FIELD_READY, FIELD_RESPONSIBLE, FIELD_USER}
    if field in main_fields:
        s.updates_main.setdefault(filename, {}).setdefault(row_index, {})[field] = value
    elif field in status_fields:
        # 'ready' maps to internal 'status' column in the status table
        if field == FIELD_READY:
            s.updates_status.setdefault(filename, {}).setdefault(row_index, {})["status"] = value
        else:
            s.updates_status.setdefault(filename, {}).setdefault(row_index, {})[field] = value
    else:
        raise HTTPException(400, "Unsupported field")
    return JSONResponse({"ok": True})


@app.post("/api/apply_defaults")
async def apply_defaults(
    session_id: str = Form(...),
    serial: Optional[str] = Form(None),
    year: Optional[str] = Form(None),
    condition: Optional[str] = Form(None),
    location: Optional[str] = Form(None),
    ready: Optional[str] = Form(None),
    responsible: Optional[str] = Form(None),
    user: Optional[str] = Form(None),
) -> JSONResponse:
    """
    Convenience: set same values for all rows across all files (serial stays per-row).
    """
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")
    defaults = {
        FIELD_SERIAL: serial,
        FIELD_YEAR: year,
        FIELD_CONDITION: condition,
        FIELD_LOCATION: location,
        FIELD_READY: ready,
        FIELD_RESPONSIBLE: responsible,
        FIELD_USER: user,
    }
    defaults = {k: v for k, v in defaults.items() if v is not None}
    for fname, rows in s.rows.items():
        for r in rows:
            # apply to each underlying table row index if present
            rim = r.get("row_index_main")
            ris = r.get("row_index_status")
            if rim is not None:
                d_main = {k: v for k, v in defaults.items() if k in {FIELD_YEAR, FIELD_SERIAL, FIELD_CONDITION, FIELD_LOCATION}}
                if d_main:
                    s.updates_main.setdefault(fname, {}).setdefault(rim, {}).update(d_main)
            if ris is not None:
                d_status = {k: v for k, v in defaults.items() if k in {FIELD_READY, FIELD_RESPONSIBLE, FIELD_USER}}
                if d_status:
                    if FIELD_READY in d_status:
                        d_status = dict(d_status)
                        d_status["status"] = d_status.pop(FIELD_READY)
                    s.updates_status.setdefault(fname, {}).setdefault(ris, {}).update(d_status)
    return JSONResponse({"ok": True, "applied": list(defaults.keys())})


@app.get("/api/download_zip")
def download_zip(session_id: str) -> StreamingResponse:
    s = SESSIONS.get(session_id)
    if not s:
        raise HTTPException(404, "Unknown session")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for fname, original in s.files.items():
            updated = apply_updates_xls(
                original,
                s.updates_main.get(fname, {}),
                s.updates_status.get(fname, {}),
            )
            z.writestr(fname, updated)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": "attachment; filename=filled_xls.zip"},
    )

