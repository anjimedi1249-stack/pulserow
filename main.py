import os
import re
import time
import hashlib
import sqlite3
import shutil
from datetime import datetime
from typing import Any, List, Optional

import openpyxl
from pptx import Presentation
from pptx.util import Pt
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, Response
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

try:
    from python_calamine import CalamineWorkbook
    HAS_CALAMINE = True
except ImportError:
    HAS_CALAMINE = False

app = FastAPI(title="PulseRow Desktop & Cloud Engine")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

STORAGE_DIR = "workspaces"
os.makedirs(STORAGE_DIR, exist_ok=True)
USERS_DB = os.path.join(STORAGE_DIR, "users_auth.db")


def init_users_db():
    conn = sqlite3.connect(USERS_DB)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            provider TEXT DEFAULT 'email',
            plan TEXT DEFAULT 'Starter (Free)',
            created_at TEXT
        )
    """)
    conn.commit()
    conn.close()


init_users_db()


def hash_pw(pw: str) -> str:
    return hashlib.sha256(pw.encode("utf-8")).hexdigest()


def clean_numeric_fast(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val).strip()
    if not text:
        return None
    if text[0] in ("₹", "$", "€"):
        text = text[1:].strip()
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def get_db_path(project_id: str) -> str:
    safe_id = re.sub(r"[^a-zA-Z0-9_-]", "", project_id)
    return os.path.join(STORAGE_DIR, f"{safe_id}.prow")


def col_letters_list(count: int = 26) -> List[str]:
    return [chr(65 + i) for i in range(count)]


def ensure_aux_tables(cur: sqlite3.Cursor):
    """Ensures pr_sheets and pr_styles exist on every .prow workbook."""
    cur.execute("CREATE TABLE IF NOT EXISTS pr_sheets (sheet_idx INTEGER, sheet_name TEXT UNIQUE)")
    cur.execute("SELECT COUNT(*) FROM pr_sheets")
    if cur.fetchone()[0] == 0:
        cur.execute("SELECT DISTINCT Sheet_Tab FROM pr_grid WHERE Sheet_Tab IS NOT NULL AND Sheet_Tab != ''")
        existing = [r[0] for r in cur.fetchall()] or ["Sheet1"]
        for idx, sname in enumerate(existing):
            cur.execute("INSERT OR IGNORE INTO pr_sheets VALUES (?, ?)", (idx, sname))

    cur.execute("""
        CREATE TABLE IF NOT EXISTS pr_styles (
            row_id INTEGER,
            col_name TEXT,
            bg_color TEXT DEFAULT '',
            text_color TEXT DEFAULT '',
            border_css TEXT DEFAULT '',
            bold INTEGER DEFAULT 0,
            italic INTEGER DEFAULT 0,
            underline INTEGER DEFAULT 0,
            align TEXT DEFAULT '',
            PRIMARY KEY (row_id, col_name)
        )
    """)


def ensure_default_book() -> str:
    default_id = "book1"
    db_path = get_db_path(default_id)
    if not os.path.exists(db_path):
        create_blank_db(default_id, col_letters_list(26), 50)
    return default_id


def create_blank_db(project_id: str, headers: List[str], initial_rows: int = 50):
    db_path = get_db_path(project_id)
    if os.path.exists(db_path):
        os.remove(db_path)

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("PRAGMA journal_mode = WAL;")
    cur.execute("CREATE TABLE pr_meta (col_idx INTEGER, col_name TEXT)")
    for i, h in enumerate(headers):
        cur.execute("INSERT INTO pr_meta VALUES (?, ?)", (i, h))

    col_defs = ['"id" INTEGER PRIMARY KEY AUTOINCREMENT', '"Sheet_Tab" TEXT']
    for h in headers:
        col_defs.append(f'"{h}" TEXT')
        col_defs.append(f'"{h}__num" REAL')

    cur.execute(f"CREATE TABLE pr_grid ({', '.join(col_defs)})")
    ensure_aux_tables(cur)

    rows_to_insert = [("Sheet1",) for _ in range(max(1, min(initial_rows, 500)))]
    cur.executemany('INSERT INTO pr_grid ("Sheet_Tab") VALUES (?)', rows_to_insert)
    cur.execute('CREATE INDEX idx_sheet_tab ON pr_grid("Sheet_Tab")')
    conn.commit()
    conn.close()


# --- PYDANTIC MODELS ---
class RegisterRequest(BaseModel):
    full_name: str
    email: str
    password: str


class LoginRequest(BaseModel):
    email: str
    password: str


class GoogleAuthRequest(BaseModel):
    email: str
    full_name: str = ""


class PlanUpgradeRequest(BaseModel):
    email: str
    plan: str


class CellUpdate(BaseModel):
    project_id: str
    row_id: int
    column_name: str
    new_value: str


class StyleCellItem(BaseModel):
    row_id: int
    column_name: str
    bg_color: Optional[str] = None
    text_color: Optional[str] = None
    border_css: Optional[str] = None
    bold: Optional[int] = None
    italic: Optional[int] = None
    underline: Optional[int] = None
    align: Optional[str] = None


class StyleUpdateRequest(BaseModel):
    project_id: str
    items: List[StyleCellItem]


class BatchCellItem(BaseModel):
    row_id: int
    column_name: str
    new_value: str


class BatchUpdateRequest(BaseModel):
    project_id: str
    updates: List[BatchCellItem]


class NewWorkbookRequest(BaseModel):
    project_name: str
    columns: List[str] = []
    initial_rows: int = 50


class SaveAsRequest(BaseModel):
    source_project_id: str
    new_project_name: str


class AddColumnRequest(BaseModel):
    project_id: str
    column_name: str


class AddSheetRequest(BaseModel):
    project_id: str
    sheet_name: str = ""
    initial_rows: int = 30


class RenameSheetRequest(BaseModel):
    project_id: str
    old_name: str
    new_name: str


class FormulaApplyRequest(BaseModel):
    project_id: str
    target_column: str
    source_col_a: str
    operator: str
    operand_b: str


# --- AUTH & SUBSCRIPTION ROUTES ---
@app.post("/api/auth/register")
def register_user(payload: RegisterRequest):
    email = payload.email.strip().lower()
    if not email or "@" not in email:
        raise HTTPException(status_code=400, detail="Enter a valid email address")
    if len(payload.password) < 4:
        raise HTTPException(status_code=400, detail="Password must be at least 4 characters")

    conn = sqlite3.connect(USERS_DB)
    cur = conn.cursor()
    try:
        cur.execute(
            "INSERT INTO users (full_name, email, password_hash, provider, plan, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (payload.full_name.strip() or email.split("@")[0], email, hash_pw(payload.password), "email", "Starter (Free)", datetime.now().isoformat())
        )
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        raise HTTPException(status_code=400, detail="Account already exists. Please Sign In.")
    conn.close()
    return {"status": "ok", "user": {"full_name": payload.full_name.strip() or email.split("@")[0], "email": email, "plan": "Starter (Free)", "provider": "email"}}


@app.post("/api/auth/login")
def login_user(payload: LoginRequest):
    email = payload.email.strip().lower()
    conn = sqlite3.connect(USERS_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE email = ?", (email,))
    user = cur.fetchone()
    conn.close()

    if not user or user["password_hash"] != hash_pw(payload.password):
        raise HTTPException(status_code=401, detail="Invalid email or password")

    return {"status": "ok", "user": {"full_name": user["full_name"], "email": user["email"], "plan": user["plan"], "provider": user["provider"]}}


@app.post("/api/auth/google")
def google_login(payload: GoogleAuthRequest):
    email = payload.email.strip().lower()
    if not email or "@" not in email:
        raise HTTPException(status_code=400, detail="Enter a valid Gmail address")

    name = payload.full_name.strip() or email.split("@")[0].replace(".", " ").title()
    conn = sqlite3.connect(USERS_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE email = ?", (email,))
    user = cur.fetchone()

    if not user:
        cur.execute(
            "INSERT INTO users (full_name, email, password_hash, provider, plan, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (name, email, "GOOGLE_OAUTH", "gmail", "Starter (Free)", datetime.now().isoformat())
        )
        conn.commit()
        plan = "Starter (Free)"
    else:
        name = user["full_name"]
        plan = user["plan"]

    conn.close()
    return {"status": "ok", "user": {"full_name": name, "email": email, "plan": plan, "provider": "gmail"}}


@app.post("/api/auth/upgrade-plan")
def upgrade_plan(payload: PlanUpgradeRequest):
    conn = sqlite3.connect(USERS_DB)
    cur = conn.cursor()
    cur.execute("UPDATE users SET plan = ? WHERE email = ?", (payload.plan, payload.email.strip().lower()))
    conn.commit()
    conn.close()
    return {"status": "upgraded", "plan": payload.plan}


# --- DESKTOP APP DOWNLOAD LAUNCHERS (WINDOWS & MACOS) ---
@app.get("/api/download/windows")
def download_windows_installer():
    bat_script = """@echo off
title PulseRow Desktop for Windows
echo Launching PulseRow Desktop Engine...
start "" msedge --app="https://pulserow.onrender.com/?desktop=1" || start "" chrome --app="https://pulserow.onrender.com/?desktop=1"
exit
"""
    return Response(
        content=bat_script,
        media_type="application/octet-stream",
        headers={"Content-Disposition": 'attachment; filename="PulseRow_Windows_Setup.bat"'}
    )


@app.get("/api/download/mac")
def download_mac_installer():
    sh_script = """#!/bin/bash
open -na "Google Chrome" --args --app="https://pulserow.onrender.com/?desktop=1" || open "https://pulserow.onrender.com/?desktop=1"
"""
    return Response(
        content=sh_script,
        media_type="application/octet-stream",
        headers={"Content-Disposition": 'attachment; filename="PulseRow_macOS_Installer.command"'}
    )


# --- CORE WORKBOOK & GRID ROUTES ---
@app.get("/", response_class=HTMLResponse)
def serve_ui():
    ensure_default_book()
    with open("frontend/index.html", "r", encoding="utf-8") as f:
        return f.read()


@app.get("/manifest.json")
def get_manifest():
    return {
        "name": "PulseRow Operational Grid",
        "short_name": "PulseRow",
        "description": "High-Speed Operational Spreadsheet & Ledger Engine for Windows & macOS",
        "start_url": "/?desktop=1",
        "display": "standalone",
        "background_color": "#ffffff",
        "theme_color": "#107c41",
        "icons": [
            {
                "src": "https://cdn-icons-png.flaticon.com/512/2965/2965327.png",
                "sizes": "512x512",
                "type": "image/png",
                "purpose": "any maskable"
            }
        ]
    }


@app.get("/sw.js")
def get_service_worker():
    js_code = """
    self.addEventListener('install', (e) => self.skipWaiting());
    self.addEventListener('activate', (e) => e.waitUntil(clients.claim()));
    self.addEventListener('fetch', (e) => {
      e.respondWith(fetch(e.request).catch(() => caches.match(e.request)));
    });
    """
    return HTMLResponse(content=js_code, media_type="application/javascript")


@app.get("/api/workspaces")
def list_workspaces():
    ensure_default_book()
    files = []
    for fname in sorted(os.listdir(STORAGE_DIR)):
        if fname.endswith(".prow"):
            fpath = os.path.join(STORAGE_DIR, fname)
            size_kb = round(os.path.getsize(fpath) / 1024, 1)
            files.append({
                "project_id": fname[:-5],
                "filename": fname,
                "size_kb": size_kb
            })
    return {"workspaces": files}


@app.post("/api/create-new")
def create_new_workbook(payload: NewWorkbookRequest):
    project_id = re.sub(r"[^a-zA-Z0-9_-]", "_", payload.project_name.strip().lower())
    if not project_id:
        project_id = f"book_{int(time.time())}"

    raw_cols = [c.strip() for c in payload.columns if c.strip()]
    if not raw_cols:
        raw_cols = col_letters_list(26)

    headers = []
    seen = {}
    for h in raw_cols:
        clean_h = re.sub(r"\s+", "_", h)
        if clean_h in seen:
            seen[clean_h] += 1
            clean_h = f"{clean_h}_{seen[clean_h]}"
        else:
            seen[clean_h] = 1
        headers.append(clean_h)

    create_blank_db(project_id, headers, payload.initial_rows)

    return {
        "status": "created",
        "project_id": project_id,
        "file_created": f"{project_id}.prow",
        "total_rows": payload.initial_rows
    }


@app.post("/api/save-as")
def save_as_workbook(payload: SaveAsRequest):
    src_path = get_db_path(payload.source_project_id)
    if not os.path.exists(src_path):
        raise HTTPException(status_code=404, detail="Source workspace not found")

    new_id = re.sub(r"[^a-zA-Z0-9_-]", "_", payload.new_project_name.strip().lower())
    if not new_id:
        raise HTTPException(status_code=400, detail="Enter a valid file name")

    dst_path = get_db_path(new_id)
    if src_path != dst_path:
        shutil.copy2(src_path, dst_path)

    return {
        "status": "saved",
        "project_id": new_id,
        "file_created": f"{new_id}.prow"
    }


@app.post("/api/add-sheet")
def add_sheet(payload: AddSheetRequest):
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Workspace not found")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    ensure_aux_tables(cur)

    cur.execute("SELECT sheet_name FROM pr_sheets ORDER BY sheet_idx")
    existing = [r[0] for r in cur.fetchall()]

    new_name = payload.sheet_name.strip()
    if not new_name:
        counter = len(existing) + 1
        while f"Sheet{counter}" in existing:
            counter += 1
        new_name = f"Sheet{counter}"
    elif new_name in existing:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Sheet '{new_name}' already exists")

    next_idx = len(existing)
    cur.execute("INSERT INTO pr_sheets VALUES (?, ?)", (next_idx, new_name))

    rows_to_insert = [(new_name,) for _ in range(max(1, min(payload.initial_rows, 500)))]
    cur.executemany('INSERT INTO pr_grid ("Sheet_Tab") VALUES (?)', rows_to_insert)

    conn.commit()
    conn.close()
    return {"status": "sheet_added", "sheet_name": new_name}


@app.post("/api/rename-sheet")
def rename_sheet(payload: RenameSheetRequest):
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Workspace not found")

    new_name = payload.new_name.strip()
    if not new_name:
        raise HTTPException(status_code=400, detail="Sheet name cannot be empty")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    ensure_aux_tables(cur)

    cur.execute("SELECT 1 FROM pr_sheets WHERE sheet_name = ?", (new_name,))
    if cur.fetchone():
        conn.close()
        raise HTTPException(status_code=400, detail="A sheet with that name already exists")

    cur.execute("UPDATE pr_sheets SET sheet_name = ? WHERE sheet_name = ?", (new_name, payload.old_name))
    cur.execute('UPDATE pr_grid SET "Sheet_Tab" = ? WHERE "Sheet_Tab" = ?', (new_name, payload.old_name))
    conn.commit()
    conn.close()
    return {"status": "renamed", "sheet_name": new_name}


@app.delete("/api/delete-sheet/{project_id}/{sheet_name}")
def delete_sheet(project_id: str, sheet_name: str):
    db_path = get_db_path(project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Workspace not found")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    ensure_aux_tables(cur)

    cur.execute("SELECT COUNT(*) FROM pr_sheets")
    if cur.fetchone()[0] <= 1:
        conn.close()
        raise HTTPException(status_code=400, detail="Cannot delete the only remaining sheet")

    cur.execute("DELETE FROM pr_sheets WHERE sheet_name = ?", (sheet_name,))
    cur.execute('DELETE FROM pr_grid WHERE "Sheet_Tab" = ?', (sheet_name,))
    conn.commit()
    conn.close()
    return {"status": "deleted"}


@app.post("/api/preview-excel")
async def preview_excel(file: UploadFile = File(...)):
    temp_path = os.path.join(STORAGE_DIR, f"temp_{file.filename}")
    with open(temp_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)

    if HAS_CALAMINE:
        wb = CalamineWorkbook.from_path(temp_path)
        sheet_names = wb.sheet_names
        rows_iter = wb.get_sheet_by_name(sheet_names[0]).to_python(skip_empty_area=False)
        preview_rows = []
        for idx, row in enumerate(rows_iter[:15], start=1):
            preview_rows.append({
                "row_num": idx,
                "cells": [str(c) if c is not None else "" for c in row[:12]]
            })
    else:
        wb = openpyxl.load_workbook(temp_path, data_only=True, read_only=True)
        sheet_names = wb.sheetnames
        first_sheet = wb[sheet_names[0]]
        preview_rows = []
        for idx, row in enumerate(first_sheet.iter_rows(max_row=15, values_only=True), start=1):
            preview_rows.append({
                "row_num": idx,
                "cells": [str(c) if c is not None else "" for c in row[:12]]
            })
        wb.close()

    return {
        "temp_filename": f"temp_{file.filename}",
        "sheets": sheet_names,
        "preview": preview_rows
    }


@app.post("/api/convert-to-prow")
async def convert_to_prow(
    temp_filename: str = Form(...),
    project_name: str = Form(...),
    header_row: int = Form(1)
):
    t0 = time.perf_counter()
    temp_path = os.path.join(STORAGE_DIR, temp_filename)
    if not os.path.exists(temp_path):
        raise HTTPException(status_code=404, detail="Uploaded file expired. Upload again.")

    project_id = re.sub(r"[^a-zA-Z0-9_-]", "_", project_name.lower())
    db_path = get_db_path(project_id)
    if os.path.exists(db_path):
        os.remove(db_path)

    sheets_data = []
    if HAS_CALAMINE:
        wb = CalamineWorkbook.from_path(temp_path)
        sheet_names = wb.sheet_names
        first_rows = wb.get_sheet_by_name(sheet_names[0]).to_python(skip_empty_area=False)
        raw_header_list = first_rows[header_row - 1] if len(first_rows) >= header_row else []
        for sname in sheet_names:
            rows_list = first_rows if sname == sheet_names[0] else wb.get_sheet_by_name(sname).to_python(skip_empty_area=False)
            sheets_data.append((sname, rows_list[header_row:]))
    else:
        wb = openpyxl.load_workbook(temp_path, data_only=True, read_only=True)
        sheet_names = wb.sheetnames
        raw_header_list = []
        for idx, row in enumerate(wb[sheet_names[0]].iter_rows(max_row=header_row, values_only=True), start=1):
            if idx == header_row:
                raw_header_list = list(row)
                break
        for sname in sheet_names:
            rows_list = [r for idx, r in enumerate(wb[sname].iter_rows(values_only=True), start=1) if idx > header_row]
            sheets_data.append((sname, rows_list))
        wb.close()

    raw_headers = [
        str(c).strip() if c is not None and str(c).strip() != "" else f"Col_{i+1}"
        for i, c in enumerate(raw_header_list)
    ]

    headers = []
    seen = {}
    for h in raw_headers:
        clean_h = re.sub(r"\s+", "_", h)
        if clean_h in seen:
            seen[clean_h] += 1
            clean_h = f"{clean_h}_{seen[clean_h]}"
        else:
            seen[clean_h] = 1
        headers.append(clean_h)

    num_cols = len(headers)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("PRAGMA journal_mode = OFF;")
    cur.execute("PRAGMA synchronous = OFF;")
    cur.execute("PRAGMA cache_size = -64000;")
    cur.execute("PRAGMA temp_store = MEMORY;")

    cur.execute("CREATE TABLE pr_meta (col_idx INTEGER, col_name TEXT)")
    cur.executemany("INSERT INTO pr_meta VALUES (?, ?)", list(enumerate(headers)))

    cur.execute("CREATE TABLE pr_sheets (sheet_idx INTEGER, sheet_name TEXT UNIQUE)")
    for idx, (sname, _) in enumerate(sheets_data):
        cur.execute("INSERT OR IGNORE INTO pr_sheets VALUES (?, ?)", (idx, sname))

    col_defs = ['"id" INTEGER PRIMARY KEY AUTOINCREMENT', '"Sheet_Tab" TEXT']
    for h in headers:
        col_defs.append(f'"{h}" TEXT')
        col_defs.append(f'"{h}__num" REAL')

    cur.execute(f"CREATE TABLE pr_grid ({', '.join(col_defs)})")
    ensure_aux_tables(cur)

    placeholders = ", ".join(["?"] * (1 + num_cols * 2))
    insert_sql = f"INSERT INTO pr_grid VALUES (NULL, {placeholders})"

    total_rows = 0
    batch = []
    clean_num = clean_numeric_fast

    for sheet_name, rows_iter in sheets_data:
        for row in rows_iter:
            if not row or not any(c is not None and c != "" for c in row):
                continue

            row_vals = [sheet_name]
            rlen = len(row)
            for i in range(num_cols):
                raw_cell = row[i] if i < rlen else None
                if raw_cell is None or raw_cell == "":
                    row_vals.append("")
                    row_vals.append(None)
                elif isinstance(raw_cell, (int, float)) and not isinstance(raw_cell, bool):
                    row_vals.append(str(raw_cell))
                    row_vals.append(float(raw_cell))
                else:
                    s = str(raw_cell).strip()
                    row_vals.append(s)
                    row_vals.append(clean_num(s))

            batch.append(row_vals)
            total_rows += 1

            if len(batch) >= 20000:
                cur.executemany(insert_sql, batch)
                batch.clear()

    if batch:
        cur.executemany(insert_sql, batch)

    cur.execute('CREATE INDEX idx_sheet_tab ON pr_grid("Sheet_Tab")')
    conn.commit()
    cur.execute("PRAGMA journal_mode = WAL;")
    cur.execute("PRAGMA synchronous = NORMAL;")
    conn.close()

    if os.path.exists(temp_path):
        os.remove(temp_path)

    elapsed = round(time.perf_counter() - t0, 2)
    return {
        "status": "success",
        "project_id": project_id,
        "file_created": f"{project_id}.prow",
        "sheets_merged": len(sheets_data),
        "total_rows": total_rows,
        "elapsed_sec": elapsed
    }


@app.get("/api/grid/{project_id}")
def load_grid(
    project_id: str,
    search: str = "",
    sheet: str = "",
    sort_col: str = "",
    sort_dir: str = "ASC",
    include_totals: bool = False,
    limit: int = 300
):
    t0 = time.perf_counter()
    db_path = get_db_path(project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Project not found")

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    ensure_aux_tables(cur)
    conn.commit()

    cur.execute("SELECT col_name FROM pr_meta ORDER BY col_idx")
    columns = [r["col_name"] for r in cur.fetchall()]

    cur.execute("SELECT sheet_name FROM pr_sheets ORDER BY sheet_idx")
    sheets = [r["sheet_name"] for r in cur.fetchall()]

    where_parts = []
    params = []

    if sheet.strip() and sheet.strip() != "ALL":
        where_parts.append('"Sheet_Tab" = ?')
        params.append(sheet.strip())

    if search.strip():
        like_clauses = [f'"{c}" LIKE ?' for c in columns]
        where_parts.append(f"({' OR '.join(like_clauses)})")
        params.extend([f"%{search.strip()}%"] * len(columns))

    where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
    cols_sql = ", ".join([f'"{c}"' for c in columns])

    order_sql = ""
    if sort_col in columns:
        direction = "DESC" if sort_dir.upper() == "DESC" else "ASC"
        order_sql = f'ORDER BY COALESCE("{sort_col}__num", "{sort_col}") {direction}'

    query = f'SELECT id, "Sheet_Tab", {cols_sql} FROM pr_grid {where_sql} {order_sql} LIMIT ?'
    cur.execute(query, params + [limit])
    rows = [dict(r) for r in cur.fetchall()]

    row_ids = [r["id"] for r in rows]
    styles_map = {}
    if row_ids:
        placeholders = ",".join(["?"] * len(row_ids))
        cur.execute(f"SELECT * FROM pr_styles WHERE row_id IN ({placeholders})", row_ids)
        for s in cur.fetchall():
            styles_map[f"{s['row_id']}:{s['col_name']}"] = dict(s)

    totals = {}
    if include_totals:
        for c in columns:
            cur.execute(f'SELECT SUM("{c}__num") as total FROM pr_grid {where_sql}', params)
            res = cur.fetchone()["total"]
            if res is not None:
                totals[c] = round(res, 2)

    cur.execute(f"SELECT COUNT(*) as cnt FROM pr_grid {where_sql}", params)
    filtered_count = cur.fetchone()["cnt"]

    cur.execute("SELECT COUNT(*) as cnt FROM pr_grid")
    total_count = cur.fetchone()["cnt"]
    conn.close()

    latency_ms = round((time.perf_counter() - t0) * 1000, 1)
    return {
        "columns": columns,
        "sheets": sheets,
        "rows": rows,
        "styles": styles_map,
        "totals": totals,
        "filtered_count": filtered_count,
        "total_count": total_count,
        "latency_ms": latency_ms
    }


@app.post("/api/update-cell")
def update_cell(payload: CellUpdate):
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Project not found")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()

    num_val = clean_numeric_fast(payload.new_value)
    cur.execute(
        f'UPDATE pr_grid SET "{payload.column_name}" = ?, "{payload.column_name}__num" = ? WHERE id = ?',
        (payload.new_value, num_val, payload.row_id)
    )

    conn.commit()
    conn.close()
    return {"status": "saved"}


@app.post("/api/update-styles")
def update_styles(payload: StyleUpdateRequest):
    """Persists custom box borders, background colors, text colors, and typography in .prow."""
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Project not found")

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    ensure_aux_tables(cur)

    for item in payload.items:
        cur.execute("SELECT * FROM pr_styles WHERE row_id = ? AND col_name = ?", (item.row_id, item.column_name))
        existing = cur.fetchone()
        bg = item.bg_color if item.bg_color is not None else (existing["bg_color"] if existing else "")
        tc = item.text_color if item.text_color is not None else (existing["text_color"] if existing else "")
        bd = item.border_css if item.border_css is not None else (existing["border_css"] if existing else "")
        bo = item.bold if item.bold is not None else (existing["bold"] if existing else 0)
        it = item.italic if item.italic is not None else (existing["italic"] if existing else 0)
        un = item.underline if item.underline is not None else (existing["underline"] if existing else 0)
        al = item.align if item.align is not None else (existing["align"] if existing else "")

        cur.execute("""
            INSERT INTO pr_styles (row_id, col_name, bg_color, text_color, border_css, bold, italic, underline, align)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(row_id, col_name) DO UPDATE SET
                bg_color=excluded.bg_color,
                text_color=excluded.text_color,
                border_css=excluded.border_css,
                bold=excluded.bold,
                italic=excluded.italic,
                underline=excluded.underline,
                align=excluded.align
        """, (item.row_id, item.column_name, bg, tc, bd, bo, it, un, al))

    conn.commit()
    conn.close()
    return {"status": "styles_saved", "count": len(payload.items)}


@app.post("/api/batch-update")
def batch_update(payload: BatchUpdateRequest):
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Project not found")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("SELECT col_name FROM pr_meta")
    valid_cols = {r[0] for r in cur.fetchall()}

    for item in payload.updates:
        if item.column_name not in valid_cols:
            continue
        num_val = clean_numeric_fast(item.new_value)
        cur.execute(
            f'UPDATE pr_grid SET "{item.column_name}" = ?, "{item.column_name}__num" = ? WHERE id = ?',
            (item.new_value, num_val, item.row_id)
        )

    conn.commit()
    conn.close()
    return {"status": "batch_saved", "count": len(payload.updates)}


@app.post("/api/add-row/{project_id}")
def add_row(project_id: str, sheet: str = "Sheet1"):
    db_path = get_db_path(project_id)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    ensure_aux_tables(cur)
    if not sheet or sheet == "ALL":
        cur.execute("SELECT sheet_name FROM pr_sheets ORDER BY sheet_idx LIMIT 1")
        row = cur.fetchone()
        target_sheet = row[0] if row else "Sheet1"
    else:
        target_sheet = sheet
    cur.execute('INSERT INTO pr_grid ("Sheet_Tab") VALUES (?)', (target_sheet,))
    new_id = cur.lastrowid
    conn.commit()
    conn.close()
    return {"status": "added", "row_id": new_id}


@app.delete("/api/delete-row/{project_id}/{row_id}")
def delete_row(project_id: str, row_id: int):
    db_path = get_db_path(project_id)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("DELETE FROM pr_grid WHERE id = ?", (row_id,))
    cur.execute("DELETE FROM pr_styles WHERE row_id = ?", (row_id,))
    conn.commit()
    conn.close()
    return {"status": "deleted"}


@app.post("/api/add-column")
def add_column(payload: AddColumnRequest):
    db_path = get_db_path(payload.project_id)
    if not os.path.exists(db_path):
        raise HTTPException(status_code=404, detail="Project not found")

    clean_h = re.sub(r"\s+", "_", payload.column_name.strip())
    clean_h = re.sub(r"[^a-zA-Z0-9_]", "", clean_h)
    if not clean_h:
        raise HTTPException(status_code=400, detail="Invalid column name")

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("SELECT MAX(col_idx) as m FROM pr_meta")
    max_idx = cur.fetchone()[0]
    next_idx = (max_idx + 1) if max_idx is not None else 0

    cur.execute("INSERT INTO pr_meta VALUES (?, ?)", (next_idx, clean_h))
    cur.execute(f'ALTER TABLE pr_grid ADD COLUMN "{clean_h}" TEXT')
    cur.execute(f'ALTER TABLE pr_grid ADD COLUMN "{clean_h}__num" REAL')
    conn.commit()
    conn.close()
    return {"status": "column_added", "column": clean_h}


@app.post("/api/apply-formula")
def apply_formula(payload: FormulaApplyRequest):
    db_path = get_db_path(payload.project_id)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()

    cur.execute("SELECT col_name FROM pr_meta")
    valid_cols = {r[0] for r in cur.fetchall()}
    if payload.target_column not in valid_cols or payload.source_col_a not in valid_cols:
        conn.close()
        raise HTTPException(status_code=400, detail="Invalid column selected")

    is_col_b = payload.operand_b in valid_cols
    col_a = f'COALESCE("{payload.source_col_a}__num", 0)'
    val_b = f'COALESCE("{payload.operand_b}__num", 0)' if is_col_b else str(float(payload.operand_b))

    if payload.operator == "+":
        expr = f"({col_a} + {val_b})"
    elif payload.operator == "-":
        expr = f"({col_a} - {val_b})"
    elif payload.operator == "*":
        expr = f"({col_a} * {val_b})"
    elif payload.operator == "/":
        expr = f"CASE WHEN {val_b} != 0 THEN ({col_a} / {val_b}) ELSE 0 END"
    elif payload.operator == "pct":
        expr = f"({col_a} * ({val_b} / 100.0))"
    else:
        conn.close()
        raise HTTPException(status_code=400, detail="Unsupported operator")

    cur.execute(
        f'UPDATE pr_grid SET "{payload.target_column}__num" = ROUND({expr}, 2), '
        f'"{payload.target_column}" = printf("%.2f", ROUND({expr}, 2))'
    )
    conn.commit()
    conn.close()
    return {"status": "formula_applied"}


@app.get("/api/export-xlsx/{project_id}")
def export_xlsx(project_id: str):
    db_path = get_db_path(project_id)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    ensure_aux_tables(cur)

    cur.execute("SELECT col_name FROM pr_meta ORDER BY col_idx")
    columns = [r["col_name"] for r in cur.fetchall()]

    cur.execute("SELECT sheet_name FROM pr_sheets ORDER BY sheet_idx")
    sheets = [r["sheet_name"] for r in cur.fetchall()]

    wb = openpyxl.Workbook(write_only=True)
    cols_sql = ", ".join([f'"{c}"' for c in columns])

    for sname in sheets:
        safe_title = re.sub(r"[\\/*?:\[\]]", "_", sname)[:31] or "Sheet"
        ws = wb.create_sheet(title=safe_title)
        ws.append(columns)

        cur.execute(f'SELECT {cols_sql} FROM pr_grid WHERE "Sheet_Tab" = ?', (sname,))
        for r in cur.fetchall():
            row_out = []
            for c in columns:
                val = r[c]
                num = clean_numeric_fast(val)
                if num is not None and str(val).replace(",", "").replace(".", "").replace("-", "").isdigit():
                    row_out.append(num)
                else:
                    row_out.append(val)
            ws.append(row_out)

    conn.close()
    out_path = os.path.join(STORAGE_DIR, f"{project_id}_export.xlsx")
    wb.save(out_path)
    return FileResponse(out_path, filename=f"{project_id}_export.xlsx")


@app.get("/api/export-pptx/{project_id}")
def export_pptx(project_id: str):
    data = load_grid(project_id, include_totals=True, limit=10)
    prs = Presentation()

    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    slide1.shapes.title.text = f"PulseRow Report: {project_id.upper()}"
    slide1.placeholders[1].text = f"Generated on {datetime.now().strftime('%d %b %Y, %I:%M %p')} | Total Records: {data['total_count']:,}"

    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    slide2.shapes.title.text = "Key Ledger Totals (Auto-Computed)"
    tf = slide2.placeholders[1].text_frame
    tf.clear()

    if data["totals"]:
        for col, total in data["totals"].items():
            p = tf.add_paragraph()
            p.text = f"{col}: {total:,.2f}"
            p.font.size = Pt(22)
    else:
        p = tf.add_paragraph()
        p.text = f"Total Active Rows: {data['total_count']:,}"

    out_path = os.path.join(STORAGE_DIR, f"{project_id}_deck.pptx")
    prs.save(out_path)
    return FileResponse(out_path, filename=f"{project_id}_executive_deck.pptx")