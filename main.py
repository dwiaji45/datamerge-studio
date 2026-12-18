import os
import re
import time
import uuid
import shutil
import zipfile
import tempfile
from pathlib import Path
from typing import List, Optional, Dict, Any

import pandas as pd
import rarfile
from fastapi import FastAPI, UploadFile, File, HTTPException, Query
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

app = FastAPI(title="DataMerge Studio API", version="2.0")

# Direktori sementara berbasis tempfile (otomatis terpisah per sesi)
SESSION_ROOT = Path(tempfile.mkdtemp(prefix="datamerge_"))
SESSIONS: Dict[str, Dict[str, Any]] = {}

SPREADSHEET_EXTS = {".xlsx", ".xls", ".csv"}

# Serve folder static (frontend)
os.makedirs("static", exist_ok=True)
app.mount("/static", StaticFiles(directory="static"), name="static")


def safe_filename(name: str) -> str:
    return re.sub(r"[^a-zA-Z0-9_\-\.]", "_", name)


def extract_archive(archive_path: Path, dest_dir: Path) -> List[Path]:
    """Ekstrak ZIP atau RAR termasuk sub-folder bertingkat."""
    extracted: List[Path] = []
    suffix = archive_path.suffix.lower()

    try:
        if suffix == ".zip":
            with zipfile.ZipFile(archive_path, "r") as zf:
                zf.extractall(dest_dir)
        elif suffix == ".rar":
            with rarfile.RarFile(archive_path, "r") as rf:
                rf.extractall(dest_dir)
    except Exception as e:
        raise ValueError(f"Gagal mengekstrak arsip '{archive_path.name}': {e}")

    for root, _, files in os.walk(dest_dir):
        if "__MACOSX" in root:
            continue
        for f in files:
            p = Path(root) / f
            if p.suffix.lower() in SPREADSHEET_EXTS and not f.startswith("~$"):
                extracted.append(p)
    return extracted


def scan_spreadsheet(file_path: Path, archive_source: Optional[str] = None) -> Dict[str, Any]:
    """Memindai daftar sheet dan estimasi baris tanpa memuat seluruh file ke memori."""
    suffix = file_path.suffix.lower()
    sheets = []

    if suffix == ".csv":
        try:
            with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                row_count = max(0, sum(1 for _ in f) - 1)
        except Exception:
            row_count = 0
        sheets.append({"name": "CSV", "row_count": row_count})
    elif suffix in {".xlsx", ".xls"}:
        engine = "openpyxl" if suffix == ".xlsx" else "xlrd"
        xl = pd.ExcelFile(file_path, engine=engine)
        for sname in xl.sheet_names:
            try:
                df_head = xl.parse(sname, nrows=50000)
                row_count = len(df_head)
            except Exception:
                row_count = 0
            sheets.append({"name": sname, "row_count": row_count})

    return {
        "file_id": uuid.uuid4().hex[:12],
        "name": file_path.name,
        "path": str(file_path),
        "size": file_path.stat().st_size,
        "archive_source": archive_source,
        "sheets": sheets,
    }


def read_sheet_df(file_path: Path, sheet_name: str) -> pd.DataFrame:
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(file_path, dtype=str, keep_default_na=False)
    engine = "openpyxl" if suffix == ".xlsx" else "xlrd"
    return pd.read_excel(file_path, sheet_name=sheet_name, engine=engine, dtype=str, keep_default_na=False)


# --- Schema Request ---
class SelectedSheetItem(BaseModel):
    file_id: str
    sheet_name: str


class MergeRequest(BaseModel):
    session_id: str
    selected: List[SelectedSheetItem]
    mode: str = "vertical"          # "vertical" | "horizontal"
    join_key: Optional[str] = None
    join_how: str = "outer"         # "outer" | "inner" | "left"
    add_source: bool = True
    remove_empty: bool = True
    remove_duplicates: bool = False
    trim_whitespace: bool = True


@app.get("/", response_class=HTMLResponse)
def serve_index():
    index_path = Path("static/index.html")
    if not index_path.exists():
        return HTMLResponse("<h1>File static/index.html belum ditemukan.</h1>", status_code=404)
    return HTMLResponse(index_path.read_text(encoding="utf-8"))


@app.post("/api/upload")
async def upload_files(
    files: List[UploadFile] = File(...),
    session_id: Optional[str] = Query(default=None),
):
    if not session_id or session_id not in SESSIONS:
        session_id = uuid.uuid4().hex
        session_dir = SESSION_ROOT / session_id
        session_dir.mkdir(parents=True, exist_ok=True)
        SESSIONS[session_id] = {
            "dir": session_dir,
            "files": {},
            "merged_df": None,
            "stats": {},
        }

    session = SESSIONS[session_id]
    session_dir: Path = session["dir"]
    added_files = []
    errors = []

    for uf in files:
        clean_name = safe_filename(uf.filename or "file")
        dest = session_dir / f"{uuid.uuid4().hex[:6]}_{clean_name}"
        with open(dest, "wb") as out:
            shutil.copyfileobj(uf.file, out)

        suffix = dest.suffix.lower()
        try:
            if suffix in SPREADSHEET_EXTS:
                meta = scan_spreadsheet(dest, archive_source=None)
                session["files"][meta["file_id"]] = meta
                added_files.append(
                    {k: v for k, v in meta.items() if k != "path"}
                )
            elif suffix in {".zip", ".rar"}:
                extract_dir = session_dir / f"ext_{uuid.uuid4().hex[:6]}"
                extract_dir.mkdir(parents=True, exist_ok=True)
                extracted_paths = extract_archive(dest, extract_dir)
                if not extracted_paths:
                    errors.append(f"Tidak ada file Excel/CSV di dalam arsip '{uf.filename}'.")
                for ep in extracted_paths:
                    rel = ep.relative_to(extract_dir)
                    meta = scan_spreadsheet(ep, archive_source=f"{uf.filename} → {rel}")
                    session["files"][meta["file_id"]] = meta
                    added_files.append(
                        {k: v for k, v in meta.items() if k != "path"}
                    )
            else:
                errors.append(f"Format file '{uf.filename}' tidak didukung.")
        except Exception as e:
            errors.append(str(e))

    return {
        "session_id": session_id,
        "files": added_files,
        "errors": errors,
    }


@app.post("/api/merge")
def merge_data(req: MergeRequest):
    if req.session_id not in SESSIONS:
        raise HTTPException(status_code=404, detail="Sesi tidak ditemukan. Silakan unggah ulang file.")
    if not req.selected:
        raise HTTPException(status_code=400, detail="Pilih minimal satu file dan satu sheet.")

    t0 = time.perf_counter()
    session = SESSIONS[req.session_id]
    dfs: List[pd.DataFrame] = []
    file_ids_used = set()

    for item in req.selected:
        meta = session["files"].get(item.file_id)
        if not meta:
            continue
        file_ids_used.add(item.file_id)
        df = read_sheet_df(Path(meta["path"]), item.sheet_name)

        # Rapikan nama kolom
        df.columns = [str(c).strip() if str(c).strip() else f"Kolom_{i+1}" for i, c in enumerate(df.columns)]

        if req.trim_whitespace:
            df = df.map(lambda v: v.strip() if isinstance(v, str) else v)

        if req.remove_empty:
            df = df.replace("", pd.NA).dropna(how="all").fillna("")

        if req.add_source:
            df.insert(0, "Nama_Sheet", item.sheet_name)
            df.insert(0, "Sumber_File", meta["name"])

        dfs.append(df)

    if not dfs:
        raise HTTPException(status_code=400, detail="Tidak ada data yang bisa digabungkan.")

    if req.mode == "horizontal":
        if not req.join_key:
            raise HTTPException(status_code=400, detail="Kolom kunci (Join Key) wajib diisi untuk Gabung Horizontal.")
        merged = dfs[0]
        for nxt in dfs[1:]:
            if req.join_key not in merged.columns or req.join_key not in nxt.columns:
                raise HTTPException(
                    status_code=400,
                    detail=f"Kolom kunci '{req.join_key}' tidak ditemukan pada salah satu sheet terpilih.",
                )
            merged = pd.merge(merged, nxt, on=req.join_key, how=req.join_how, suffixes=("", "_dup"))
    else:
        merged = pd.concat(dfs, ignore_index=True, sort=False).fillna("")

    if req.remove_duplicates:
        subset_cols = [c for c in merged.columns if c not in {"Sumber_File", "Nama_Sheet"}]
        merged = merged.drop_duplicates(subset=subset_cols if subset_cols else None)

    elapsed = round(time.perf_counter() - t0, 3)
    session["merged_df"] = merged
    stats = {
        "total_files": len(file_ids_used),
        "total_rows": int(len(merged)),
        "total_cols": int(len(merged.columns)),
        "process_time_sec": elapsed,
        "columns": list(merged.columns),
    }
    session["stats"] = stats
    return stats


@app.get("/api/preview")
def preview_data(
    session_id: str,
    page: int = Query(default=1, ge=1),
    page_size: int = Query(default=50, ge=1, le=500),
    search: str = Query(default=""),
    filter_col: Optional[str] = Query(default=None),
    filter_val: str = Query(default=""),
):
    if session_id not in SESSIONS or SESSIONS[session_id]["merged_df"] is None:
        raise HTTPException(status_code=404, detail="Belum ada data gabungan untuk ditampilkan.")

    df: pd.DataFrame = SESSIONS[session_id]["merged_df"]

    if filter_col and filter_col in df.columns and filter_val.strip():
        mask = df[filter_col].astype(str).str.contains(filter_val.strip(), case=False, na=False)
        df = df[mask]

    if search.strip():
        q = search.strip()
        mask = df.apply(lambda col: col.astype(str).str.contains(q, case=False, na=False)).any(axis=1)
        df = df[mask]

    total_filtered = len(df)
    total_pages = max(1, (total_filtered + page_size - 1) // page_size)
    page = min(page, total_pages)
    start = (page - 1) * page_size
    end = start + page_size

    rows = df.iloc[start:end].values.tolist()
    return {
        "columns": list(df.columns),
        "rows": rows,
        "page": page,
        "page_size": page_size,
        "total_filtered": total_filtered,
        "total_pages": total_pages,
    }


@app.get("/api/export")
def export_data(
    session_id: str,
    fmt: str = Query(default="xlsx", pattern="^(xlsx|csv)$"),
    filename: str = Query(default="gabungan_data_terolah"),
):
    if session_id not in SESSIONS or SESSIONS[session_id]["merged_df"] is None:
        raise HTTPException(status_code=404, detail="Belum ada data gabungan untuk diunduh.")

    session = SESSIONS[session_id]
    df: pd.DataFrame = session["merged_df"]
    base = re.sub(r"[^a-zA-Z0-9_\-]", "_", filename.strip() or "gabungan_data_terolah")
    out_path = session["dir"] / f"{base}.{fmt}"

    if fmt == "xlsx":
        df.to_excel(out_path, index=False, engine="openpyxl")
        media = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        df.to_csv(out_path, index=False, encoding="utf-8-sig")
        media = "text/csv"

    return FileResponse(path=out_path, media_type=media, filename=f"{base}.{fmt}")


@app.delete("/api/session/{session_id}")
def delete_session(session_id: str):
    """Membersihkan direktori sementara (tempfile) sesi."""
    session = SESSIONS.pop(session_id, None)
    if session and Path(session["dir"]).exists():
        shutil.rmtree(session["dir"], ignore_errors=True)
    return {"ok": True}
