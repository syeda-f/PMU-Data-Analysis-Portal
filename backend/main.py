from typing import Optional
from pydantic import BaseModel
#FastAPI endpoints for course scheduling and grade distribution analysis.
#run from the project root: uvicorn backend.main:app --reload

import io
import json
import os
import zipfile
import re
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, Response

from backend.schedule_etl import run as run_schedule_etl, load_mapping
from backend.schedule_etl import (
    CrossListedMap, ScheduleImportError, load_nomenclature, merge_cross_listed, parse_schedule_upload,
)
from backend.grades_etl import parse_grade_source, rebuild_grade_views, SOURCE_NAMES

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
GRADES_FILE = OUTPUT_DIR / "grades_processed.csv"
GRADES_DIR = OUTPUT_DIR / "grades"

app = FastAPI(title="Academic Planning Analytics API")

LOCAL_ORIGINS = [
    "http://localhost:5173", "http://127.0.0.1:5173",
    "http://localhost:8443", "http://127.0.0.1:8443", "http://192.168.1.5:8443",
    "http://localhost:3000", "http://127.0.0.1:3000",
]
# Extra production origins, comma-separated, e.g. ALLOWED_ORIGINS=https://your-project.vercel.app
EXTRA_ORIGINS = [o.strip() for o in os.getenv("ALLOWED_ORIGINS", "").split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=LOCAL_ORIGINS + EXTRA_ORIGINS,
    allow_origin_regex=r"https://.*\.vercel\.app",  # Vercel preview URLs; tighten later
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def require_reference_file(name):
    path = DATA_DIR / name
    if not path.is_file():
        raise HTTPException(status_code=400, detail="Missing reference file: " + str(path))
    return path


@app.get("/")
def root():
    return {"status": "ok", "service": "academic-planning-api"}


@app.get("/api/cross-listed-codes")
def cross_listed_codes():
    """Original course code -> canonical cross-listed code, read from Cross_Listed_Codes.csv."""
    path = require_reference_file("Cross_Listed_Codes.csv")
    try:
        _, code_map = load_mapping(path)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return code_map


@app.post("/upload-schedule")
async def upload_schedule(female: UploadFile = File(...), male: UploadFile = File(...)):
    nomenclature = require_reference_file("Nomenclature.csv")
    mapping = require_reference_file("Cross_Listed_Codes.csv")
    with TemporaryDirectory() as folder:
        folder = Path(folder)
        female_path = folder / "female.csv"
        male_path = folder / "male.csv"
        female_path.write_bytes(await female.read())
        male_path.write_bytes(await male.read())
        try:
            original, merged = run_schedule_etl(
                female_path, male_path, nomenclature, mapping
            )
        except (ValueError, KeyError, pd.errors.ParserError) as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    original.to_csv(OUTPUT_DIR / "schedule_original.csv", index=False)
    merged.to_csv(OUTPUT_DIR / "schedule_merged.csv", index=False)
    return {
        "message": "Schedule ETL completed",
        "original_rows": len(original),
        "merged_rows": len(merged),
        "original_enrollment": int(original["enrl"].sum()),
        "merged_enrollment": int(merged["enrl"].sum()),
    }


def available_grade_files():
    files = {path.stem.removeprefix("grades_"): path for path in GRADES_DIR.glob("grades_*.csv")} if GRADES_DIR.exists() else {}
    # Backward compatibility: retain legacy Fall 2025 data until explicitly reimported.
    if GRADES_FILE.is_file() and "202510" not in files:
        files["202510"] = GRADES_FILE
    return files


@app.get("/api/grades/semesters")
def grade_semesters():
    return sorted(available_grade_files().keys(), reverse=True)


@app.get("/api/grades")
def get_grades(merge: bool = False, record_type: str = "course", semester: Optional[str] = None):
    if record_type not in ("course", "section"):
        raise HTTPException(status_code=400, detail="record_type must be 'course' or 'section'")
    files = available_grade_files()
    if semester is not None:
        if semester not in files:
            raise HTTPException(status_code=404, detail=f"No grades imported for semester {semester}")
        files = {semester: files[semester]}
    if not files:
        raise HTTPException(status_code=404, detail="Grades data not found. Import grade files first.")
    frames = []
    for term, path in sorted(files.items()):
        df = pd.read_csv(path)
        if not {"record_type", "merge_status"}.issubset(df.columns):
            raise HTTPException(status_code=500, detail=f"Invalid grades file: {path.name}")
        df["term_code"] = term
        frames.append(df.loc[df["record_type"].eq(record_type) & df["merge_status"].eq("merged" if merge else "original")])
    return json.loads(pd.concat(frames, ignore_index=True).to_json(orient="records"))


def detect_grade_semester(uploads: list[UploadFile]) -> str:
    """Read the semester code exclusively from uploaded filenames, never CSV headers."""
    pattern = re.compile(r"(?<!\d)(20\d{2}(?:10|20|30))(?!\d)")
    codes = set()
    for upload in uploads:
        filename = upload.filename or ""
        matches = set(pattern.findall(filename))
        if len(matches) != 1:
            raise HTTPException(
                status_code=422,
                detail=f"Filename {filename!r} must contain exactly one semester code "
                       "(e.g. 202510, 202520, or 202530). Sheet headers are ignored."
            )
        codes.update(matches)
    if len(codes) != 1:
        raise HTTPException(status_code=422, detail="Uploaded filenames contain different semester codes")
    return codes.pop()


def _grade_source_path(term: str, name: str) -> Path:
    return GRADES_DIR / term / f"{name}.csv"


def _existing_grade_sources(term: str) -> dict[str, pd.DataFrame]:
    sources = {}
    for name in SOURCE_NAMES:
        path = _grade_source_path(term, name)
        if path.is_file():
            sources[name] = pd.read_csv(path)
    # Migrate the older all-in-one format when independently updating a term.
    # Original section rows are split by campus; course rows remain independent.
    if not sources:
        legacy = available_grade_files().get(term)
        if legacy is not None:
            old = pd.read_csv(legacy)
            if {'record_type', 'merge_status', 'campus'}.issubset(old.columns):
                original = old.loc[old['merge_status'].eq('original')].copy()
                for campus, name in [('Male', 'male'), ('Female', 'female')]:
                    part = original.loc[original['record_type'].eq('section') & original['campus'].eq(campus)].copy()
                    if not part.empty:
                        sources[name] = part.drop(columns=['record_type', 'merge_status'])
                courses = original.loc[original['record_type'].eq('course')].copy()
                if not courses.empty:
                    sources['courses'] = courses.drop(columns=['record_type', 'merge_status'])
    return sources


@app.get("/api/grades/import-status")
def grade_import_status(semester: str):
    if not re.fullmatch(r"20\d{4}", semester):
        raise HTTPException(status_code=422, detail="Invalid semester code")
    sources = _existing_grade_sources(semester)
    return {"semester": semester, "datasets": {name: name in sources for name in SOURCE_NAMES}}


@app.post("/api/grades/import")
async def import_grades(
    male: Optional[UploadFile] = File(None),
    female: Optional[UploadFile] = File(None),
    courses: Optional[UploadFile] = File(None),
    combined_sections: Optional[UploadFile] = File(None),
    replace_existing: bool = Form(False),
    semester: Optional[str] = Form(None),
):
    """Import any subset of the four CSV datasets, preserving other datasets."""
    uploads = {name: upload for name, upload in {
        'male': male, 'female': female, 'courses': courses,
        'combined_sections': combined_sections,
    }.items() if upload is not None}
    if not uploads:
        raise HTTPException(status_code=422, detail="Upload at least one CSV file")
    detected = detect_grade_semester(list(uploads.values())) if semester is None else semester
    if not re.fullmatch(r"20\d{4}", detected):
        raise HTTPException(status_code=422, detail="Semester must be a six-digit code beginning with 20")
    # Filename is authoritative even if the CSV's internal report title differs.
    if semester is not None:
        filename_semester = detect_grade_semester(list(uploads.values()))
        if filename_semester != semester:
            raise HTTPException(
                status_code=422,
                detail=f"Filename semester {filename_semester} differs from requested semester {semester}"
            )
    existing = _existing_grade_sources(detected)
    conflicts = sorted(set(uploads).intersection(existing))
    if conflicts and not replace_existing:
        raise HTTPException(status_code=409, detail=f"Datasets already imported: {', '.join(conflicts)}. Confirm replacement to reimport them.")
    mapping = require_reference_file("Cross_Listed_Codes.csv")
    with TemporaryDirectory() as tmp:
        folder = Path(tmp)
        try:
            for name, upload in uploads.items():
                path = folder / f"{name}.csv"
                path.write_bytes(await upload.read())
                existing[name] = parse_grade_source(path, name, detected)
            final, counts = rebuild_grade_views(existing, mapping, detected)
        except (ValueError, KeyError, AssertionError, IndexError, pd.errors.ParserError) as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
    # Validate all inputs before writing anything. Save each processed source
    # separately; rebuild the existing API's per-semester CSV for compatibility.
    target = GRADES_DIR / f"grades_{detected}.csv"
    target.parent.mkdir(parents=True, exist_ok=True)
    for name, df in existing.items():
        path = _grade_source_path(detected, name)
        path.parent.mkdir(parents=True, exist_ok=True)
        temp = path.with_suffix('.tmp')
        df.to_csv(temp, index=False)
        temp.replace(path)
    temporary = target.with_suffix('.tmp')
    final.to_csv(temporary, index=False)
    temporary.replace(target)
    return {
        "message": "Grade ETL completed",
        "output": f"grades/grades_{detected}.csv",
        "semester": detected,
        "imported": sorted(uploads),
        "available": sorted(existing),
        **counts,
    }


@app.post("/api/grades/import-batch")
async def import_grades_batch(
    files: list[UploadFile] = File(...),
    replace_existing: bool = Form(False),
):
    """Import any number of independent grade CSVs, across multiple semesters.

    Each file is handled separately: one malformed file does not block others.
    A matching semester/source is replaced only with explicit permission.
    """
    from io import BytesIO

    if not files:
        raise HTTPException(status_code=422, detail="Select at least one CSV file")

    imported, errors = [], []
    for upload in files:
        filename = upload.filename or "unnamed.csv"
        try:
            if not filename.lower().endswith(".csv"):
                raise ValueError("Only CSV files are supported")
            contents = await upload.read()
            if not contents:
                raise ValueError("Empty CSV file")
            # Filename-based classification is deliberately conservative. Ambiguous
            # sources must be renamed or explicitly classified, never silently guessed.
            name = filename.lower()
            if "female" in name:
                source = "female"
            elif "male" in name:
                source = "male"
            elif "combined" in name and "section" in name:
                source = "combined_sections"
            elif any(term in name for term in ("course", "merged", "grades")):
                source = "courses"
            else:
                raise ValueError("Cannot identify source type from filename. Include Male, Female, Combined Sections, or Course in the filename")

            fresh = UploadFile(filename=filename, file=BytesIO(contents))
            term = detect_grade_semester([fresh])
            fresh.file.seek(0)
            args = {"male": None, "female": None, "courses": None, "combined_sections": None}
            args[source] = fresh
            result = await import_grades(
                **args, replace_existing=replace_existing, semester=term
            )
            imported.append({"filename": filename, "semester": term, "source": source, "result": result})
        except HTTPException as exc:
            errors.append({"filename": filename, "error": str(exc.detail)})
        except (ValueError, OSError, UnicodeError) as exc:
            errors.append({"filename": filename, "error": str(exc)})
    return {"imported": imported, "errors": errors, "total": len(files)}


# Course Scheduling: durable, per-semester and per-campus processed records.
# Store JSON to preserve array-valued meeting days and conflict details exactly.
SCHEDULES_DIR = OUTPUT_DIR / "schedules"

class ScheduleImportPayload(BaseModel):
    semester: str
    campus: str
    records: list


def _schedule_file(semester, campus):
    if not re.fullmatch(r"\d{6}", semester):
        raise HTTPException(status_code=422, detail="Semester must be a six-digit TERM CODE")
    if campus not in ("Male", "Female"):
        raise HTTPException(status_code=422, detail="Campus must be Male or Female")
    return SCHEDULES_DIR / ("schedule_" + semester + "_" + campus.lower() + ".json")


@app.get("/api/schedules/semesters")
def list_schedule_semesters():
    semesters = {}
    for path in SCHEDULES_DIR.glob("schedule_*_*.json") if SCHEDULES_DIR.exists() else []:
        match = re.fullmatch(r"schedule_(\d{6})_(male|female)\.json", path.name)
        if match:
            semesters.setdefault(match.group(1), []).append(match.group(2).title())
    return {"semesters": [
        {"semester": term, "campuses": sorted(campuses)}
        for term, campuses in sorted(semesters.items(), reverse=True)
    ]}


@app.delete("/api/schedules")
def delete_schedule_semester(semester: str, campus: Optional[str] = None):
    """Delete the saved sections of a semester (both campuses, or only the given campus)."""
    campuses = [campus] if campus else ["Male", "Female"]
    deleted = []
    for name in campuses:
        path = _schedule_file(semester, name)
        if path.exists():
            path.unlink()
            deleted.append(name)
    if not deleted:
        raise HTTPException(status_code=404, detail="No saved schedule for semester " + semester)
    return {"semester": semester, "deleted": deleted}


@app.get("/api/schedules")
def get_schedule_semester(semester: str, merge: bool = False):
    """Saved sections of a semester. merge=true returns the cross-listed merged dataset instead of the originals."""
    records = []
    for campus in ("Male", "Female"):
        path = _schedule_file(semester, campus)
        if path.exists():
            records.extend(json.loads(path.read_text(encoding="utf-8")))
    if not records:
        raise HTTPException(status_code=404, detail="No imported schedules for semester " + semester)
    if merge:
        records = merge_cross_listed(records, _cross_listed_map())
    return {"semester": semester, "merged": merge, "records": records}


def _cross_listed_map():
    return CrossListedMap(DATA_DIR / "Cross_Listed_Codes.csv", DATA_DIR / "Cross_Listed_Codes_Semesters.csv")


@app.post("/api/schedules/process")
async def process_schedule_upload(file: UploadFile = File(...), replace_existing: bool = Form(False)):
    """Import a raw schedule file (CSV or XLSX) like the grade import: the backend reads it, unifies the titles
    with Nomenclature.csv, types labs, validates it and saves the sections per semester and campus.

    When the semester/campus is already saved and replace_existing is false nothing is written and the answer
    has status "exists", so the app can ask before replacing.
    """
    filename = file.filename or "schedule"
    if not filename.lower().endswith((".csv", ".xlsx", ".xls", ".xlsm")):
        raise HTTPException(status_code=422, detail="Upload a .csv or .xlsx schedule file")
    content = await file.read()
    if not content:
        raise HTTPException(status_code=422, detail="The file is empty")
    try:
        semester, by_campus = parse_schedule_upload(filename, content, load_nomenclature(DATA_DIR / "Nomenclature.csv"))
    except ScheduleImportError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    existing = [campus for campus in by_campus if _schedule_file(semester, campus).exists()]
    summary = {"semester": semester, "campuses": sorted(by_campus), "count": sum(len(rows) for rows in by_campus.values())}
    if existing and not replace_existing:
        return {"status": "exists", "existing": sorted(existing), **summary}
    SCHEDULES_DIR.mkdir(parents=True, exist_ok=True)
    for campus, rows in by_campus.items():
        path = _schedule_file(semester, campus)
        temporary = path.with_suffix(".tmp")
        temporary.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8")
        temporary.replace(path)
    return {"status": "imported", **summary}


@app.post("/api/schedules/import")
def import_schedule_semester(payload: ScheduleImportPayload, overwrite: bool = False):
    path = _schedule_file(payload.semester, payload.campus)
    if path.exists() and not overwrite:
        raise HTTPException(status_code=409, detail="This semester/campus already exists. Confirm replacement first.")
    if not payload.records:
        raise HTTPException(status_code=422, detail="No schedule records to import")
    for record in payload.records:
        if not isinstance(record, dict) or record.get("gender") != payload.campus:
            raise HTTPException(status_code=422, detail="Record campus does not match selected campus")
        if not isinstance(record.get("days"), list) or not record.get("code"):
            raise HTTPException(status_code=422, detail="Invalid schedule record")
    SCHEDULES_DIR.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(payload.records, ensure_ascii=False), encoding="utf-8")
    temporary.replace(path)
    return {"message": "Schedule imported", "semester": payload.semester,
            "campus": payload.campus, "count": len(payload.records)}


@app.get("/api/schedules/file")
def download_schedule_file(semester: str, campus: str):
    """Download a saved schedule file (output/schedules/schedule_<term>_<campus>.json) so it can be committed to GitHub."""
    path = _schedule_file(semester, campus)
    if not path.is_file():
        raise HTTPException(status_code=404, detail="No saved schedule for " + semester + " " + campus)
    return FileResponse(path, media_type="application/json", filename=path.name)


@app.get("/api/schedules/archive")
def download_schedule_archive():
    """One zip with every saved schedule file. Unzip it into backend/output/schedules/ and commit it to GitHub."""
    paths = sorted(SCHEDULES_DIR.glob("schedule_*_*.json")) if SCHEDULES_DIR.exists() else []
    if not paths:
        raise HTTPException(status_code=404, detail="No saved schedules to download")
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in paths:
            archive.write(path, path.name)
    return Response(buffer.getvalue(), media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="schedules.zip"'})