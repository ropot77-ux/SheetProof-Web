
import os
import uuid
import shutil
from pathlib import Path
from urllib.parse import unquote

from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware

from checker import inspect_file, get_excel_sheet_names

app = FastAPI(title="SheetProof API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],
    allow_credentials=False,
    allow_methods=["GET", "POST", "DELETE"],
    allow_headers=["Content-Type", "X-File-Name"],
)

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("SHEETPROOF_DATA_DIR", BASE_DIR / "data"))
UPLOAD_DIR = DATA_DIR / "uploads"
REPORT_DIR = DATA_DIR / "reports"

MAX_UPLOAD_BYTES = 25 * 1024 * 1024
ALLOWED_EXTENSIONS = {".xlsx", ".csv"}

for folder in (UPLOAD_DIR, REPORT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

UPLOADS = {}
JOBS = {}


@app.get("/api/health")
def health():
    return {"status": "ok", "service": "SheetProof API"}


@app.post("/api/upload")
async def upload_file(request: Request):
    filename = Path(
        unquote(request.headers.get("X-File-Name", ""))
    ).name

    extension = Path(filename).suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:
        raise HTTPException(400, "Only XLSX and CSV files are supported.")

    upload_id = uuid.uuid4().hex
    input_path = UPLOAD_DIR / f"{upload_id}{extension}"
    size = 0

    try:
        with input_path.open("wb") as destination:
            async for chunk in request.stream():
                size += len(chunk)

                if size > MAX_UPLOAD_BYTES:
                    raise HTTPException(
                        413,
                        "File exceeds the 25 MB upload limit."
                    )

                destination.write(chunk)

        if size == 0:
            raise HTTPException(400, "The uploaded file is empty.")

        if extension == ".xlsx":
            sheets = get_excel_sheet_names(input_path)
        else:
            sheets = []

        UPLOADS[upload_id] = {
            "path": input_path,
            "name": filename,
            "sheets": sheets,
        }

        return {
            "id": upload_id,
            "name": filename,
            "sheets": sheets,
        }

    except HTTPException:
        raise

    except Exception as error:
        raise HTTPException(
            400,
            f"Could not read uploaded file: {error}"
        )

    finally:
        if upload_id not in UPLOADS and input_path.exists():
            input_path.unlink()


@app.delete("/api/uploads/{upload_id}")
def discard_upload(upload_id: str):
    upload = UPLOADS.pop(upload_id, None)

    if upload:
        upload["path"].unlink(missing_ok=True)

    return {"ok": True}


@app.post("/api/inspect")
def inspect_upload(payload: dict):
    upload_id = payload.get("upload_id")
    upload = UPLOADS.get(upload_id)

    if not upload:
        raise HTTPException(404, "Uploaded file not found.")

    selected_sheets = payload.get("sheets")

    if upload["sheets"]:
        if not isinstance(selected_sheets, list) or not selected_sheets:
            raise HTTPException(400, "Select at least one worksheet.")

        if any(name not in upload["sheets"] for name in selected_sheets):
            raise HTTPException(400, "Invalid worksheet selection.")

    else:
        selected_sheets = None

    job_id = uuid.uuid4().hex

    try:
        result = inspect_file(
            str(upload["path"]),
            sheet_names=selected_sheets
        )

        report_source = Path(result["report"])

        if not report_source.is_file():
            raise RuntimeError("Inspection report was not created.")

        report_path = REPORT_DIR / f"{job_id}.xlsx"
        shutil.move(str(report_source), str(report_path))

        issues = []

        for issue in result["issues"][:5000]:
            issues.append({
                "sheet": issue[0],
                "type": issue[1],
                "row": issue[2],
                "column": issue[3],
                "description": issue[4],
                "value": issue[5],
            })

        JOBS[job_id] = {
            "status": "complete",
            "source": upload["name"],
            "report_name": "SheetProof-Report.xlsx",
            "total_rows": result["total_rows"],
            "total_issues": result["total_issues"],
            "issues": issues,
            "sheets": result["sheets"],
        }

        return {"job_id": job_id}

    except HTTPException:
        raise

    except Exception as error:
        raise HTTPException(
            400,
            f"Inspection failed: {error}"
        )

    finally:
        UPLOADS.pop(upload_id, None)
        upload["path"].unlink(missing_ok=True)


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str):
    job = JOBS.get(job_id)

    if not job:
        raise HTTPException(404, "Inspection job not found.")

    return job


@app.get("/api/reports/{job_id}")
def download_report(job_id: str):
    if not job_id.isalnum():
        raise HTTPException(400, "Invalid report ID.")

    report_path = REPORT_DIR / f"{job_id}.xlsx"

    if not report_path.is_file():
        raise HTTPException(404, "Report not found.")

    return FileResponse(
        path=report_path,
        filename="SheetProof-Report.xlsx",
        media_type=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# Serve the production frontend from the same FastAPI service.
DIST_DIR = BASE_DIR / "dist"
if DIST_DIR.is_dir():
    app.mount(
        "/",
        StaticFiles(directory=str(DIST_DIR), html=True),
        name="frontend"
    )