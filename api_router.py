"""Router: upload a folder of PDFs, get back a folder with the Excel and photos.

HTTP can't carry a folder directly, so folders travel as .zip files:

1. ``POST   /pdf-extract/jobs``                  create a job
2. ``POST   /pdf-extract/jobs/{jobid}/files``    upload the zipped folder, or call
                                                 once per file (raw body + X-filename)
3. ``POST   /pdf-extract/jobs/{jobid}/extract``  process the PDFs
4. ``GET    /pdf-extract/jobs/{jobid}/result``   download the result folder as a .zip
5. ``DELETE /pdf-extract/jobs/{jobid}``          delete the job
"""

import logging
import re
import shutil
import tempfile
import time
import uuid
import zipfile
from pathlib import Path

import openpyxl
import pymupdf
from fastapi import APIRouter, Header, HTTPException, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, PatternFill

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/pdf-extract", tags=["pdf-extract"])

RESULT_FOLDER = "pdf_extract_results"
MAX_UPLOAD_BYTES = 500 * 1024 * 1024
MAX_UNZIPPED_BYTES = 2 * 1024 * 1024 * 1024

# Each job gets its own temporary folder here. Old ones are removed automatically.
JOBS_ROOT = Path(tempfile.gettempdir()) / "pdf_extract_jobs"
JOB_TTL_SECONDS = 24 * 60 * 60

EXCEL_NAME = "pole_tracking.xlsx"
PAPS_NAME = "paps.xlsx"  # compared in lowercase

# Excel column -> label in the PDF (lowercase, no spaces). "" = filled in another way.
FIELDS = {
    "Pole Barcode": "information",
    "Feeder ID": "",
    "OP Centre": "",
    "PA": "enterpanumber",
    "PAP": "",
    "Pole Info": "enternewpoletype/information(class2-55',etc.)",
    "Pole Depth": "poledepth",
    "Guy and Anchor": "anchorstandard",
    "Before Work Full": "beforeworkiscomplete-fullphotoofoldpole/assets",
    "After Work Full": "afterworkiscomplete-fullphotoofnewpole/assets",
    "After Work - New Barcode": "afterworkiscomplete-barcodephoto(ensurebarcodetextislegible/notblurry/noglare)",
    "Pole Action": "",
    "MRAC Action": "",
}
LABEL_TO_COL = {label: col for col, label in FIELDS.items() if label}
HEADERS = ["PDF File", *FIELDS]

SKIP = ("Telecom Transferred", "INFO REQUIRED", "*INFO/PHOTOS REQUIRED")
NA = ("", "NA")


class InvalidPapsFile(ValueError):
    """PAPs.xlsx can't be read or is missing a required column."""


def _load_paps(paps_file: Path) -> dict[str, tuple]:
    """Return ``{PA: (PAP, OP Centre)}`` from PAPs.xlsx."""
    try:
        wb = openpyxl.load_workbook(paps_file, data_only=True)
    except Exception as exc:
        raise InvalidPapsFile("PAPs.xlsx could not be opened") from exc

    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    missing = [h for h in ("PA", "PAP", "OP Centre") if h not in header]
    if missing:
        raise InvalidPapsFile(f"PAPs.xlsx is missing column(s): {', '.join(missing)}")

    pa_col, pap_col, op_col = (header.index(h) for h in ("PA", "PAP", "OP Centre"))
    return {
        str(r[pa_col]).strip().upper(): (r[pap_col], r[op_col])
        for r in ws.iter_rows(min_row=2, values_only=True)
        if r[pa_col] is not None
    }


def _read_pdf(pdf_path: Path) -> tuple[dict[str, str], list[tuple[str, bytes]]]:
    """Return the field values and ``(photo name, bytes)`` pairs found in one PDF."""
    row = {col: "" for col in FIELDS}
    photos: list[tuple[str, bytes]] = []
    before_full = before_barcode = after_full = False
    pending_col = None  # column waiting for its value in the next text block

    with pymupdf.open(pdf_path) as pdf:
        for page_index, page in enumerate(pdf):
            image_index = 0

            for block in page.get_text("dict", sort=True)["blocks"]:
                if block["type"] == 0:
                    text = "\n".join(
                        "".join(span["text"] for span in line["spans"])
                        for line in block["lines"]
                    )

                    if pending_col and not text.startswith("FORM ID"):
                        if not any(s in text for s in SKIP):
                            row[pending_col] = text.strip()
                        pending_col = "Feeder ID" if pending_col == "Pole Barcode" else None
                        continue

                    t = "".join(text.split()).lower()
                    if "beforeworkiscomplete-fullphoto" in t:
                        before_full = True
                    elif "beforeworkiscomplete-oldbarcodephoto" in t or "beforeworkiscomplete-barcodephoto" in t:
                        before_barcode = True
                    elif "afterworkiscomplete-fullphoto" in t:
                        after_full = True

                    lines = text.split("\n")
                    acc = ""
                    for i, line in enumerate(lines):
                        acc += "".join(line.split()).lower()
                        if acc in LABEL_TO_COL:
                            value = "\n".join(lines[i + 1:]).strip()
                            if value and not any(s in value for s in SKIP):
                                row[LABEL_TO_COL[acc]] = value
                            elif not value:
                                pending_col = LABEL_TO_COL[acc]
                            break

                elif block["type"] == 1:
                    image_index += 1
                    if page_index == 0:
                        continue  # page 1 images are not site photos

                    if before_full:
                        before_full = False
                        name = "sitePhoto"
                    elif before_barcode:
                        before_barcode = False
                        name = "barcodePhoto"
                    elif after_full:
                        after_full = False
                        name = "basePole_siteDepart"
                    else:
                        name = f"image{page_index + 1}_{image_index}"

                    photos.append((f"{name}.{block['ext']}", block["image"]))

    return row, photos


def _set_actions(row: dict[str, str]) -> None:
    """Fill in Pole Action and MRAC Action from the extracted fields."""
    info, depth, guy_anchor = (
        row[c].replace("/", "").strip().upper()
        for c in ("Pole Info", "Pole Depth", "Guy and Anchor")
    )
    after = row["After Work Full"].lower()

    # "suspect" contains "spec", so ignore "not suspect" when checking insulators
    insulator_text = after.replace("not suspect", "")
    insulator = "insulator" in after and any(w in insulator_text for w in ("changed", "new", "spec"))
    guy = "guy" in after and any(w in after for w in ("installed", "spec"))

    if info not in NA and depth not in NA:
        row["Pole Action"] = "REPLACE POLE"
    elif insulator or guy or guy_anchor not in NA:
        row["Pole Action"] = "MAKE READY"
        if "guy" in after:
            row["MRAC Action"] = "Anchor"
        elif "insulator" in after:
            row["MRAC Action"] = "Suspect Insulator"
        elif any(w in after for w in ("barcode", "wire", "bus")):
            row["MRAC Action"] = "Other"
    elif after.replace("/", "").strip() == "na" or "no work" in after or "not suspect" in after:
        row["Pole Action"] = "NO WORK REQUIRED"


def _unique_name(name: str, used: set[str]) -> str:
    """Return ``name``, adding _2, _3... if taken, so no photo is overwritten."""
    path = Path(name)
    candidate, n = name, 2
    while candidate.lower() in used:
        candidate = f"{path.stem}_{n}{path.suffix}"
        n += 1
    used.add(candidate.lower())
    return candidate


def _save_excel(rows: list[dict[str, str]], excel_file: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for row in rows:
        ws.append([
            ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
            for v in (row[h] for h in HEADERS)
        ])

    fill = PatternFill("solid", fgColor="FFC000")
    for cell in ws[1]:
        if cell.value in ("MRAC Action", "Pole Action"):
            cell.fill = fill

    for column in ws.columns:
        max_len = 0
        for cell in column:
            if cell.value is not None:
                max_len = max(max_len, *(len(line) for line in str(cell.value).split("\n")))
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[column[0].column_letter].width = min(max_len + 2, 255)

    wb.save(excel_file)


def extract_folder(input_dir: Path, output_dir: Path) -> dict:
    """Process every PDF in ``input_dir`` into ``output_dir`` and return a summary.

    A PDF that can't be read is logged and listed under ``failed``; the rest
    are still processed.
    """
    files = sorted(p for p in input_dir.iterdir() if p.is_file())
    pdfs = [p for p in files if p.suffix.lower() == ".pdf"]
    paps_file = next((p for p in files if p.name.lower() == PAPS_NAME), None)
    paps = _load_paps(paps_file) if paps_file else {}

    output_dir.mkdir(parents=True, exist_ok=True)
    rows: list[dict[str, str]] = []
    failed: list[str] = []
    used = {EXCEL_NAME.lower()}
    photo_count = 0

    for pdf_path in pdfs:
        try:
            row, photos = _read_pdf(pdf_path)
        except Exception:
            logger.exception("Failed to read %s", pdf_path.name)
            failed.append(pdf_path.name)
            continue

        # PAP and OP Centre: match on the last 5 digits of the PDF's PA
        pa = re.sub(r"\D", "", row["PA"])[-5:]
        row["PAP"], row["OP Centre"] = next(
            (v for k, v in paps.items() if len(pa) == 5 and pa in k), ("", "")
        )
        _set_actions(row)
        row["PDF File"] = pdf_path.name
        rows.append(row)

        for name, data in photos:
            photo_name = _unique_name(f"{pdf_path.stem}_{name}", used)
            (output_dir / photo_name).write_bytes(data)
            photo_count += 1

    _save_excel(rows, output_dir / EXCEL_NAME)

    return {
        "processed": len(rows),
        "photos": photo_count,
        "failed": failed,
        "paps_found": paps_file is not None,
    }


def safe_filename(filename: str | None) -> str:
    """Return the bare name of an uploaded file, rejecting empty or unsafe names."""
    if filename is None:
        raise HTTPException(status_code=400, detail="Missing X-filename header")

    name = Path(filename.replace("\\", "/")).name.strip()
    if not name or name in {".", ".."} or "\x00" in name:
        raise HTTPException(status_code=400, detail="Invalid filename")

    return name


def require_job(jobid: str) -> Path:
    """Return the folder for ``jobid``: 400 if it isn't a UUID, 404 if it doesn't exist."""
    try:
        path = JOBS_ROOT / str(uuid.UUID(jobid))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Invalid job id") from exc

    if not path.is_dir():
        raise HTTPException(status_code=404, detail="Job not found")

    return path


def _purge_old_jobs() -> None:
    """Remove job folders not changed for longer than JOB_TTL_SECONDS."""
    cutoff = time.time() - JOB_TTL_SECONDS
    for path in JOBS_ROOT.iterdir():
        try:
            if path.is_dir() and path.stat().st_mtime < cutoff:
                shutil.rmtree(path)
        except OSError:
            logger.warning("Could not remove old job %s", path.name)


def _is_wanted(name: str) -> bool:
    """Only PDFs and PAPs.xlsx are used ("._" files are macOS zip clutter)."""
    lower = name.lower()
    return not lower.startswith("._") and (lower.endswith(".pdf") or lower == PAPS_NAME)


def _unzip(zip_path: Path, input_dir: Path) -> list[str]:
    """Extract the PDFs and PAPs.xlsx, ignoring any folder structure in the zip."""
    try:
        with zipfile.ZipFile(zip_path) as archive:
            members = {}
            for info in archive.infolist():
                if info.is_dir():
                    continue
                name = Path(info.filename.replace("\\", "/")).name.strip()
                if not _is_wanted(name):
                    continue
                name = safe_filename(name)
                if name.lower() in members:
                    raise HTTPException(status_code=400, detail=f"Duplicate file in zip: {name}")
                members[name.lower()] = (name, info)

            if sum(info.file_size for _, info in members.values()) > MAX_UNZIPPED_BYTES:
                raise HTTPException(status_code=413, detail="Unzipped folder is too large")

            for name, info in members.values():
                with archive.open(info) as src, open(input_dir / name, "wb") as dst:
                    shutil.copyfileobj(src, dst)
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError) as exc:
        # RuntimeError: password protected. NotImplementedError: unknown compression.
        raise HTTPException(status_code=400, detail="Zip file could not be read") from exc

    if not members:
        raise HTTPException(status_code=400, detail="Zip contains no PDFs")

    return [name for name, _ in members.values()]


def _run_extract(job: Path) -> dict:
    input_dir = job / "input"
    if not input_dir.is_dir() or not any(p.suffix.lower() == ".pdf" for p in input_dir.iterdir()):
        raise HTTPException(status_code=400, detail="No PDFs uploaded for this job")

    # Build in a private folder, so a re-run never mixes old and new results.
    work = job / f"work-{uuid.uuid4()}"
    try:
        summary = extract_folder(input_dir, work / RESULT_FOLDER)
        archive = shutil.make_archive(str(work / "result"), "zip", work, RESULT_FOLDER)
        Path(archive).replace(job / "result.zip")
    except InvalidPapsFile as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        shutil.rmtree(work, ignore_errors=True)

    return summary


@router.post("/jobs")
def create_pdf_job() -> dict[str, str]:
    JOBS_ROOT.mkdir(parents=True, exist_ok=True)
    _purge_old_jobs()

    jobid = str(uuid.uuid4())
    (JOBS_ROOT / jobid).mkdir()
    return {"status": "started", "jobid": jobid}


@router.post("/jobs/{jobid}/files")
async def upload_files(
    jobid: str,
    request: Request,
    x_filename: str | None = Header(default=None),
) -> dict:
    job = require_job(jobid)
    name = safe_filename(x_filename)
    is_zip = name.lower().endswith(".zip")

    if not is_zip and not _is_wanted(name):
        raise HTTPException(status_code=400, detail="Upload a .zip, a .pdf or PAPs.xlsx")

    input_dir = job / "input"
    input_dir.mkdir(exist_ok=True)
    part = job / f"upload-{uuid.uuid4()}.part"

    try:
        size = 0
        with open(part, "wb") as f:
            async for chunk in request.stream():
                size += len(chunk)
                if size > MAX_UPLOAD_BYTES:
                    raise HTTPException(status_code=413, detail="Upload is too large")
                f.write(chunk)

        if size == 0:
            raise HTTPException(status_code=400, detail="Uploaded file is empty")

        if is_zip:
            saved = await run_in_threadpool(_unzip, part, input_dir)
        else:
            part.replace(input_dir / name)
            saved = [name]
    finally:
        part.unlink(missing_ok=True)

    return {"status": "uploaded", "jobid": jobid, "files": saved}


@router.post("/jobs/{jobid}/extract")
async def extract(jobid: str) -> dict:
    summary = await run_in_threadpool(_run_extract, require_job(jobid))
    return {"status": "complete", "jobid": jobid, **summary}


@router.get("/jobs/{jobid}/result")
def download_result(jobid: str) -> FileResponse:
    result = require_job(jobid) / "result.zip"
    if not result.is_file():
        raise HTTPException(status_code=404, detail="No result yet; run extract first")

    return FileResponse(result, media_type="application/zip", filename=f"{RESULT_FOLDER}.zip")


@router.delete("/jobs/{jobid}")
def delete_pdf_job(jobid: str) -> dict[str, str]:
    shutil.rmtree(require_job(jobid))
    return {"status": "deleted", "jobid": jobid}