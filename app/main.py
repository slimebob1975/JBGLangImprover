from fastapi import FastAPI, File, UploadFile, Request, Form, Response, BackgroundTasks
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.exceptions import RequestValidationError
from fastapi.exception_handlers import request_validation_exception_handler
from starlette.concurrency import run_in_threadpool
from contextlib import asynccontextmanager
import asyncio
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from dotenv import load_dotenv
from starlette.middleware.base import BaseHTTPMiddleware
import os, sys
import stat
import math
from zipfile import ZipFile, BadZipFile
from urllib.parse import unquote_plus
import shutil
import logging
import json
from datetime import datetime
import time
from app.src.JBGLanguageImprover import JBGLanguageImprover
from app.src.JBGDataRetention import delete_files, keep_debug_data, run_file_paths
from app.src.JBGBuildInfo import get_build_info
from app.src.JBGOpenAIPreflight import FAILURES, check_openai_model, validate_model_settings
from app.src.JBGReviewFailures import (FAILURES as REVIEW_FAILURES, ReviewFailure, ReviewFailed, as_review_failure)
from app.src.JBGReviewOutcome import sanitize_review_details
from app.src.JBGEditLevel import MIN_LEVEL, MAX_LEVEL, edit_level_config, get_edit_profile
from app.src.JBGPromptPolicy import (load_prompt_parts, load_prompt_catalog, resolve_review_prompt,
                                     InvalidPromptSelection)
import uuid

KEEP_FILES_DAYS = 0
KEEP_FILES_HOURS = 1

def clean_old_files(directory, logger, max_age_days=KEEP_FILES_DAYS, max_age_hours=KEEP_FILES_HOURS):
    now = time.time()
    max_age_seconds = (max_age_days * 24  + max_age_hours) * 3600  

    num_old_files_deleted = 0
    for filename in os.listdir(directory):
        filepath = os.path.join(directory, filename)
        if os.path.isfile(filepath):
            file_age = now - os.path.getmtime(filepath)
            if file_age > max_age_seconds:
                try:
                    os.remove(filepath)
                    logger.info(f"🧹 Deleted old file: {filename}")
                    num_old_files_deleted +=1
                except Exception as e:
                    logger.warning(f"⚠️ Could not delete {filename}: {e}")
    
    if num_old_files_deleted > 0:
        logger.info(f"🧼 Upload cleanup completed: {num_old_files_deleted} files deleted.")

def setup_run_logger(log_path):
    logger = logging.getLogger(f"run-{log_path}")
    logger.setLevel(logging.DEBUG)
    logger.propagate = False
    logger.handlers.clear()

    # File
    file_handler = logging.FileHandler(log_path, mode='w', encoding='utf-8')
    file_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))

    # Console (stdout)
    console_handler = logging.StreamHandler(sys.stdout)  # <== explicitly stdout
    console_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

    return logger

# We are using FastAPI for the backend
# ---------------------------------------------------------------------------
# Datahantering: städning på timer (inte bara vid nästa uppladdning)
# ---------------------------------------------------------------------------

CLEANUP_INTERVAL_SECONDS = 600          # var tionde minut
RESULT_RETENTION_SECONDS = 24 * 3600    # från publicering, aldrig senaste åtkomst
ABANDONED_RESULT_RETENTION_SECONDS = 3600
JOB_RETENTION_SECONDS = 3600            # färdiga jobb glöms efter en timme
UNFINISHED_JOB_RETENTION_SECONDS = 24 * 3600
cleanup_logger = logging.getLogger("jbg.cleanup")


def prune_jobs(now=None) -> int:
    """Tar bort gamla jobb ur minnet; pågående jobb får finnas kvar längre."""
    now = now if now is not None else time.time()
    removed = 0
    for job_id, job in list(jobs_lang.items()):
        age = now - job.get("created_at", now)
        limit = JOB_RETENTION_SECONDS if job.get("done") else UNFINISHED_JOB_RETENTION_SECONDS
        if age > limit:
            jobs_lang.pop(job_id, None)
            removed += 1
    return removed


def run_cleanup(logger) -> None:
    """Skilda gallringstider för uppladdningar, publicerade resultat och loggar."""
    clean_old_files(UPLOAD_DIR, logger, max_age_days=0, max_age_hours=1)
    clean_result_files(logger)
    clean_old_files(LOG_DIR, logger, max_age_days=30, max_age_hours=0)
    removed = prune_jobs()
    if removed:
        logger.info(f"🧼 Removed {removed} old jobs from memory.")


async def _periodic_cleanup():
    while True:
        await asyncio.sleep(CLEANUP_INTERVAL_SECONDS)
        try:
            run_cleanup(cleanup_logger)
        except Exception as ex:   # städningen får aldrig stoppa tjänsten
            cleanup_logger.warning(f"Periodic cleanup failed: {ex}")


@asynccontextmanager
async def lifespan(app):
    task = asyncio.create_task(_periodic_cleanup())
    try:
        yield
    finally:
        task.cancel()


app = FastAPI(lifespan=lifespan)

# Directories
UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG_DIR = "logs"
os.makedirs(LOG_DIR, exist_ok=True)
RESULTS_DIR = "results"
os.makedirs(RESULTS_DIR, exist_ok=True)

# In-memory job status store for language improvement jobs
# job_id -> {"status": str, "done": bool, "error": Optional[str]}
jobs_lang = {}

# Mount static folders
app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context={"request": request},
    )

class FrameOptionsMiddleware(BaseHTTPMiddleware):
    async def dispatch(self, request: Request, call_next):
        response: Response = await call_next(request)
        # Remove 'x-frame-options' if it exists (case-insensitive)
        if "x-frame-options" in response.headers:
            del response.headers["x-frame-options"]
        # Allow embedding from any origin (use with caution)
        response.headers["Content-Security-Policy"] = f"frame-ancestors {FRAME_ANCESTORS}"    
        return response

# Allow embedding via iframes
load_dotenv()
FRAME_ANCESTORS = os.getenv("FRAME_ANCESTORS", "*")
if not FRAME_ANCESTORS or FRAME_ANCESTORS == "*":
    print("⚠️ Warning: Using default FRAME_ANCESTORS='*'. Set in .env (localhost) or Azure App Settings (deployed).")
app.add_middleware(FrameOptionsMiddleware)

@app.get("/config")
def get_config():
    title = os.getenv("APP_TITLE", "JBG Klarspråkning")
    print(f" Appens titel: {title}")
    return {"title": title, "version": get_build_info(), "edit_level": edit_level_config()}

# Maximal längd på visat användarnamn (skydd mot orimliga rubrikvärden)
MAX_USER_DISPLAY_CHARS = 200

@app.get("/me")
def get_current_user(request: Request):
    """
    Namnet på den inloggade användaren, för raden "Inloggad som: …" i
    gränssnittet. Azure App Service-inloggningen lägger till rubriken
    X-MS-CLIENT-PRINCIPAL-NAME (URL-kodad) i varje anrop.

    Bara för visning: namnet används aldrig för behörighet, eftersom rubriken
    kan sättas av klienten om tjänsten nås utan Azures inloggning framför.
    Returnerar {"user": None} när ingen användare är känd, t.ex. lokalt.
    """
    raw_user = request.headers.get("X-MS-CLIENT-PRINCIPAL-NAME", "")
    user = unquote_plus(raw_user).strip()[:MAX_USER_DISPLAY_CHARS]
    return {"user": user or None}

def _load_review_catalog():
    return load_prompt_catalog(os.path.join(BASE_DIR, "policy"))


def _catalog_unavailable():
    status, message = FAILURES["upload_unavailable"]
    logging.getLogger("jbg.preflight").warning("Local prompt catalog unavailable")
    return JSONResponse({"detail": {"code": "upload_unavailable", "message": message}},
                        status_code=status, headers={"Cache-Control": "no-store"})


@app.get("/get_editable_prompt/")
def get_editable_prompt():
    # Keep the legacy response shape; use the same validated server default.
    try:
        catalog = _load_review_catalog()
        selected = next(v for v in catalog.variants if v.id == catalog.default_id)
    except (OSError, ValueError):
        return _catalog_unavailable()
    return JSONResponse({"editable_prompt": selected.editable_prompt}, headers={"Cache-Control": "no-store"})


@app.get("/review_prompts")
def get_review_prompts():
    try:
        return JSONResponse(_load_review_catalog().public(), headers={"Cache-Control": "no-store"})
    except (OSError, ValueError):
        return _catalog_unavailable()

def reject_upload(code):
    # All codes/messages are application-owned. No request values or upstream
    # error details enter the response or ordinary logs on a rejected upload.
    status, message = FAILURES[code]
    logging.getLogger("jbg.preflight").warning("Upload rejected before job: code=%s", code)
    return JSONResponse({"detail": {"code": code, "message": message}}, status_code=status)


@app.exception_handler(RequestValidationError)
async def safe_upload_validation_error(request: Request, exc: RequestValidationError):
    if request.url.path == "/upload/":
        return reject_upload("upload_form_invalid")
    return await request_validation_exception_handler(request, exc)


def valid_word_upload(file: UploadFile) -> bool:
    # Preserve the original filename only if it is a safe single component.
    # Inspect the ZIP directory, not document XML or extracted contents.
    name = file.filename or ""
    if (not name.lower().endswith(".docx") or len(name) <= 5
            or any(c in name for c in '/\\<>:"|?*')
            or any(ord(c) < 32 or ord(c) == 127 for c in name)):
        return False
    try:
        with ZipFile(file.file) as archive:
            for part in ("[Content_Types].xml", "word/document.xml"):
                info = archive.getinfo(part)
                if info.is_dir() or info.file_size == 0 or info.flag_bits & 1:
                    return False
        file.file.seek(0)
        return True
    except (BadZipFile, KeyError, OSError, ValueError):
        return False


@app.post("/upload/")
async def upload_file(
    background_tasks: BackgroundTasks,
    request: Request,
    file: UploadFile = File(...),
    api_key: str = Form(""),
    model: str = Form(""),
    editable_prompt: str = Form(""),
    prompt_id: str | None = Form(None),
    expected_prompt_version: str | None = Form(None),
    expected_prompt_policy_version: str | None = Form(None),
    temperature: float = Form(0.7),
    include_motivations: bool = Form(True),
    docx_mode: str = Form("tracked"),
    include_about_section: bool = Form(False),
    compute_lix: bool = Form(False),
    global_review: bool = Form(False),
    edit_level: int | None = Form(None, ge=MIN_LEVEL, le=MAX_LEVEL),
):
    # FastAPI may spool multipart data temporarily, but no service runtime
    # file, per-job logger, cleanup or job is created before these checks.
    api_key, model = api_key.strip(), model.strip()
    failure = validate_model_settings(api_key, model)
    if failure:
        return reject_upload(failure)
    if docx_mode not in {"simple", "tracked"} or not math.isfinite(temperature) or not 0 <= temperature <= 1:
        return reject_upload("upload_settings_invalid")
    if not await run_in_threadpool(valid_word_upload, file):
        return reject_upload("upload_file_invalid")

    # Resolve exactly once, before preflight, and keep the immutable snapshot
    # for the background job. FastAPI treats an explicit blank Form field as
    # missing; inspect the cached form to distinguish a blank id and reject
    # duplicate prompt fields rather than choosing an ambiguous value.
    form = await request.form()
    ids = form.getlist("prompt_id")
    overrides = form.getlist("editable_prompt")
    expected_versions = form.getlist("expected_prompt_version")
    expected_policies = form.getlist("expected_prompt_policy_version")
    if len(ids) > 1 or len(overrides) > 1 or len(expected_versions) > 1 or len(expected_policies) > 1:
        return reject_upload("upload_prompt_invalid")
    if ids:
        prompt_id = ids[0]
    if overrides:
        editable_prompt = overrides[0]
    try:
        catalog = await run_in_threadpool(_load_review_catalog)
    except (OSError, ValueError):
        return reject_upload("upload_unavailable")
    try:
        resolved = resolve_review_prompt(catalog, prompt_id, editable_prompt, edit_level)
    except InvalidPromptSelection:
        return reject_upload("upload_prompt_invalid")
    # A new GUI submits the two versions it actually displayed. If a
    # catalog/policy changes while a page is open, reject rather than silently
    # using different instructions. Old API clients may omit both fields.
    if expected_versions or expected_policies:
        if (len(expected_versions) != 1 or len(expected_policies) != 1
                or expected_versions[0] != resolved.variant.version
                or expected_policies[0] != resolved.policy_version):
            return reject_upload("upload_prompt_stale")
    full_prompt = resolved.prompt_policy
    prompt_customized = resolved.customized
    edit_profile = get_edit_profile(edit_level)

    failure = await check_openai_model(api_key, model)
    if failure:
        return reject_upload(failure)

    # Generate job ID and paths
    job_id = str(uuid.uuid4())
    input_path = os.path.join(UPLOAD_DIR, job_id + "_" + file.filename)
    output_path, partial_path, pending_path = result_paths(job_id)
    log_path = os.path.join(LOG_DIR, f"{job_id}.log")

    # Do not publish a job until persistence and logger setup have succeeded.
    # A rejected upload may be retried only when no background job was started.
    try:
        with open(input_path, "wb") as f:
            shutil.copyfileobj(file.file, f)
        logger = setup_run_logger(log_path)
        run_cleanup(logger)
    except Exception:
        delete_files([input_path], cleanup_logger)
        return reject_upload("upload_unavailable")

    jobs_lang[job_id] = {
        "status": "✅ Fil uppladdad.",
        "done": False,
        "error": None,
        "error_code": None,
        "created_at": time.time(),
    }

    logger.info(f"📥 Received file: {file.filename}")
    logger.info(f"Saving to: {input_path}")
    logger.info(f"🌡️ Temperature: {temperature}")
    logger.info(f"💬 Include motivations: {include_motivations}")
    logger.info(f"📝 DOCX markup mode: {docx_mode}")
    logger.info(f"ℹ️ Include 'Om klarspråkningen' section: {include_about_section}")
    logger.info(f"📊 Compute LIX: {compute_lix}")
    logger.info(f"🌐 Global review: {global_review}")
    logger.info("Edit level: %s; profile: %s; selected (local review)",
                edit_level, edit_profile.key if edit_profile else None)
    logger.info("Word-level tracked changes enabled by default (safe span fallback)")

    logger.info("Local prompt: id=%s; version=%s; policy=%s; customized=%s",
                resolved.variant.id, resolved.variant.version, resolved.policy_version, prompt_customized)

        # Background processing
    def run_language_improvement():
        def progress_callback(message: str):
            job = jobs_lang.get(job_id)
            if job is not None:
                job["status"] = message

        improver = None
        try:
            improver = JBGLanguageImprover(
                input_path=input_path,
                api_key=api_key,
                model=model,
                prompt_policy=full_prompt,
                temperature=temperature,
                include_motivations=include_motivations,
                docx_mode=docx_mode,
                logger=logger,
                progress_callback=progress_callback,
                include_about_section=include_about_section,
                prompt_customized=prompt_customized,
                prompt_id=resolved.variant.id,
                prompt_version=resolved.variant.version,
                prompt_label=resolved.variant.label,
                prompt_policy_version=resolved.policy_version,
                compute_readability=compute_lix,
                global_review=global_review,
                word_level_changes=True,
                edit_level=edit_level,
            )
            result = improver.run()
            try:
                outcome = improver.run_summary.review_outcome
                if outcome not in ("complete", "partial"):
                    raise ValueError("Invalid completed review outcome")
                # Stage in the results directory, then rename atomically. A
                # crash during a cross-filesystem move cannot publish a file.
                published_path = partial_path if outcome == "partial" else output_path
                details = summary_review_details(improver, outcome)
                shutil.move(result, pending_path)
                # The companion contains only sanitized counts and stable
                # codes. Write it before publication so a reader on another
                # instance sees it when the authoritative result appears.
                save_review_details(job_id, details, logger)
                # A move can preserve the renderer's older mtime. Stamp the
                # staged file just before atomic publication; all workers use
                # this immutable mtime, not job creation or last access.
                published_at = time.time()
                os.utime(pending_path, (published_at, published_at))
                os.replace(pending_path, published_path)
            except Exception:
                failure = ReviewFailure("result_write_failed", "job", "result")
                improver.mark_delivery_failure(failure)
                raise ReviewFailed(failure) from None

            job = jobs_lang.get(job_id)
            if job is not None:
                job.update(done=True, outcome=outcome, status=completed_message(outcome),
                           error=None, error_code=None, review_details=details)

        except Exception as exc:
            failure = as_review_failure(exc, "job", "pipeline")
            failure.log(logger)
            # Never serve a partial/stale result for a known failed job.
            delete_files([output_path, partial_path, pending_path, *detail_paths(job_id)], logger)
            job = jobs_lang.setdefault(job_id, {"created_at": time.time()})
            job.update(done=True, outcome="failed", error=failure.message, error_code=failure.code,
                       status=failure.message, review_details=summary_review_details(improver, "failed"))
        finally:
            # Uppladdningen och diagnostikfilerna (strukturfilen innehåller hela
            # dokumentets text) tas bort direkt, om de inte ska sparas för felsökning.
            if keep_debug_data():
                logger.info("🔍 JBG_KEEP_DEBUG_DATA is set: upload and diagnostic files are kept")
            else:
                # Also remove a partially rendered file left beside the upload
                # if saving or moving the result failed.
                suffix = "_tracked_changes" if docx_mode == "tracked" else "_simple_markup"
                rendered_path = os.path.splitext(input_path)[0] + suffix + ".docx"
                deleted = delete_files(run_file_paths(input_path) + [rendered_path], logger)
                logger.info(f"🧹 Deleted {deleted} run files (upload and diagnostics)")

    background_tasks.add_task(run_language_improvement)

    return JSONResponse({
    "job_id": job_id,
    "original_filename": file.filename
})

def failed_status(code, details=None):
    # Reconstruct the public response from the application-owned catalogue
    # rather than returning arbitrary strings from the in-memory job.
    if not isinstance(code, str) or code not in REVIEW_FAILURES:
        code = "review_failed"
    message = REVIEW_FAILURES[code][1]
    return JSONResponse(
        {"done": True, "outcome": "failed", "status": message, "error": message, "error_code": code,
         "review_details": sanitize_review_details(details, "failed")},
        status_code=500, headers={"Cache-Control": "no-store"},
    )


def result_paths(job_id):
    return (
        os.path.join(RESULTS_DIR, f"{job_id}.result.docx"),
        os.path.join(RESULTS_DIR, f"{job_id}.partial.result.docx"),
        os.path.join(RESULTS_DIR, f"{job_id}.pending"),
    )


def detail_paths(job_id):
    return (
        os.path.join(RESULTS_DIR, f"{job_id}.review.json"),
        os.path.join(RESULTS_DIR, f"{job_id}.review.pending"),
    )


def summary_review_details(improver, outcome):
    if improver is None:
        return None
    try:
        summary = improver.run_summary.to_dict()
        if isinstance(summary, dict):
            return sanitize_review_details(summary.get("review_details"), outcome)
    except Exception:
        pass  # Missing diagnostics must not hide a successful result or safe failure.
    return None


def save_review_details(job_id, details, logger):
    if details is None:
        return
    path, pending = detail_paths(job_id)
    try:
        # Keep a compact companion, NOT the opt-in run summary. Failure to
        # save details must not prevent a correctly labelled Word result.
        with open(pending, "w", encoding="utf-8") as file:
            json.dump(details, file, ensure_ascii=False)
        os.replace(pending, path)
    except Exception:
        logger.warning("Could not save safe review details")
        delete_files([path, pending], logger)


def published_review_details(job_id, outcome, job):
    if job is not None:
        details = sanitize_review_details(job.get("review_details"), outcome)
        if details is not None:
            return details
    path, _ = detail_paths(job_id)
    try:
        with open(path, "rb") as file:
            data = file.read(32769)
        if len(data) > 32768:
            return None
        return sanitize_review_details(json.loads(data), outcome)
    except (OSError, ValueError, UnicodeError, RecursionError):
        return None


def canonical_job_id(job_id):
    # Uploads create canonical UUID4 strings. Never derive paths from arbitrary
    # path components (including Windows separators or noncanonical UUIDs).
    try:
        value = uuid.UUID(job_id)
        return value.version == 4 and str(value) == job_id
    except (ValueError, AttributeError, TypeError):
        return False


def regular_file_stat(path):
    """Missing/nonregular files are not publications; other IO failures fail closed."""
    try:
        info = os.stat(path, follow_symlinks=False)
    except FileNotFoundError:
        return None
    return info if stat.S_ISREG(info.st_mode) else None


def result_candidates(job_id):
    complete, partial, _ = result_paths(job_id)
    candidates = []
    for path, outcome in ((complete, "complete"), (partial, "partial")):
        info = regular_file_stat(path)
        if info is not None:
            candidates.append((path, outcome, info))
    return candidates


def result_expired(info, now=None):
    now = time.time() if now is None else now
    return now >= info.st_mtime + RESULT_RETENTION_SECONDS


def published_result(job_id):
    if not canonical_job_id(job_id):
        return None, None, None
    try:
        candidates = result_candidates(job_id)
    except OSError:
        cleanup_logger.warning("Could not inspect published result")
        return None, None, None
    # Even an expired conflicting publication must not make its sibling valid.
    return candidates[0] if len(candidates) == 1 else (None, None, None)


def clean_result_files(logger, now=None):
    """Retain only published DOCX and its companion for the same fixed window.

    Never use a companion's access/write time to extend the window. Pending,
    orphaned and unrecognized artifacts keep the one-hour fallback. Concurrent
    missing files and IO errors are harmless; an expired file is unavailable
    even when its removal fails.
    """
    now = time.time() if now is None else now
    jobs = set()

    def remove_old_artifact(path):
        try:
            info = regular_file_stat(path)
            if info is not None and now > info.st_mtime + ABANDONED_RESULT_RETENTION_SECONDS:
                delete_files([path], logger)
        except OSError:
            logger.warning("Could not inspect abandoned result artifact")

    for filename in os.listdir(RESULTS_DIR):
        job_id, _, suffix = filename.partition(".")
        if canonical_job_id(job_id) and suffix in ("result.docx", "partial.result.docx", "review.json"):
            jobs.add(job_id)
        else:
            remove_old_artifact(os.path.join(RESULTS_DIR, filename))

    for job_id in jobs:
        companion, _ = detail_paths(job_id)
        try:
            candidates = result_candidates(job_id)
            if not candidates:
                remove_old_artifact(companion)
                continue
            if len(candidates) == 2:
                # An impossible/conflicting pair is never deliverable. When
                # either expires, delete the newer first so an IO failure
                # cannot expose a still-unexpired sibling by removing the
                # older one. If both are expired neither is deliverable.
                if any(result_expired(info, now) for _, _, info in candidates):
                    newer, older = sorted(candidates, key=lambda row: row[2].st_mtime, reverse=True)
                    delete_files([newer[0]], logger)
                    if regular_file_stat(newer[0]) is None:
                        delete_files([older[0], companion], logger)
                continue
            path, _, info = candidates[0]
            if result_expired(info, now):
                delete_files([path, companion], logger)
        except OSError:
            logger.warning("Could not inspect result artifacts for cleanup")


def completed_message(outcome):
    return ("Delvis granskning klar. Alla delar kunde inte granskas."
            if outcome == "partial" else "Språkgranskning klar.")


@app.get("/status/{job_id}")
def check_status(job_id: str):
    headers = {"Cache-Control": "no-store"}
    job = jobs_lang.get(job_id)
    if job is not None:
        if job.get("error") or job.get("error_code") or job.get("outcome") == "failed":
            return failed_status(job.get("error_code"), job.get("review_details"))
        if not job.get("done"):
            return JSONResponse(
                {"done": False, "status": job.get("status") or "Bearbetar dokument..."},
                status_code=202, headers=headers,
            )

    output_path, outcome, info = published_result(job_id)
    if info is not None and not result_expired(info) and (job is None or job.get("outcome", outcome) == outcome):
        return JSONResponse(
            {"done": True, "outcome": outcome, "status": completed_message(outcome),
             "review_details": published_review_details(job_id, outcome, job)},
            headers=headers,
        )
    if info is not None or job is not None:
        # A known expired or unavailable result is a delivery failure, not
        # a new model failure. Never expose its old companion/details.
        status, message = DOWNLOAD_ERRORS["download_result_unavailable"]
        return JSONResponse(
            {"done": True, "status": message, "error": message,
             "error_code": "download_result_unavailable"},
            status_code=status, headers=headers,
        )
    # Keep the existing unknown-job polling contract (may be another instance).
    return JSONResponse(
        {"done": False, "status": "Bearbetar dokument..."},
        status_code=202, headers=headers,
    )


# Delivery failures are distinct from model/review failures. Return fixed codes
# and never echo file paths, request headers, or ZIP exception messages.
DOWNLOAD_ERRORS = {
    "download_pending": (202, "Resultatfilen är inte klar ännu."),
    "download_result_unavailable": (404, "Resultatfilen är inte tillgänglig."),
    "download_range_not_supported": (400, "Hela resultatfilen måste hämtas på en gång."),
    "download_result_invalid": (500, "Resultatfilen kunde inte verifieras."),
}
DOWNLOAD_HEADERS = {"Cache-Control": "no-store", "Accept-Ranges": "none"}
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def download_error(code):
    status, message = DOWNLOAD_ERRORS[code]
    return JSONResponse({"error": message, "error_code": code}, status_code=status,
                        headers=DOWNLOAD_HEADERS)


def validated_download_stat(path):
    """Check the published ZIP in bounded chunks (no extraction or XML parsing).

    Compare metadata before/after validation; the service publishes unique
    paths atomically and never rewrites them. A concurrent cleanup during the
    subsequent transfer can still interrupt it; the client checks byte count.
    """
    before = os.stat(path)
    if not stat.S_ISREG(before.st_mode) or before.st_size <= 0:
        raise ValueError("Invalid result")
    with ZipFile(path) as archive:
        names = archive.namelist()
        if len(names) != len(set(names)):
            raise ValueError("Duplicate ZIP members")
        for part in ("[Content_Types].xml", "_rels/.rels", "word/document.xml"):
            info = archive.getinfo(part)
            if info.is_dir() or info.file_size == 0 or info.flag_bits & 1:
                raise ValueError("Invalid Word package")
        # testzip checks every member's CRC and detects truncated/corrupt data.
        if archive.testzip() is not None:
            raise ValueError("Invalid ZIP CRC")
    after = os.stat(path)
    if (before.st_dev, before.st_ino, before.st_size, before.st_mtime_ns) != (
        after.st_dev, after.st_ino, after.st_size, after.st_mtime_ns
    ):
        raise ValueError("Result changed during validation")
    return after


@app.get("/download/{job_id}")
def download_result(job_id: str, request: Request):
    if not canonical_job_id(job_id):
        return download_error("download_result_unavailable")
    # FileResponse supports range requests and may run its background deletion
    # even after a 206 response. Reject every Range request before touching the
    # published file, including malformed ranges or requests with If-Range.
    if "range" in request.headers:
        return download_error("download_range_not_supported")
    job = jobs_lang.get(job_id)
    if job is not None:
        if job.get("error") or job.get("error_code") or job.get("outcome") == "failed":
            response = failed_status(job.get("error_code"), job.get("review_details"))
            response.headers.update(DOWNLOAD_HEADERS)
            return response
        if not job.get("done"):
            return download_error("download_pending")
    output_path, outcome, info = published_result(job_id)
    if (not output_path or result_expired(info)
            or (job is not None and job.get("outcome") != outcome)):
        return download_error("download_result_unavailable")
    try:
        validated = validated_download_stat(output_path)
        # Recheck the deadline after potentially slow ZIP validation, not
        # just before it. Do not serve a replaced/re-stamped publication.
        if (result_expired(validated) or validated.st_mtime_ns != info.st_mtime_ns
                or validated.st_ino != info.st_ino or validated.st_dev != info.st_dev
                or validated.st_size != info.st_size):
            return download_error("download_result_unavailable")
        info = validated
    except FileNotFoundError:
        return download_error("download_result_unavailable")
    except Exception:
        # A corrupt ZIP, unsupported compression or IO error is a delivery
        # failure. Do not send bytes, delete the file, or expose exception text.
        cleanup_logger.warning("Download rejected: result validation failed")
        return download_error("download_result_invalid")

    filename = f"{job_id}.partial.docx" if outcome == "partial" else f"{job_id}.docx"
    # A response is not proof of saving to disk. Leave the immutable
    # result and companion for repeat access until their fixed expiry.
    return FileResponse(
        path=output_path,
        filename=filename,
        stat_result=info,
        headers={**DOWNLOAD_HEADERS, "X-JBG-Review-Outcome": outcome,
                 "X-JBG-Result-Size": str(info.st_size)},
        media_type=DOCX_MEDIA_TYPE,
    )


@app.get("/healthz")
def healthz():
    return {"ok": True}
