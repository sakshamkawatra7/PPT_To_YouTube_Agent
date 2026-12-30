from pathlib import Path
import glob, logging, shutil, time, uuid
from fastapi import BackgroundTasks, FastAPI, UploadFile, File, HTTPException
from ppt_youtube_agent import load_config, process_next, setup_logging, validate_pptx
import job_registry

app = FastAPI(title="PPT-to-YouTube Agent", version="1.0")
# Logging first, so any config.json warnings are written to the log.
setup_logging()
cfg = load_config()
job_registry.initialize_database()

@app.get("/health")
def health():
    return {"status": "ok", "service": "ppt-to-youtube-agent"}

@app.post("/process-next")
def run_queue():
    """Run a batch. It uploads only if "auto_upload" is true in config.json."""
    try:
        return process_next()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))

# How often a background batch retries while another batch is running,
# and how long it keeps trying before leaving the file for the next batch.
BATCH_RETRY_SECONDS = 5
BATCH_MAX_WAIT_SECONDS = 2 * 60 * 60


def run_batch_in_background():
    """
    Start a batch after an upload.

    If another batch is already running, try again every few seconds
    until it ends. The uploaded file is already in input_ppt/, so the
    batch that starts next is certain to find it.
    """
    deadline = time.monotonic() + BATCH_MAX_WAIT_SECONDS
    logged_waiting = False

    try:
        while True:
            result = process_next(log_busy=False)

            if result.get("status") != "busy":
                return

            if not logged_waiting:
                logging.info(
                    "A batch is already running. The uploaded file will be "
                    "processed as soon as it finishes."
                )
                logged_waiting = True

            if time.monotonic() >= deadline:
                logging.warning(
                    "Stopped waiting for the running batch after %s seconds. "
                    "The uploaded file will be processed by the next batch.",
                    BATCH_MAX_WAIT_SECONDS,
                )
                return

            time.sleep(BATCH_RETRY_SECONDS)

    except Exception:
        logging.exception("Background batch failed.")


@app.post("/upload-and-process", status_code=202)
def upload_and_process(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
):
    """
    Queue one presentation for processing and reply at once.

    The file is written to input_ppt/uploads/ first and only moved into
    input_ppt/ once it is complete and valid, so a batch never sees a
    half-written file. The video is made by a batch, which this endpoint
    starts in the background, with the same duplicate check, job history
    and worker limit as every other batch.
    """
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Upload a .pptx PowerPoint file.")

    input_dir = Path(cfg["input_dir"])
    uploads_dir = input_dir / "uploads"
    uploads_dir.mkdir(parents=True, exist_ok=True)

    # The random prefix stops two uploads with the same name overwriting each other.
    stored_name = f"{uuid.uuid4().hex[:8]}_{Path(file.filename).name}"
    staging_path = uploads_dir / stored_name

    with staging_path.open("wb") as out:
        shutil.copyfileobj(file.file, out)

    try:
        validate_pptx(staging_path)
    except ValueError as exc:
        failed_dir = input_dir / "failed"
        failed_dir.mkdir(exist_ok=True)
        staging_path.replace(failed_dir / stored_name)
        raise HTTPException(status_code=400, detail=str(exc))

    # Remember the name without the prefix, for the YouTube title.
    job_registry.save_original_name(stored_name, Path(file.filename).name)

    # A rename within one folder tree is atomic: the file appears in
    # input_ppt/ complete, never half written.
    staging_path.replace(input_dir / stored_name)

    background_tasks.add_task(run_batch_in_background)

    return {
        "status": "queued",
        "file": stored_name,
        "message": "The presentation is queued. Its video will be made by the next batch.",
        "status_url": f"/jobs/{stored_name}",
    }


def job_reply(job: dict) -> dict:
    """Describe a job from jobs.db, leaving out details that are empty."""
    reply = {
        "file": job["filename"],
        "status": job["status"],
        "error": job.get("error"),
        "upload_status": job["upload_status"],
        "youtube_url": job.get("youtube_url"),
        "upload_error": job.get("upload_error"),
        "video": job["output_path"],
        "job_id": job["job_id"],
        "created_at": job["created_at"],
    }
    return {key: value for key, value in reply.items() if value is not None}


@app.get("/jobs/{file_name}")
def job_status(file_name: str):
    """
    Report what happened to an uploaded presentation.

    Use the file name returned by /upload-and-process, including its
    random prefix. Possible statuses:

    - queued:     waiting in input_ppt/ for a batch to start
    - processing: a batch is making its video
    - success:    the video is made ("video" gives its path; after an
                  upload, "youtube_url" gives its link, or
                  "upload_error" says why the upload failed)
    - failed:     making the video failed ("error" says why)
    - duplicate:  the same presentation was processed in the last 24 hours
    - rejected:   it was not a valid presentation
    """
    if Path(file_name).name != file_name or not file_name.lower().endswith(".pptx"):
        raise HTTPException(
            status_code=400,
            detail="Give the file name returned by /upload-and-process.",
        )

    job = job_registry.find_latest_job_by_filename(file_name)
    if job:
        return job_reply(job)

    input_dir = Path(cfg["input_dir"])

    if (input_dir / file_name).is_file():
        return {
            "file": file_name,
            "status": "queued",
            "message": "Waiting for a batch to start.",
        }

    # Duplicates are moved with an extra suffix: <name>_<8 characters>.pptx
    stem = Path(file_name).stem
    duplicates = sorted(
        (input_dir / "duplicates").glob(glob.escape(stem) + "_*.pptx")
    )
    if duplicates:
        reply = {
            "file": file_name,
            "status": "duplicate",
            "message": "The same presentation was processed in the last 24 hours.",
        }
        original = job_registry.find_recent_duplicate(
            job_registry.calculate_file_hash(duplicates[-1])
        )
        if original:
            reply["duplicate_of"] = job_reply(original)
        return reply

    if (input_dir / "failed" / file_name).is_file():
        return {
            "file": file_name,
            "status": "rejected",
            "message": "The file was not a valid PowerPoint presentation.",
        }

    # The file may have been registered while the folders were checked.
    job = job_registry.find_latest_job_by_filename(file_name)
    if job:
        return job_reply(job)

    raise HTTPException(status_code=404, detail="No upload with this name was found.")
