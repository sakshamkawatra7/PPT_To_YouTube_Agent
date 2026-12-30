import sqlite3
from pathlib import Path
import hashlib
from datetime import datetime, timedelta, timezone
import uuid
from contextlib import contextmanager

DB_PATH = Path(__file__).resolve().parent / "jobs.db"

# A failed YouTube upload is tried again by later uploading batches, up
# to this many tries in all, and only for videos made in the last
# UPLOAD_RETRY_DAYS days. Each try can use 1600 of the 10,000 free
# quota units a day, so a video that keeps failing must not be retried
# forever.
MAX_UPLOAD_ATTEMPTS = 3
UPLOAD_RETRY_DAYS = 7


def calculate_file_hash(file_path: Path) -> str:
    """
    Calculate the SHA-256 hash of a file.

    Reads the file in chunks to avoid loading
    the entire presentation into memory.
    """
    sha256 = hashlib.sha256()

    with open(file_path, "rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            sha256.update(chunk)

    return sha256.hexdigest()



def move_job_file(
    source_path: Path,
    destination_dir: Path,
    job_id: str,
) -> Path:
    """
    Move a job's input file to a destination directory
    without overwriting an existing file.

    The job ID provides a unique filename.
    """
    import shutil

    source_path = source_path.resolve()
    destination_dir = destination_dir.resolve()

    destination_dir.mkdir(parents=True, exist_ok=True)

    destination_path = (
        destination_dir
        / f"{source_path.stem}_{job_id[:8]}{source_path.suffix}"
    )

    if destination_path.exists():
        raise FileExistsError(
            f"Destination already exists: {destination_path}"
        )

    shutil.move(str(source_path), str(destination_path))

    return destination_path


@contextmanager
def get_connection():
    """
    Create a SQLite connection and ensure it is
    committed/rolled back and closed properly.
    """
    connection = sqlite3.connect(DB_PATH, timeout=30)
    connection.row_factory = sqlite3.Row

    try:
        yield connection
        connection.commit()

    except Exception:
        connection.rollback()
        raise

    finally:
        connection.close()



def initialize_database():
    """
    Create the jobs table if it does not already exist.
    Add new columns when upgrading an existing database.
    """
    with get_connection() as connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS jobs (
                job_id TEXT PRIMARY KEY,
                filename TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                status TEXT NOT NULL,
                created_at TEXT NOT NULL,
                output_path TEXT,
                stored_path TEXT
            )
        """)

        # Check which columns already exist.
        columns = {
            row["name"]
            for row in connection.execute(
                "PRAGMA table_info(jobs)"
            ).fetchall()
        }

        # Upgrade existing databases without deleting records.
        if "stored_path" not in columns:
            connection.execute("""
                ALTER TABLE jobs
                ADD COLUMN stored_path TEXT
            """)
        if "upload_status" not in columns:
            connection.execute("""
            ALTER TABLE jobs
            ADD COLUMN upload_status TEXT NOT NULL DEFAULT 'not_requested'
        """)

        # error:           why making the video failed
        # youtube_url:     the link of the uploaded video
        # upload_error:    why the last upload failed
        # upload_attempts: failed uploads so far (see MAX_UPLOAD_ATTEMPTS)
        new_columns = {
            "error": "TEXT",
            "youtube_url": "TEXT",
            "upload_error": "TEXT",
            "upload_attempts": "INTEGER NOT NULL DEFAULT 0",
        }
        for name, column_type in new_columns.items():
            if name not in columns:
                connection.execute(
                    f"ALTER TABLE jobs ADD COLUMN {name} {column_type}"
                )

        connection.execute("""
            CREATE INDEX IF NOT EXISTS
            idx_jobs_hash_created
            ON jobs (file_hash, created_at)
        """)

        # The name a file had when it was sent to the server, before
        # the random prefix was added (used for the YouTube title).
        connection.execute("""
            CREATE TABLE IF NOT EXISTS original_names (
                stored_name TEXT PRIMARY KEY,
                original_name TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)


def register_job(
    filename: str,
    file_hash: str,
    stored_path: Path,
):
    """
    Atomically check for a recent duplicate and
    register a new processing job if none exists.

    Returns:
        (True, job_id) if registered.
        (False, existing_job) if duplicate found.
    """
    cutoff_time = (
        datetime.now(timezone.utc) - timedelta(hours=24)
    ).isoformat()

    job_id = str(uuid.uuid4())

    with get_connection() as connection:
        # Acquire a write lock before checking for duplicates.
        connection.execute("BEGIN IMMEDIATE")

        existing_job = connection.execute(
            """
            SELECT *
            FROM jobs
            WHERE file_hash = ?
              AND created_at >= ?
              AND status IN ('processing', 'success')
            ORDER BY created_at DESC
            LIMIT 1
            """,
            (file_hash, cutoff_time),
        ).fetchone()

        if existing_job:
            return False, dict(existing_job)

        connection.execute(
            """
            INSERT INTO jobs (
                job_id,
                filename,
                file_hash,
                status,
                created_at,
                stored_path
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                job_id,
                filename,
                file_hash,
                "processing",
                datetime.now(timezone.utc).isoformat(),
                str(stored_path.resolve()),
            ),
        )

    return True, job_id



def update_job_status(
    job_id: str,
    status: str,
    output_path: str | None = None,
    error: str | None = None,
):
    """
    Update the status of a registered job.
    Optionally store the generated video path, or why the job failed.
    """
    allowed_statuses = {"processing", "success", "failed"}

    if status not in allowed_statuses:
        raise ValueError(f"Invalid job status: {status}")

    with get_connection() as connection:
        cursor = connection.execute(
            """
            UPDATE jobs
            SET status = ?,
                output_path = ?,
                error = ?
            WHERE job_id = ?
            """,
            (status, output_path, error, job_id),
        )

        if cursor.rowcount == 0:
            raise ValueError(f"Job not found: {job_id}")



def fail_interrupted_jobs() -> tuple[int, int]:
    """
    Mark work left unfinished by a run that stopped early as failed.

    Call this only while holding the batch lock. Then no other batch
    can be running, so any job still 'processing', or any upload still
    'pending' or 'uploading', belongs to a run that was stopped or
    crashed.

    Returns:
        (number of jobs marked failed, number of uploads marked failed)
    """
    with get_connection() as connection:
        jobs = connection.execute(
            """
            UPDATE jobs
            SET status = 'failed',
                error = 'The run stopped before this job finished.'
            WHERE status = 'processing'
            """
        ).rowcount

        # Not started yet: safe to retry later.
        uploads = connection.execute(
            """
            UPDATE jobs
            SET upload_status = 'failed',
                upload_error = 'The run stopped before this upload started.'
            WHERE upload_status = 'pending'
            """
        ).rowcount

        # Stopped half way: the video may already be on YouTube, so it
        # is never retried automatically (attempts set to the maximum).
        uploads += connection.execute(
            """
            UPDATE jobs
            SET upload_status = 'failed',
                upload_error = 'The run stopped during this upload. The '
                    || 'video may already be on YouTube: check YouTube '
                    || 'Studio. It will not be retried automatically.',
                upload_attempts = ?
            WHERE upload_status = 'uploading'
            """,
            (MAX_UPLOAD_ATTEMPTS,),
        ).rowcount

    return jobs, uploads


def find_uploads_to_retry() -> list[dict]:
    """
    Find videos that were made but whose upload failed, and that may be
    tried again: fewer than MAX_UPLOAD_ATTEMPTS failed tries, and made
    in the last UPLOAD_RETRY_DAYS days. Oldest first.
    """
    cutoff_time = (
        datetime.now(timezone.utc) - timedelta(days=UPLOAD_RETRY_DAYS)
    ).isoformat()

    with get_connection() as connection:
        jobs = connection.execute(
            """
            SELECT *
            FROM jobs
            WHERE status = 'success'
              AND upload_status = 'failed'
              AND upload_attempts < ?
              AND output_path IS NOT NULL
              AND created_at >= ?
            ORDER BY created_at
            """,
            (MAX_UPLOAD_ATTEMPTS, cutoff_time),
        ).fetchall()

    return [dict(job) for job in jobs]


def stop_upload_retries(job_id: str, reason: str):
    """Mark a failed upload as one that must not be tried again."""
    with get_connection() as connection:
        connection.execute(
            """
            UPDATE jobs
            SET upload_attempts = ?,
                upload_error = ?
            WHERE job_id = ?
            """,
            (MAX_UPLOAD_ATTEMPTS, reason, job_id),
        )


def find_recent_duplicate(file_hash: str):
    """
    Find an identical presentation submitted within
    the previous 24 hours.

    Failed jobs are excluded because they can be retried.
    """
    cutoff_time = (
        datetime.now(timezone.utc) - timedelta(hours=24)
    ).isoformat()

    with get_connection() as connection:
        job = connection.execute(
            """
            SELECT *
            FROM jobs
            WHERE file_hash = ?
              AND created_at >= ?
              AND status IN ('processing', 'success')
            ORDER BY created_at DESC
            LIMIT 1
            """,
            (file_hash, cutoff_time),
        ).fetchone()

    return dict(job) if job else None


def find_latest_job_by_filename(filename: str):
    """
    Find the most recent job for a file name, as it was when the job
    was registered (for uploads, the name with its random prefix).
    """
    with get_connection() as connection:
        job = connection.execute(
            """
            SELECT *
            FROM jobs
            WHERE filename = ?
            ORDER BY created_at DESC
            LIMIT 1
            """,
            (filename,),
        ).fetchone()

    return dict(job) if job else None


def update_job_stored_path(
    job_id: str,
    stored_path: Path | None,
):
    """
    Update the current location of a job's input file.
    Use None if the input file has been deleted.
    """
    path_value = (
        str(stored_path.resolve())
        if stored_path is not None
        else None
    )

    with get_connection() as connection:
        cursor = connection.execute(
            """
            UPDATE jobs
            SET stored_path = ?
            WHERE job_id = ?
            """,
            (path_value, job_id),
        )

        if cursor.rowcount == 0:
            raise ValueError(f"Job not found: {job_id}")


def update_upload_status(
    job_id: str,
    upload_status: str,
    youtube_url: str | None = None,
    error: str | None = None,
    count_attempt: bool = False,
):
    """
    Update the YouTube upload status independently
    of the video processing status.

    youtube_url is kept once set. error replaces the last upload error
    (None clears it). count_attempt=True adds one to upload_attempts,
    for a failed try that counts towards MAX_UPLOAD_ATTEMPTS.
    """
    allowed_statuses = {
        "not_requested",
        "pending",
        "uploading",
        "success",
        "failed",
    }

    if upload_status not in allowed_statuses:
        raise ValueError(
            f"Invalid upload status: {upload_status}"
        )

    with get_connection() as connection:
        cursor = connection.execute(
            """
            UPDATE jobs
            SET upload_status = ?,
                youtube_url = COALESCE(?, youtube_url),
                upload_error = ?,
                upload_attempts = upload_attempts + ?
            WHERE job_id = ?
            """,
            (upload_status, youtube_url, error, int(count_attempt), job_id),
        )

        if cursor.rowcount == 0:
            raise ValueError(f"Job not found: {job_id}")


def save_original_name(stored_name: str, original_name: str):
    """Remember the name a file was sent to the server with."""
    with get_connection() as connection:
        connection.execute(
            """
            INSERT OR REPLACE INTO original_names
                (stored_name, original_name, created_at)
            VALUES (?, ?, ?)
            """,
            (stored_name, original_name, datetime.now(timezone.utc).isoformat()),
        )


def find_original_name(stored_name: str) -> str | None:
    """The name a file was sent to the server with, or None."""
    with get_connection() as connection:
        row = connection.execute(
            "SELECT original_name FROM original_names WHERE stored_name = ?",
            (stored_name,),
        ).fetchone()

    return row["original_name"] if row else None
