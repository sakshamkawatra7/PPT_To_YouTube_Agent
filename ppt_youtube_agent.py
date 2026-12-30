from __future__ import annotations
import argparse, json, logging, logging.handlers, re, shutil, signal, subprocess, sys, time
from pathlib import Path
import os

import pymupdf
import edge_tts
import asyncio
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaFileUpload
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import contextmanager
import uuid

import job_registry

BASE = Path(__file__).resolve().parent
CONFIG_PATH = BASE / "config.json"
SCOPES = [
    "https://www.googleapis.com/auth/youtube.upload",    # upload videos
    "https://www.googleapis.com/auth/youtube.readonly",  # read channel name, used by --auth to confirm login
]

# Every setting config.json may contain. Anything else is probably a
# misspelling, which would otherwise be ignored without a word.
KNOWN_SETTINGS = {
    "input_dir", "work_dir", "output_dir",
    "voice", "rate", "volume", "max_script_chars_per_slide",
    "video_width", "video_height", "fps",
    "youtube_privacy", "youtube_category_id", "youtube_language",
    "youtube_tags", "channel_description_suffix",
    "made_for_kids", "contains_synthetic_media",
    "delete_input_after_success", "max_workers", "auto_upload",
    "slide_pause_seconds",
}

YOUTUBE_PRIVACY_VALUES = ("private", "unlisted", "public")

# Unknown settings already warned about, so a server retrying every few
# seconds doesn't repeat the same warning.
_warned_unknown_settings: set[str] = set()


def check_config(cfg: dict) -> list[str]:
    """
    Check the settings in config.json.

    Returns a list of problems, one sentence each; empty if all is well.
    Settings that are left out are fine: the code has a default for
    each of them, except the three folders, which are required.
    """
    problems = []

    def is_int(value):
        return isinstance(value, int) and not isinstance(value, bool)

    for key in ("input_dir", "work_dir", "output_dir"):
        if not isinstance(cfg.get(key), str) or not cfg.get(key).strip():
            problems.append(f'"{key}" is required and must be a folder name, such as "{key.split("_")[0]}".')

    privacy = cfg.get("youtube_privacy", "private")
    if privacy not in YOUTUBE_PRIVACY_VALUES:
        problems.append(
            f'"youtube_privacy" is {privacy!r}; it must be one of: '
            + ", ".join(YOUTUBE_PRIVACY_VALUES) + "."
        )

    for key in ("max_workers", "fps", "max_script_chars_per_slide"):
        if key in cfg and (not is_int(cfg[key]) or cfg[key] < 1):
            problems.append(f'"{key}" is {cfg[key]!r}; it must be a whole number of at least 1.')

    for key in ("video_width", "video_height"):
        if key in cfg and (not is_int(cfg[key]) or cfg[key] < 2 or cfg[key] % 2):
            problems.append(
                f'"{key}" is {cfg[key]!r}; it must be an even whole number, '
                "such as 1920 or 1080 (the video format needs even sizes)."
            )

    for key in ("rate", "volume"):
        if key in cfg and not (isinstance(cfg[key], str) and re.fullmatch(r"[+-]\d+%", cfg[key])):
            problems.append(f'"{key}" is {cfg[key]!r}; it must look like "+0%", "+10%" or "-10%".')

    for key in ("made_for_kids", "contains_synthetic_media", "delete_input_after_success", "auto_upload"):
        if key in cfg and not isinstance(cfg[key], bool):
            problems.append(f'"{key}" is {cfg[key]!r}; it must be true or false (without quotes).')

    for key in ("voice", "youtube_language", "channel_description_suffix"):
        if key in cfg and not isinstance(cfg[key], str):
            problems.append(f'"{key}" is {cfg[key]!r}; it must be text in quotes.')

    pause = cfg.get("slide_pause_seconds", 0.5)
    if not (isinstance(pause, (int, float)) and not isinstance(pause, bool) and 0 <= pause <= 10):
        problems.append(f'"slide_pause_seconds" is {pause!r}; it must be a number from 0 to 10, such as 0.5.')

    if "youtube_category_id" in cfg and not str(cfg["youtube_category_id"]).isdigit():
        problems.append(f'"youtube_category_id" is {cfg["youtube_category_id"]!r}; it must be a number, such as "27".')

    if "youtube_tags" in cfg and not (
        isinstance(cfg["youtube_tags"], list) and all(isinstance(t, str) for t in cfg["youtube_tags"])
    ):
        problems.append('"youtube_tags" must be a list of words in quotes, such as ["education", "learning"].')

    return problems


def load_config():
    """
    Read config.json, check it, and turn the folder settings into full paths.

    Unknown setting names are logged as warnings. Wrong values stop the
    program with a ValueError that lists every problem found.
    """
    try:
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(
            f"config.json is not valid JSON: {exc.msg} at line {exc.lineno}, "
            f"column {exc.colno}. Check for a missing comma or quote."
        ) from exc

    for key in sorted(set(cfg) - KNOWN_SETTINGS - _warned_unknown_settings):
        logging.warning(
            'config.json has an unknown setting "%s". It is ignored. '
            "Check its spelling.",
            key,
        )
        _warned_unknown_settings.add(key)

    problems = check_config(cfg)
    if problems:
        raise ValueError(
            "config.json has a problem:\n- " + "\n- ".join(problems)
        )

    for key in ("input_dir", "work_dir", "output_dir"):
        cfg[key] = str((BASE / cfg[key]).resolve())
    return cfg

# When agent.log reaches LOG_MAX_BYTES it is renamed agent.log.1 (older
# ones move up to .2 and .3) and a new agent.log is started, so the logs
# never take more than about 4 x 5 MB.
LOG_MAX_BYTES = 5 * 1024 * 1024
LOG_BACKUP_COUNT = 3


def setup_logging():
    log_dir = BASE / "logs"
    log_dir.mkdir(exist_ok=True)
    file_handler = logging.handlers.RotatingFileHandler(
        log_dir / "agent.log",
        maxBytes=LOG_MAX_BYTES,
        backupCount=LOG_BACKUP_COUNT,
        encoding="utf-8",
    )
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[file_handler, logging.StreamHandler(sys.stdout)],
        force=True,
    )
    # The Google sign-in library logs the sign-in address and, when you
    # come back from the browser, the one-time code. Keep both out of the
    # log. The address is still printed on screen, for when the browser
    # doesn't open by itself.
    logging.getLogger("google_auth_oauthlib.flow").setLevel(logging.WARNING)

def clean_text(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


# A line ending in one of these already has a natural pause or continues.
_LINE_END_PUNCTUATION = ".!?:;,…"
# Bullet characters typed at the start of a line, which shouldn't be spoken.
_TYPED_BULLET = re.compile(r"^[•▪‣◦●○■□➢►\-–—*]+\s+")


def text_to_script(text: str) -> str:
    """
    Turn text with one item per line (bullet points, notes) into one
    line for the narration.

    A line that doesn't end with punctuation gets a full stop when the
    next line starts a new item (a capital letter or a number), so
    bullet points are spoken as separate sentences with a pause between
    them. A line followed by a lowercase word is treated as a sentence
    that just wraps, and is left alone.
    """
    lines = []
    for line in re.split(r"[\n\v\r]+", text or ""):
        line = clean_text(_TYPED_BULLET.sub("", clean_text(line)))
        if line:
            lines.append(line)

    for i, line in enumerate(lines):
        next_line = lines[i + 1] if i + 1 < len(lines) else None
        starts_new_item = next_line is None or next_line[0].isupper() or next_line[0].isdigit()
        if starts_new_item and line[-1] not in _LINE_END_PUNCTUATION:
            lines[i] = line + "."

    return " ".join(lines)


def shape_texts(shapes):
    """
    Yield the text of every shape, one string per shape, including text
    inside grouped shapes and tables. A table gives one line per row,
    with its cells separated by commas.
    """
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from shape_texts(shape.shapes)
        elif getattr(shape, "has_table", False) and shape.has_table:
            rows = []
            for row in shape.table.rows:
                cells = [clean_text(cell.text) for cell in row.cells]
                cells = [cell for cell in cells if cell]
                if cells:
                    rows.append(", ".join(cells))
            if rows:
                yield "\n".join(rows)
        elif getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            if shape.text.strip():
                yield shape.text


def get_slide_notes(slide) -> str:
    """Return the speaker notes of one slide, or "" if it has none."""
    if not slide.has_notes_slide:
        return ""
    notes_frame = slide.notes_slide.notes_text_frame
    if notes_frame is None:
        return ""
    return text_to_script(notes_frame.text)

def is_hidden_slide(slide) -> bool:
    """
    Return True if the slide is hidden in PowerPoint.

    PowerPoint marks a hidden slide with show="0" on its <p:sld> element.
    LibreOffice leaves these slides out of the PDF, so they must be left
    out of the scripts too, or the scripts and images won't match.
    """
    return slide._element.get("show") in ("0", "false")


def extract_slide_scripts(pptx_path: Path, cfg: dict) -> list[str]:
    prs = Presentation(str(pptx_path))
    scripts = []
    for idx, slide in enumerate(prs.slides, start=1):
        if is_hidden_slide(slide):
            logging.info("Skipping hidden slide %s.", idx)
            continue

        script = get_slide_notes(slide)
        if not script:
            # Each shape (title, text box, table) is its own item, so it
            # ends with a pause too.
            script = " ".join(
                text_to_script(text) for text in shape_texts(slide.shapes)
            ).strip()
        if not script:
            script = f"Slide {idx}."
        limit = int(cfg.get("max_script_chars_per_slide", 5000))
        if len(script) > limit:
            logging.warning("Slide %s script clipped to %s characters.", idx, limit)
            script = script[:limit]
        scripts.append(script)

    if not scripts:
        raise ValueError(
            f"{pptx_path.name} has no visible slides. "
            "There is nothing to make a video from."
        )

    return scripts


def find_soffice() -> str:
    candidates = [
        shutil.which("soffice"),

        # macOS
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",

        # Windows
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",

        # Linux
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
    ]

    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return str(candidate)

    raise FileNotFoundError(
        "LibreOffice not found. Install LibreOffice and ensure "
        "its program folder is available in PATH."
    )

def find_ffmpeg() -> str:
    exe = shutil.which("ffmpeg")
    if not exe:
        raise FileNotFoundError("FFmpeg not found. Install FFmpeg and add its bin folder to PATH.")
    return exe


# Time limits for outside programs, in seconds. They are generous: each
# step normally takes seconds. Without them, a frozen program would make
# the batch wait forever while holding the batch lock.
LIBREOFFICE_TIMEOUT = 10 * 60
FFMPEG_CLIP_TIMEOUT = 5 * 60
FFMPEG_JOIN_TIMEOUT = 10 * 60
QUICK_COMMAND_TIMEOUT = 60


def _last_lines(text: str, count: int = 3) -> str:
    """Return the last few non-empty lines of a program's output, joined with " | "."""
    lines = [line.strip() for line in (text or "").splitlines() if line.strip()]
    return " | ".join(lines[-count:])


def _stop_process_tree(process: subprocess.Popen) -> None:
    """Stop a program and every process it started."""
    try:
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(process.pid)],
                capture_output=True,
            )
        else:
            # The program was started in its own process group (see
            # run_command), so this stops its helper processes too.
            os.killpg(process.pid, signal.SIGKILL)
    except OSError:
        pass  # It has already ended.


def run_command(cmd: list[str], description: str, timeout: int) -> subprocess.CompletedProcess:
    """
    Run an outside program, such as LibreOffice or FFmpeg.

    - If it runs longer than `timeout` seconds, stop it and every process
      it started, and raise an error.
    - If it fails, raise an error that includes the end of its own error
      output, not just the exit code.

    `description` says what was being done, for the error message, for
    example "LibreOffice converting MyFile.pptx to PDF".
    """
    if os.name == "nt":
        group = {"creationflags": subprocess.CREATE_NEW_PROCESS_GROUP}
    else:
        group = {"start_new_session": True}

    process = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        **group,
    )

    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _stop_process_tree(process)
        try:
            process.communicate(timeout=10)
        except subprocess.TimeoutExpired:
            pass
        raise RuntimeError(
            f"{description} took longer than {timeout} seconds and was stopped."
        )

    if process.returncode != 0:
        detail = _last_lines(stderr) or _last_lines(stdout) or "no error message"
        raise RuntimeError(
            f"{description} failed (exit code {process.returncode}): {detail}"
        )

    return subprocess.CompletedProcess(cmd, process.returncode, stdout, stderr)


def render_slides(pptx_path: Path, work: Path, width: int = 1920, height: int = 1080) -> list[Path]:
    pdf_dir = work / "pdf"
    img_dir = work / "slides"
    profile_dir = work / "libreoffice_profile"

    pdf_dir.mkdir(parents=True, exist_ok=True)
    img_dir.mkdir(parents=True, exist_ok=True)
    profile_dir.mkdir(parents=True, exist_ok=True)

    soffice = find_soffice()

    # Give every presentation its own LibreOffice user profile.
    profile_uri = profile_dir.resolve().as_uri()

    cmd = [
        soffice,
        "--headless",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(pdf_dir),
        str(pptx_path),
    ]

    logging.info("Rendering PowerPoint to PDF: %s", pptx_path.name)

    run_command(
        cmd,
        f"LibreOffice converting {pptx_path.name} to PDF",
        LIBREOFFICE_TIMEOUT,
    )

    pdf_path = pdf_dir / (pptx_path.stem + ".pdf")

    if not pdf_path.exists():
        raise RuntimeError(
            "LibreOffice did not create the expected PDF. "
            "Check whether the PPTX opens correctly."
        )

    doc = pymupdf.open(pdf_path)

    images = []

    try:
        for i, page in enumerate(doc):
            # Draw each slide at the size it will have in the video, so
            # FFmpeg doesn't have to enlarge it (which makes text soft).
            # A 16:9 slide fills width x height exactly; any other shape
            # fills as much as fits, and FFmpeg adds bars.
            zoom = min(width / page.rect.width, height / page.rect.height)
            pix = page.get_pixmap(
                matrix=pymupdf.Matrix(zoom, zoom),
                alpha=False,
            )

            out = img_dir / f"slide_{i+1:03d}.jpg"
            pix.save(out, jpg_quality=90)
            images.append(out)

    finally:
        doc.close()

    return images


async def make_tts(text: str, out_file: Path, cfg: dict):
    voice = cfg.get("voice", "en-IN-NeerjaNeural")
    communicate = edge_tts.Communicate(
        text=text, voice=voice,
        rate=cfg.get("rate", "+0%"),
        volume=cfg.get("volume", "+0%"),
    )
    await communicate.save(str(out_file))


# Text-to-speech uses an online service, so a short network problem can
# make one try fail. Each try may take up to TTS_TIMEOUT seconds; after
# a failure, wait TTS_RETRY_WAITS[n] seconds before the next try.
TTS_TIMEOUT = 120
TTS_RETRY_WAITS = (2, 5)


def make_tts_with_retry(text: str, out_file: Path, cfg: dict, label: str) -> None:
    """Run make_tts(), trying again after a failure. Raises the last error."""
    attempts = len(TTS_RETRY_WAITS) + 1
    for attempt in range(1, attempts + 1):
        try:
            asyncio.run(asyncio.wait_for(make_tts(text, out_file, cfg), TTS_TIMEOUT))
            if out_file.is_file() and out_file.stat().st_size > 0:
                return
            raise RuntimeError("the speech service returned no audio")
        except Exception as exc:
            out_file.unlink(missing_ok=True)
            if isinstance(exc, (asyncio.TimeoutError, TimeoutError)):
                exc = RuntimeError(f"no answer within {TTS_TIMEOUT} seconds")
            if attempt == attempts:
                raise RuntimeError(
                    f"Text-to-speech failed for {label} after {attempts} tries: {exc}"
                ) from exc
            wait = TTS_RETRY_WAITS[attempt - 1]
            logging.warning(
                "Text-to-speech failed for %s (try %s of %s): %s. Trying again in %s s.",
                label, attempt, attempts, exc, wait,
            )
            time.sleep(wait)


def probe_duration(ffmpeg: str, audio_path: Path) -> float:
    ffmpeg_path = Path(ffmpeg)

    # Look for ffprobe alongside ffmpeg first.
    ffprobe_name = "ffprobe.exe" if os.name == "nt" else "ffprobe"
    ffprobe_candidate = ffmpeg_path.with_name(ffprobe_name)

    if ffprobe_candidate.exists():
        ffprobe = str(ffprobe_candidate)
    else:
        # Fall back to searching the system PATH.
        ffprobe = shutil.which("ffprobe")

    if not ffprobe:
        raise FileNotFoundError(
            "FFprobe not found. Install FFmpeg and ensure FFprobe is available in PATH."
        )

    result = run_command(
        [
            ffprobe,
            "-v", "error",
            "-show_entries", "format=duration",
            "-of", "default=noprint_wrappers=1:nokey=1",
            str(audio_path),
        ],
        f"FFprobe measuring {audio_path.name}",
        QUICK_COMMAND_TIMEOUT,
    )

    return max(0.5, float(result.stdout.strip()))

def srt_time(seconds: float) -> str:
    ms = int(round(seconds * 1000))
    h, rem = divmod(ms, 3600000)
    m, rem = divmod(rem, 60000)
    s, ms = divmod(rem, 1000)
    return f"{h:02}:{m:02}:{s:02},{ms:03}"

# Longest subtitle shown at once, in characters (about two lines).
SUBTITLE_MAX_CHARS = 84


def subtitle_pieces(script: str) -> list[str]:
    """
    Split a slide's narration into subtitles: one per sentence, and a
    sentence longer than SUBTITLE_MAX_CHARS into roughly equal parts,
    split between words.
    """
    pieces = []
    for sentence in re.split(r"(?<=[.!?…])\s+", clean_text(script)):
        if not sentence:
            continue
        words = sentence.split(" ")
        parts = -(-len(sentence) // SUBTITLE_MAX_CHARS)  # rounded up
        target = len(sentence) / parts
        current = ""
        for word in words:
            if current and len(current) + 1 + len(word) > target * 1.15:
                pieces.append(current)
                current = word
            else:
                current = f"{current} {word}" if current else word
        if current:
            pieces.append(current)
    return pieces or [clean_text(script)]


def subtitle_cues(scripts: list[str], durations: list[float], pause: float) -> list[tuple[float, float, str]]:
    """
    Time the subtitles. Each slide's narration time is shared between
    its pieces by their length; the pause after a slide has no subtitle.
    Returns (start, end, text) for every subtitle.
    """
    cues = []
    elapsed = 0.0
    for script, duration in zip(scripts, durations):
        pieces = subtitle_pieces(script)
        total_chars = sum(len(piece) for piece in pieces) or 1
        start = elapsed
        for piece in pieces:
            end = start + duration * len(piece) / total_chars
            cues.append((start, end, piece))
            start = end
        elapsed += duration + pause
    return cues


def build_video(scripts: list[str], slide_images: list[Path], work: Path, out_mp4: Path, cfg: dict):
    ffmpeg = find_ffmpeg()
    audio_dir = work / "audio"
    segment_dir = work / "segments"
    audio_dir.mkdir(parents=True, exist_ok=True)
    segment_dir.mkdir(parents=True, exist_ok=True)

    durations = []
    audio_files = []
    for i, script in enumerate(scripts, start=1):
        audio = audio_dir / f"slide_{i:03d}.mp3"
        logging.info("Generating Indian-English narration for slide %s/%s...", i, len(scripts))
        make_tts_with_retry(script, audio, cfg, f"slide {i}")
        audio_files.append(audio)
        durations.append(probe_duration(ffmpeg, audio))

    width, height, fps = int(cfg.get("video_width", 1920)), int(cfg.get("video_height", 1080)), int(cfg.get("fps", 25))
    # Silence after each slide's narration, before the next slide.
    pause = float(cfg.get("slide_pause_seconds", 0.5))
    segment_paths = []
    for i, (image, audio, duration) in enumerate(zip(slide_images, audio_files, durations), start=1):
        segment = segment_dir / f"segment_{i:03d}.mp4"
        vf = f"scale={width}:{height}:force_original_aspect_ratio=decrease,pad={width}:{height}:(ow-iw)/2:(oh-ih)/2,setsar=1"
        # apad adds silence after the narration; -t cuts the clip at
        # narration + pause.
        cmd = [
            ffmpeg, "-y", "-loop", "1", "-framerate", str(fps), "-i", str(image), "-i", str(audio),
            "-vf", vf, "-af", "apad", "-t", f"{duration + pause:.3f}", "-r", str(fps),
            "-c:v", "libx264", "-preset", "veryfast", "-crf", "23",
            "-c:a", "aac", "-b:a", "160k", "-pix_fmt", "yuv420p",
            str(segment)
        ]
        run_command(cmd, f"FFmpeg making the clip for slide {i}", FFMPEG_CLIP_TIMEOUT)
        segment_paths.append(segment)

    concat_file = work / "concat.txt"
    # The list format puts each path in single quotes. A ' inside the
    # path must be written as '\'' (end quote, escaped quote, new quote).
    concat_file.write_text(
        "".join(
            "file '" + p.as_posix().replace("'", "'\\''") + "'\n"
            for p in segment_paths
        ),
        encoding="utf-8",
    )
    out_mp4.parent.mkdir(parents=True, exist_ok=True)
    run_command(
        [ffmpeg, "-y", "-f", "concat", "-safe", "0", "-i", str(concat_file), "-c", "copy", "-movflags", "+faststart", str(out_mp4)],
        "FFmpeg joining the clips",
        FFMPEG_JOIN_TIMEOUT,
    )

    # Subtitles: one per sentence, timed within each slide's narration.
    entries = [
        f"{n}\n{srt_time(start)} --> {srt_time(end)}\n{text}\n"
        for n, (start, end, text) in enumerate(subtitle_cues(scripts, durations, pause), start=1)
    ]
    out_mp4.with_suffix(".srt").write_text("\n".join(entries), encoding="utf-8")

    # Use the first slide as a simple 16:9 thumbnail.
    thumb = out_mp4.with_name(out_mp4.stem + "_thumbnail.jpg")
    run_command([ffmpeg, "-y", "-i", str(slide_images[0]), "-vf",
                 f"scale=1280:720:force_original_aspect_ratio=decrease,pad=1280:720:(ow-iw)/2:(oh-ih)/2",
                 "-frames:v", "1", str(thumb)],
                "FFmpeg making the thumbnail",
                QUICK_COMMAND_TIMEOUT)
    return out_mp4

def youtube_service(interactive: bool = False):
    """
    Return a YouTube API client using the saved login in token.json.

    If the saved login is missing, unreadable, expired or revoked:
    - interactive=True (used by --auth) opens the browser to sign in
      again and saves the new login;
    - interactive=False (used for uploads) stops with a clear message,
      because nobody may be at the computer to sign in.
    """
    creds_path = BASE / "credentials.json"
    token_path = BASE / "token.json"
    if not creds_path.exists():
        raise FileNotFoundError("credentials.json missing. Follow README OAuth setup and run --auth.")

    creds = None
    if token_path.exists():
        try:
            creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)
        except ValueError:
            # Covers an empty or damaged file (JSONDecodeError is a ValueError).
            logging.warning("Saved YouTube login in token.json is unreadable.")

    if creds and creds.valid:
        return build("youtube", "v3", credentials=creds)

    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
        except RefreshError:
            # Google refused to renew it: expired (every 7 days while the
            # app is in Testing mode) or access was removed.
            logging.warning("Saved YouTube login has expired or been revoked.")
            creds = None

    if not creds or not creds.valid:
        if not interactive:
            raise RuntimeError(
                "YouTube login is missing or has expired. Sign in again with "
                "./authenticate_youtube.sh (or: python ppt_youtube_agent.py --auth), "
                "then retry."
            )
        logging.info("Opening the browser to sign in to YouTube.")
        flow = InstalledAppFlow.from_client_secrets_file(str(creds_path), SCOPES)
        creds = flow.run_local_server(port=0)

    token_path.write_text(creds.to_json(), encoding="utf-8")
    return build("youtube", "v3", credentials=creds)

def video_title(file_name: str) -> str:
    """
    The YouTube title for a presentation: its name without .pptx, with
    _ and - as spaces. A file sent to the server is stored with a random
    prefix (a1b2c3d4_MyFile.pptx); the title uses the name it was sent
    with instead, which the server saved in jobs.db.
    """
    try:
        original = job_registry.find_original_name(file_name) or file_name
    except Exception:
        logging.exception("Could not look up the original name of %s", file_name)
        original = file_name
    return Path(original).stem.replace("_", " ").replace("-", " ").strip()[:100]


def upload_to_youtube(video_path: Path, cfg: dict, title: str | None = None, youtube=None):
    """
    Upload one video and return its YouTube video ID.

    Pass youtube (from youtube_service()) to reuse one login for
    several uploads.
    """
    youtube = youtube or youtube_service()
    clean_title = (title or video_path.stem.replace("_", " ").replace("-", " "))[:100]
    description = (
        f"{clean_title}\n\n"
        "In this video, the presentation slides are narrated in English.\n\n"
        + cfg.get("channel_description_suffix", "")
    )[:5000]
    body = {
        "snippet": {
            "title": clean_title,
            "description": description,
            "tags": cfg.get("youtube_tags", []),
            "categoryId": str(cfg.get("youtube_category_id", "27")),
            "defaultLanguage": cfg.get("youtube_language", "en")
        },
        "status": {
            "privacyStatus": cfg.get("youtube_privacy", "private"),
            "selfDeclaredMadeForKids": bool(cfg.get("made_for_kids", False)),
            "containsSyntheticMedia": bool(cfg.get("contains_synthetic_media", False))
        }
    }
    media = MediaFileUpload(str(video_path), mimetype="video/mp4", chunksize=8 * 1024 * 1024, resumable=True)
    request = youtube.videos().insert(part="snippet,status", body=body, media_body=media)
    response = None
    while response is None:
        status, response = request.next_chunk()
        if status:
            logging.info("YouTube upload: %.1f%%", status.progress() * 100)
    video_id = response["id"]
    logging.info("Uploaded: https://www.youtube.com/watch?v=%s", video_id)
    return video_id

def validate_pptx(pptx_path: Path) -> None:
    """
    Validate that the supplied file is a readable PowerPoint presentation.
    Raises ValueError with a user-friendly message if invalid.
    """

    if not pptx_path.exists():
        raise FileNotFoundError(
            f"PowerPoint file does not exist: {pptx_path}"
        )

    if not pptx_path.is_file():
        raise ValueError(
            f"Expected a file, but received: {pptx_path}"
        )

    if pptx_path.suffix.lower() != ".pptx":
        raise ValueError(
            f"Unsupported file format: {pptx_path.name}. "
            "Only .pptx files are supported."
        )

    if pptx_path.stat().st_size == 0:
        raise ValueError(
            f"{pptx_path.name} is empty."
        )

    try:
        Presentation(str(pptx_path))

    except Exception as exc:
        raise ValueError(
            f"{pptx_path.name} is not a valid or readable "
            "PowerPoint presentation. The file may be corrupted."
        ) from exc


def claim_output_folder(output_dir: Path, name: str) -> Path:
    """
    Create and return a new folder for a video: output_dir/name, or
    name_2, name_3 ... if that is already taken, so an earlier video
    with the same name is never replaced. Creating the folder is what
    claims it, so two runs can't pick the same one.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    number = 1
    while True:
        folder = output_dir / (name if number == 1 else f"{name}_{number}")
        try:
            folder.mkdir()
        except FileExistsError:
            number += 1
            continue
        if number > 1:
            logging.info(
                "%s already exists, so this video goes in %s.",
                output_dir / name,
                folder,
            )
        return folder


def process_pptx(pptx_path: Path, cfg: dict):
    pptx_path = pptx_path.resolve()

    validate_pptx(pptx_path)

    work = (
        Path(cfg["work_dir"])
        / f"{pptx_path.stem}_{int(time.time())}_{uuid.uuid4().hex[:8]}"
    )
    work.mkdir(parents=True, exist_ok=True)

    scripts = extract_slide_scripts(pptx_path, cfg)

    (work / "scripts.json").write_text(
        json.dumps(scripts, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    images = render_slides(
        pptx_path,
        work,
        int(cfg.get("video_width", 1920)),
        int(cfg.get("video_height", 1080)),
    )

    if len(images) != len(scripts):
        raise RuntimeError(
            f"Slide/image count mismatch: {len(scripts)} scripts "
            f"vs {len(images)} rendered slides."
        )

    
    # Generate the video and supporting files in the temporary work directory first.
    temp_out = work / f"{pptx_path.stem}.mp4"

    build_video(scripts, images, work, temp_out, cfg)

    # Only create the final output folder after video generation succeeds.
    presentation_output_dir = claim_output_folder(Path(cfg["output_dir"]), pptx_path.stem)

    out = presentation_output_dir / f"{pptx_path.stem}.mp4"

    # Move the completed video and its supporting files to the final folder.
    shutil.move(str(temp_out), str(out))
    shutil.move(
        str(temp_out.with_suffix(".srt")),
        str(out.with_suffix(".srt"))
    )

    temp_thumbnail = temp_out.with_name(temp_out.stem + "_thumbnail.jpg")
    final_thumbnail = out.with_name(out.stem + "_thumbnail.jpg")

    shutil.move(str(temp_thumbnail), str(final_thumbnail))

    logging.info("Video created: %s", out)

    # The work folder (PDF, slide images, audio, clips) is only needed
    # to find out what went wrong, so it is kept when a run fails and
    # deleted when it succeeds.
    shutil.rmtree(work, ignore_errors=True)

    return {
        "video": str(out),
        "youtube_url": None,
    }

def authenticate():
    svc = youtube_service(interactive=True)
    channels = svc.channels().list(part="snippet", mine=True).execute()
    items = channels.get("items", [])
    if not items:
        raise RuntimeError("OAuth succeeded, but no YouTube channel was returned for this Google account.")
    for item in items:
        logging.info("Authenticated YouTube channel: %s (%s)", item["snippet"]["title"], item["id"])
    logging.info("OAuth token saved. You can now upload automatically.")

@contextmanager
def batch_lock(lock_path: Path):
    """
    Hold an exclusive lock while one batch runs.

    Yields True if this run got the lock, or False if another batch
    already holds it. The operating system releases the lock when the
    file is closed, including when the program crashes or is killed,
    so a crashed run never blocks later runs.
    """
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    lock_file = open(lock_path, "a+")

    try:
        try:
            if os.name == "nt":
                import msvcrt
                lock_file.seek(0)
                msvcrt.locking(lock_file.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            yield False
            return

        try:
            yield True
        finally:
            if os.name == "nt":
                lock_file.seek(0)
                msvcrt.locking(lock_file.fileno(), msvcrt.LK_UNLCK, 1)

    finally:
        lock_file.close()


def save_youtube_url(video: Path, youtube_url: str) -> None:
    """Save the YouTube link next to the video, as <name>_youtube_url.txt."""
    url_file = video.parent / f"{video.stem}_youtube_url.txt"
    try:
        url_file.write_text(f"{youtube_url}\n", encoding="utf-8")
    except OSError:
        logging.exception(
            "Video uploaded successfully, but URL file could not be saved: %s",
            url_file,
        )


def process_next(upload=None, max_workers=None, log_busy=True):
    """
    Process every presentation waiting in input_ppt, unless another
    batch is already running.

    upload and max_workers default to the "auto_upload" and
    "max_workers" settings in config.json.
    Set log_busy=False to skip the "already running" warning, for
    callers that retry and log their own message.
    """
    cfg = load_config()
    setup_logging()

    if upload is None:
        upload = cfg.get("auto_upload", False)
    if max_workers is None:
        max_workers = cfg.get("max_workers", 2)

    lock_path = Path(cfg["work_dir"]) / "process_next.lock"

    with batch_lock(lock_path) as acquired:
        if not acquired:
            if log_busy:
                logging.warning(
                    "Another batch is already running. Skipping this run."
                )
            return {
                "status": "busy",
                "message": "Another batch is already running.",
            }

        return _process_batch(cfg, upload, max_workers)


def _process_batch(cfg, upload, max_workers):
    job_registry.initialize_database()

    # This runs inside the batch lock, so no other batch is running:
    # anything still marked as in progress was left by a run that died.
    # Without this, its files would be treated as duplicates for 24 hours.
    interrupted_jobs, interrupted_uploads = job_registry.fail_interrupted_jobs()

    if interrupted_jobs or interrupted_uploads:
        logging.warning(
            "Found work left by an interrupted run: marked %s job(s) and "
            "%s upload(s) as failed.",
            interrupted_jobs,
            interrupted_uploads,
        )

    input_dir = Path(cfg["input_dir"])
    input_dir.mkdir(parents=True, exist_ok=True)

    candidates = ready_files(sorted(
        p for p in input_dir.glob("*.pptx")
        if not p.name.startswith("~$")
    ))

    # Uploads that failed in an earlier batch, to try again (P4).
    retries = _find_uploads_to_retry() if upload else []

    if not candidates and not retries:
        logging.info("No .pptx files waiting in input_ppt.")
        return {
            "status": "idle",
            "message": "No PowerPoint files found."
        }

    max_workers = max(1, int(max_workers))

    if candidates:
        logging.info(
            "Starting batch processing: %s presentations, %s workers.",
            len(candidates),
            max_workers,
        )

    jobs_to_process = []
    results = []
    videos_to_upload = []

    for pptx in candidates:
        file_hash = job_registry.calculate_file_hash(pptx)

        is_new, job_info = job_registry.register_job(
            filename=pptx.name,
            file_hash=file_hash,
            stored_path=pptx,
        )

        if is_new:
            jobs_to_process.append({
                "pptx": pptx,
                "job_id": job_info,
            })

            logging.info(
                "Registered new job %s for %s",
                job_info,
                pptx.name,
            )
            continue

        logging.warning(
            "Duplicate detected: %s. Existing job: %s",
            pptx.name,
            job_info["job_id"],
        )

        result = {
            "file": pptx.name,
            "status": "duplicate",
            "duplicate_of": job_info["job_id"],
        }

        try:
            duplicate_path = job_registry.move_job_file(
                pptx,
                input_dir / "duplicates",
                uuid.uuid4().hex,
            )
            logging.info("Moved duplicate file to: %s", duplicate_path)
            result["moved_to"] = str(duplicate_path)
        except Exception:
            logging.exception("Could not move duplicate file: %s", pptx.name)

        results.append(result)

    with ThreadPoolExecutor(max_workers=max_workers) as executor:

        future_to_file = {
            executor.submit(
                process_pptx,
                job["pptx"],
                cfg,
            ): job
            for job in jobs_to_process
        }

        for future in as_completed(future_to_file):
            job = future_to_file[future]
            pptx = job["pptx"]
            job_id = job["job_id"]

            try:
                result = future.result()

            except Exception as exc:
                _record_failed_job(pptx, job_id, exc, input_dir, results)
                continue

            # The video exists now, so the job is a success even if a
            # step below goes wrong (P21). Such problems are logged and
            # listed under "warnings" in the result.
            result = {"file": pptx.name, "status": "success", **result}
            results.append(result)
            _finish_successful_job(pptx, job_id, result, cfg, input_dir)

            if upload:
                try:
                    job_registry.update_upload_status(job_id, "pending")
                except Exception:
                    logging.exception(
                        "Could not record the pending upload for %s", pptx.name
                    )
                videos_to_upload.append({
                    "file": pptx.name,
                    "video": Path(result["video"]),
                    "job_id": job_id,
                    "result": result,
                })

    # Older videos waiting for a retry go first, then this batch's videos.
    retried_uploads = []
    retry_items = []
    for job in retries:
        retry = {
            "file": job["filename"],
            "video": job["output_path"],
            "previous_error": job["upload_error"],
        }
        retried_uploads.append(retry)
        retry_items.append({
            "file": job["filename"],
            "video": Path(job["output_path"]),
            "job_id": job["job_id"],
            "result": retry,
        })

    if retry_items:
        logging.info(
            "Trying again %s upload(s) that failed before.", len(retry_items)
        )

    if upload:
        _upload_videos(retry_items + videos_to_upload, cfg)

    successful = sum(
        1 for item in results if item["status"] == "success"
    )
    failed = sum(
        1 for item in results if item["status"] == "failed"
    )
    duplicates = sum(
        1 for item in results if item["status"] == "duplicate"
    )

    logging.info(
        "Batch completed. Successful: %s, Failed: %s, Duplicates: %s",
        successful,
        failed,
        duplicates,
    )

    reply = {
        "status": "completed",
        "total": len(candidates),
        "successful": successful,
        "failed": failed,
        "duplicates": duplicates,
        "results": results,
    }
    if retried_uploads:
        reply["retried_uploads"] = retried_uploads
    return reply


# A file changed less than this many seconds ago may still be being
# copied into input_ppt/. It is measured twice, STILL_COPYING_WAIT
# seconds apart, and left for the next batch if it is still changing.
RECENT_CHANGE_SECONDS = 10
STILL_COPYING_WAIT = 2


def ready_files(paths: list[Path]) -> list[Path]:
    """
    Leave out files that are still being copied in.

    Only recently changed files are checked, so a batch waits only when
    there is a new file. A file sent to the server arrives in one step,
    so it doesn't change between the two looks and is processed at once.
    """
    def snapshot(path):
        try:
            info = path.stat()
        except FileNotFoundError:
            return None
        return info.st_size, info.st_mtime_ns, info.st_ctime_ns

    now = time.time()
    recent = {}
    for path in paths:
        info = snapshot(path)
        if info and now - max(info[1], info[2]) / 1e9 < RECENT_CHANGE_SECONDS:
            recent[path] = info

    if not recent:
        return paths

    time.sleep(STILL_COPYING_WAIT)

    ready = []
    for path in paths:
        if path in recent and snapshot(path) != recent[path]:
            logging.info(
                "%s is still being copied. It will be processed by the next batch.",
                path.name,
            )
            continue
        ready.append(path)
    return ready


def _record_failed_job(pptx: Path, job_id: str, exc: Exception, input_dir: Path, results: list) -> None:
    """Mark a job failed, with its reason, and move its file to failed/."""
    logging.error("Failed processing %s: %s", pptx.name, exc)

    try:
        job_registry.update_job_status(job_id, "failed", error=str(exc))
    except Exception:
        logging.exception("Could not mark the job failed: %s", pptx.name)

    try:
        stored_path = job_registry.move_job_file(
            pptx,
            input_dir / "failed",
            job_id,
        )
        job_registry.update_job_stored_path(job_id, stored_path)

    except Exception:
        logging.exception(
            "Could not move failed file: %s",
            pptx.name,
        )

    results.append({
        "file": pptx.name,
        "status": "failed",
        "error": str(exc),
    })


def _finish_successful_job(pptx: Path, job_id: str, result: dict, cfg: dict, input_dir: Path) -> None:
    """
    Record a made video in jobs.db and move (or delete) its presentation.

    Each step is tried on its own. A step that fails is logged and added
    to result["warnings"]; it doesn't make the job fail.
    """
    def warn(message):
        logging.exception("%s: %s", message, pptx.name)
        result.setdefault("warnings", []).append(message)

    try:
        job_registry.update_job_status(
            job_id,
            "success",
            output_path=result["video"],
        )
    except Exception:
        warn("The video was made, but jobs.db could not be updated")

    logging.info("Successfully processed: %s", pptx.name)

    try:
        if cfg.get("delete_input_after_success", False):
            pptx.unlink(missing_ok=True)
            job_registry.update_job_stored_path(job_id, None)
        else:
            stored_path = job_registry.move_job_file(
                pptx,
                input_dir / "processed",
                job_id,
            )
            job_registry.update_job_stored_path(job_id, stored_path)
    except Exception:
        warn("The video was made, but the presentation could not be moved out of input_ppt")


def _find_uploads_to_retry() -> list[dict]:
    """
    Failed uploads that may be tried again, leaving out any whose video
    file is gone (those are marked so they aren't looked at again).
    """
    retries = []
    for job in job_registry.find_uploads_to_retry():
        if Path(job["output_path"]).is_file():
            retries.append(job)
            continue
        logging.warning(
            "Can't retry the upload of %s: its video file no longer exists.",
            job["filename"],
        )
        job_registry.stop_upload_retries(
            job["job_id"],
            "The video file no longer exists, so the upload can't be retried.",
        )
    return retries


# YouTube error reasons that mean "no more uploads today". Every other
# upload would fail the same way, so the batch stops uploading, and the
# try isn't counted against the video.
YOUTUBE_LIMIT_REASONS = {"quotaExceeded", "dailyLimitExceeded", "uploadLimitExceeded"}


def _is_youtube_limit_error(exc: Exception) -> bool:
    if not isinstance(exc, HttpError):
        return False
    details = exc.error_details if isinstance(exc.error_details, list) else []
    return any(
        isinstance(detail, dict) and detail.get("reason") in YOUTUBE_LIMIT_REASONS
        for detail in details
    )


def _upload_videos(items: list[dict], cfg: dict) -> None:
    """
    Upload videos one at a time and record each outcome in jobs.db.

    Each item has "file", "video", "job_id" and "result"; the YouTube
    link, or the error, is added to item["result"].

    Failures that aren't the video's fault, a missing login or YouTube's
    daily limit, stop the uploads without using up the video's tries,
    so the next uploading batch tries again.
    """
    if not items:
        return

    def record(item, upload_status, **details):
        try:
            job_registry.update_upload_status(item["job_id"], upload_status, **details)
        except Exception:
            logging.exception(
                "Could not update the upload status for %s", item["file"]
            )

    def fail_rest(rest, message):
        for item in rest:
            item["result"]["upload_error"] = message
            record(item, "failed", error=message)

    try:
        youtube = youtube_service()
    except Exception as exc:
        logging.error("Can't upload to YouTube: %s", exc)
        fail_rest(items, str(exc))
        return

    for index, item in enumerate(items):
        logging.info("Uploading to YouTube: %s", item["file"])
        record(item, "uploading")

        try:
            video_id = upload_to_youtube(
                item["video"], cfg, title=video_title(item["file"]), youtube=youtube
            )

        except Exception as exc:
            if _is_youtube_limit_error(exc):
                message = (
                    "YouTube's daily upload limit has been reached. "
                    "The upload will be tried again by a later batch."
                )
                logging.error("%s (%s)", message, exc)
                fail_rest(items[index:], message)
                return

            logging.exception("YouTube upload failed for %s", item["file"])
            item["result"]["upload_error"] = str(exc)
            record(item, "failed", error=str(exc), count_attempt=True)
            continue

        youtube_url = f"https://www.youtube.com/watch?v={video_id}"
        item["result"]["youtube_url"] = youtube_url
        item["result"].pop("upload_error", None)
        record(item, "success", youtube_url=youtube_url)
        save_youtube_url(item["video"], youtube_url)

        logging.info(
            "Successfully uploaded %s: %s",
            item["file"],
            youtube_url,
        )


def main():
    parser = argparse.ArgumentParser(description="PowerPoint to narrated YouTube video agent")
    parser.add_argument("--input", help="Process one .pptx file")
    upload_group = parser.add_mutually_exclusive_group()

    upload_group.add_argument(
        "--upload",
        action="store_true",
        help="Upload the videos to YouTube (with --process-next or --input). "
             'For --process-next, the default comes from "auto_upload" in config.json',
    )

    upload_group.add_argument(
        "--no-upload",
        action="store_true",
        help="Don't upload, even if \"auto_upload\" is true in config.json",
    )
    parser.add_argument("--auth", action="store_true", help="Authenticate the YouTube channel")
    parser.add_argument("--process-next", action="store_true", help="Process all .pptx files in input_ppt")
    args = parser.parse_args()
    setup_logging()

    # Log any error before stopping, so it is in logs/agent.log as well
    # as on screen.
    try:
        cfg = load_config()
        if args.auth:
            authenticate()
        elif args.input:
            # Check the login before making the video, so an expired login
            # stops the run at once instead of after the video is made.
            youtube = youtube_service() if args.upload else None
            result = process_pptx(Path(args.input), cfg)
            if args.upload:
                video = Path(result["video"])
                video_id = upload_to_youtube(video, cfg, youtube=youtube)
                result["youtube_url"] = f"https://www.youtube.com/watch?v={video_id}"
                save_youtube_url(video, result["youtube_url"])
            print(json.dumps(result, indent=2))
        elif args.process_next:
            # None means "use auto_upload from config.json".
            upload = True if args.upload else False if args.no_upload else None
            result = process_next(upload=upload)
            print(json.dumps(result, indent=2))
        else:
            parser.print_help()
    except Exception:
        logging.exception("Stopped because of an error.")
        sys.exit(1)

if __name__ == "__main__":
    main()
