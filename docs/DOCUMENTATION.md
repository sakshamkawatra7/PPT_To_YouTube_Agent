# PPT to YouTube Agent: Documentation

This guide explains the project to someone who has never seen it: what it does,
how to set it up, how to run it, and how the code works.

## Contents

1. [What the application does](#1-what-the-application-does)
2. [Setup](#2-setup)
3. [Starting the application](#3-starting-the-application)
4. [Parameters](#4-parameters): command options, `config.json` settings, server endpoints
5. [Code walkthrough](#5-code-walkthrough): every function, in the order it runs
6. [Data and folders](#6-data-and-folders): where files go, what's private, what you can delete
7. [Known problems and improvements](#7-known-problems-and-improvements)

---

## 1. What the application does

You give it a PowerPoint file (`.pptx`). It makes a narrated video from it and,
if you ask, uploads that video to YouTube.

```
PowerPoint file
   │
   ├─► text to speak for each slide (speaker notes, or the slide's own text)
   │      └─► spoken audio, one MP3 per slide
   │
   ├─► a picture of each slide
   │
   └─► audio + pictures joined into one MP4 video
          └─► (optional) uploaded to your YouTube channel
```

Everything runs on your own computer except two online services:

| Service | Used for | Cost |
|---|---|---|
| Microsoft Edge text-to-speech (`edge-tts`) | Turning text into speech | Free, needs internet, no account |
| YouTube Data API | Uploading videos | Free, with a daily limit (about 6 uploads a day) |

### Main files

| File | What it is |
|---|---|
| `ppt_youtube_agent.py` | The application: all video-making and upload code |
| `job_registry.py` | Keeps a history of every run in a small database, `jobs.db` |
| `server.py` | A local web server that lets other tools start the application |
| `config.json` | Settings: voice, video size, YouTube privacy and so on |
| `n8n_workflow.json` | An optional n8n automation that calls the server every 10 minutes |
| `*.sh` | Shortcut scripts for Mac and Linux |
| `*.bat` | The same shortcut scripts for Windows |
| `README.md` | A short introduction, pointing to this guide |
| `credentials.json` | Identifies the app to Google. Private, never commit it |
| `token.json` | Your saved YouTube login. Private, never commit it |

---

## 2. Setup

These steps are for a Mac. Windows steps are in the project `README.md`.

### 2.1 Install the tools

| Tool | Why it's needed | Install |
|---|---|---|
| Python 3.11 or newer | Runs the application (tested with 3.13) | https://www.python.org/downloads/ |
| LibreOffice | Turns the PowerPoint into a PDF | `brew install --cask libreoffice` |
| FFmpeg | Builds the video | `brew install ffmpeg` |

Check they work:

```bash
python3 --version
ffmpeg -version
soffice --version
```

### 2.2 Create the Python environment

Run this from the project folder. It creates a private Python environment called
`.ytagent` and installs the packages the project needs.

```bash
python3 -m venv .ytagent
source .ytagent/bin/activate
pip install -r requirements.txt
chmod +x *.sh
```

`chmod +x` lets you run the shortcut scripts, such as `./run_once.sh`.

### 2.3 Connect a YouTube channel

This is only needed for uploading. You can make videos without it.

**In Google Cloud** (https://console.cloud.google.com/), signed in with any Google account:

1. Create a new project. Billing is not needed.
2. Turn on **YouTube Data API v3** for that project.
3. Set up the **OAuth consent screen**: choose **External**, then add the Gmail
   address that owns your YouTube channel under **Test users**.
4. Create an **OAuth client** of type **Desktop app**, download its JSON file,
   rename it to `credentials.json` and put it in the project folder.

**On your computer:**

```bash
./authenticate_youtube.sh
```

A browser opens. Choose the channel's Google account, click past the "Google
hasn't verified this app" warning (**Advanced → Go to ...**) and allow both
permissions. The terminal then shows your channel:

```
Authenticated YouTube channel: <channel name> (UC...)
```

Your login is saved in `token.json`.

**The login expires every 7 days** while the Google app is in Testing mode. When
it has expired, an upload run stops with this message:

```
YouTube login is missing or has expired. Sign in again with ./authenticate_youtube.sh
(or: python ppt_youtube_agent.py --auth), then retry.
```

Sign in again with:

```bash
./authenticate_youtube.sh
```

It notices the expired login, opens the browser, and saves the new login. There's
no need to delete `token.json` first.

**Only `--auth` opens the browser.** Upload runs never do, because they may be
started by n8n or the server with nobody at the computer to sign in. They stop
with the message above instead.

How the saved login is handled, in `youtube_service()`:

| Saved login | `--auth` | Upload run |
|---|---|---|
| Valid | Used | Used |
| Expired, but Google renews it | Renewed and saved | Renewed and saved |
| Expired or revoked, Google refuses (`invalid_grant`) | Opens the browser | Stops with the message |
| `token.json` missing, empty or damaged | Opens the browser | Stops with the message |
| No internet while renewing | Stops with a network error, no browser | Stops with a network error |

---

## 3. Starting the application

There are two ways in:

- **Terminal:** you run a command, it does the work and stops. Every terminal
  command goes through the function `main()` in `ppt_youtube_agent.py`.
- **Server:** you start it once and it keeps running, waiting for requests. It
  starts in `server.py`.

Both use the same functions to make the video.

### 3.1 All the ways to start it

Run every command from the project folder.

| Purpose | Command | Stops by itself? | Uploads? |
|---|---|---|---|
| Make videos for every file in `input_ppt/` | `./run_once.sh` | Yes | Only if `auto_upload` is `true` |
| Make videos and upload them | `./run_and_upload.sh` | Yes | Yes |
| Make one video from any file | `.ytagent/bin/python ppt_youtube_agent.py --input "path/to/file.pptx"` | Yes | No |
| Log in to YouTube | `./authenticate_youtube.sh` | Yes | No |
| Start the server | `./start_agent.sh` | No, press `Ctrl+C` | Only if `auto_upload` is `true` |
| Automate with n8n | `./start_n8n.sh`, then import `n8n_workflow.json` (see 3.4) | No, press `Ctrl+C` | Only if `auto_upload` is `true` |

The shortcut scripts are thin wrappers. Each one goes to the project folder,
activates `.ytagent` and runs one command:

| Script | Runs |
|---|---|
| `run_once.sh` | `python ppt_youtube_agent.py --process-next` |
| `run_and_upload.sh` | `python ppt_youtube_agent.py --process-next --upload` |
| `authenticate_youtube.sh` | `python ppt_youtube_agent.py --auth`, then waits for Enter |
| `start_agent.sh` | `python -m uvicorn server:app --host 127.0.0.1 --port 8000` |
| `start_n8n.sh` | `n8n`, with two settings (see 3.4). It doesn't use `.ytagent` |

On Windows, use the `.bat` file with the same name, such as `run_once.bat`.
They do the same, using `.ytagent\Scripts\activate`.

### 3.2 A first run

1. Copy a presentation into the input folder:
   ```bash
   cp ppts/Renewable_Energy_Basics_Test.pptx input_ppt/
   ```
2. Make the video:
   ```bash
   ./run_once.sh
   ```
3. The last log lines should be:
   ```
   Video created: .../output_videos/Renewable_Energy_Basics_Test/Renewable_Energy_Basics_Test.mp4
   Successfully processed: Renewable_Energy_Basics_Test.pptx
   Batch completed. Successful: 1, Failed: 0
   ```
4. The video is in `output_videos/<presentation name>/`, and the presentation has
   moved to `input_ppt/processed/`.

The same presentation can't be processed again for 24 hours. The application
treats it as a duplicate and moves it to `input_ppt/duplicates/`.

### 3.3 Using the server

Start it in one terminal:

```bash
./start_agent.sh
```

Then send requests from a second terminal:

| Request | What it does |
|---|---|
| `curl http://127.0.0.1:8000/health` | Checks the server is running |
| `curl -X POST http://127.0.0.1:8000/process-next` | Same as `./run_once.sh` |
| `curl -X POST -F "file=@path/to/file.pptx" http://127.0.0.1:8000/upload-and-process` | Sends one presentation to be made into a video. Replies at once |
| `curl http://127.0.0.1:8000/jobs/<file name>` | Shows what happened to a presentation you sent |

The server only accepts requests from your own computer (`127.0.0.1`). It has no
password, so don't expose it to the internet.

### 3.4 Using n8n (optional)

n8n is an automation tool. The included workflow sends `POST /process-next` to
the server every 10 minutes, so any presentation you drop into `input_ppt/` is
turned into a video automatically.

The self-hosted version used here is free. Don't use n8n Cloud: it's paid, and
it couldn't reach a server on your computer anyway.

**Install it once.** n8n needs Node.js 24 or newer (https://nodejs.org/):

```bash
npm install -g n8n
n8n --version
```

npm prints hundreds of `npm warn` lines while installing. They're normal. Only
lines starting with `npm error` mean something went wrong.

**Start it.** Keep each of these running in its own terminal tab:

1. The server: `./start_agent.sh`
2. n8n: `./start_n8n.sh`

Then open http://localhost:5678. Type `localhost`, not `127.0.0.1`. The first
time, n8n asks you to create an owner account. The account is stored only on
your computer.

**Import the workflow once.**

1. Click **Create workflow**.
2. Choose **⋯ → Import from File…** and select `n8n_workflow.json`.
3. Click **Execute workflow** to test it. Both boxes should get a green tick.
   Double-click a box to see what it returned.
4. Click **Publish**. From now on, it runs every 10 minutes.

n8n must run on the same computer as the server.

**What `start_n8n.sh` sets.** Plain `n8n` would work too, but with two
problems:

| Setting | Why |
|---|---|
| `N8N_LISTEN_ADDRESS=127.0.0.1` | By default n8n accepts connections from the whole network, so anyone on the same Wi-Fi could open it. This keeps it to your computer |
| `N8N_SECURE_COOKIE=false` | By default n8n's login only works over HTTPS. Chrome makes an exception for `localhost`, but Safari doesn't. This allows plain `http://`. It's safe only because of the first setting: the login cookie never leaves your computer |

n8n works only while the computer is awake and both terminals are running.

The batches n8n starts upload to YouTube only if `"auto_upload"` is `true` in
`config.json` (see 4.2).

---

## 4. Parameters

There are three places to control the application:

- **Command options:** typed after `ppt_youtube_agent.py`. They choose *what* to do.
- **`config.json`:** settings that apply to every run, such as the voice and
  YouTube privacy.
- **Server endpoints:** the addresses the server answers on.

### 4.1 Command options

```bash
.ytagent/bin/python ppt_youtube_agent.py [option]
```

| Option | Needs a value? | What it does |
|---|---|---|
| `--process-next` | No | Makes videos for **every** `.pptx` in `input_ppt/` (despite the name, not just the next one) |
| `--upload` | No | Used with `--process-next` or `--input`: also uploads the videos |
| `--no-upload` | No | Used with `--process-next`: don't upload, even if `auto_upload` is `true` in `config.json` |
| `--input FILE` | Yes, a file path | Makes one video from `FILE`, which can be in any folder |
| `--auth` | No | Logs in to YouTube and shows your channel name |
| `-h`, `--help` | No | Shows the list of options |
| *(none)* | | Same as `--help` |

**Only one action runs.** The application checks the options in this order and
runs the first one it finds: `--auth`, then `--input`, then `--process-next`.
For example, `--auth --process-next` only logs in.

**`--upload` works with `--process-next` and `--input`.** On its own, with no
action, it does nothing.

**Whether a batch uploads:**

| How the batch is started | Uploads? |
|---|---|
| `--process-next --upload` | Yes |
| `--process-next --no-upload` | No |
| `--process-next` alone, `./run_once.sh`, the server, n8n | Only if `auto_upload` is `true` in `config.json` |

`--input` uploads only with `--upload`; it ignores `auto_upload`.

**If anything fails, the error is written to `logs/agent.log`** as well as shown
on screen, and the program stops with exit code `1`. A script can check that
code to see whether the run worked.

**You can't use `--upload` and `--no-upload` together.** The application stops
with an error before doing anything.

`--input` compared with `--process-next`:

| | `--input FILE` | `--process-next` |
|---|---|---|
| Which files | The one you name | All `.pptx` files in `input_ppt/` |
| Recorded in `jobs.db` | No | Yes |
| Checks for duplicates | No | Yes, within 24 hours |
| Moves the presentation | No | Yes, to `processed/`, `failed/` or `duplicates/` |
| Can upload | Yes, with `--upload` | Yes, with `--upload`, or when `auto_upload` is `true` |
| Retries failed uploads | No | Yes, when it uploads |

Use `--input` to try out a presentation, and `--process-next` for real runs.

### 4.2 `config.json` settings

Change a setting by editing `config.json`. Terminal commands read it fresh every
time they run.

**`config.json` is checked every time it's read:**
- A setting name the application doesn't know, usually a misspelling such as
  `"youtube_privcy"`, is logged as a warning and ignored:
  ```
  config.json has an unknown setting "youtube_privcy". It is ignored. Check its spelling.
  ```
- A wrong value stops the program with a list of every problem found, for example:
  ```
  config.json has a problem:
  - "youtube_privacy" is 'publik'; it must be one of: private, unlisted, public.
  - "video_width" is 1921; it must be an even whole number, such as 1920 or 1080 (the video format needs even sizes).
  ```
- A JSON mistake, such as a missing comma, stops it with the line and column.

Any setting except the three folders can be left out, and a default is used.

**Folders**

| Setting | Current value | Meaning |
|---|---|---|
| `input_dir` | `"input_ppt"` | Where `--process-next` looks for presentations |
| `work_dir` | `"work"` | Where temporary files for each run are made |
| `output_dir` | `"output_videos"` | Where finished videos are saved |

These are relative to the project folder.

**Narration**

| Setting | Current value | Meaning |
|---|---|---|
| `voice` | `"en-IN-NeerjaNeural"` | Which voice speaks. Other Indian English voices: `en-IN-PrabhatNeural` (male), `en-IN-NeerjaExpressiveNeural` (female) |
| `rate` | `"+0%"` | Speaking speed. `"+10%"` is faster, `"-10%"` is slower |
| `volume` | `"+0%"` | Loudness, in the same format as `rate` |
| `max_script_chars_per_slide` | `5000` | Longest text spoken for one slide. Longer text is cut off, and a warning is logged |

To see every available voice:
```bash
.ytagent/bin/edge-tts --list-voices
```

**Video**

| Setting | Current value | Meaning |
|---|---|---|
| `video_width` | `1920` | Video width in pixels |
| `video_height` | `1080` | Video height in pixels. 1920 × 1080 is Full HD |
| `fps` | `25` | Frames per second |
| `slide_pause_seconds` | `0.5` | Seconds of silence after each slide's narration, before the next slide. From `0` (no pause) to `10`. If left out, `0.5` is used |

**YouTube**

| Setting | Current value | Meaning |
|---|---|---|
| `youtube_privacy` | `"private"` | Who can see uploaded videos: `"private"` (only you), `"unlisted"` (anyone with the link) or `"public"`. If left out, `"private"` is used |
| `youtube_category_id` | `"27"` | YouTube category. `27` is Education, `28` is Science & Technology |
| `youtube_language` | `"en"` | Language of the title and description |
| `youtube_tags` | `["education", "technology", "learning"]` | Search tags added to every video |
| `channel_description_suffix` | `"Created from a PowerPoint..."` | Text added to the end of every video description |
| `made_for_kids` | `false` | Whether the videos are made for children. This is a legal declaration to YouTube |
| `contains_synthetic_media` | `false` | Whether the videos contain realistic AI-generated content. The narration is AI-generated, so check YouTube's disclosure rules before publishing publicly |

The video title is the presentation's file name, with `_` and `-` replaced by
spaces. `Renewable_Energy_Basics.pptx` becomes "Renewable Energy Basics". For a
file sent to the server, it's the name it was sent with, without the random
prefix (see 4.3).

**Processing**

| Setting | Current value | Meaning |
|---|---|---|
| `max_workers` | `2` | How many presentations are made into videos at the same time |
| `delete_input_after_success` | `false` | `true` deletes the presentation after its video is made, instead of moving it to `input_ppt/processed/` |
| `auto_upload` | `false` | `true` makes every batch upload its videos, including batches started by the server and n8n. `--no-upload` still turns it off for one run. If left out, `false` is used |

### 4.3 Server endpoints

Start the server with `./start_agent.sh`. It runs at `http://127.0.0.1:8000`.
While it's running, http://127.0.0.1:8000/docs shows every endpoint and lets you
try them in the browser.

| Method | Address | What it does | What it returns |
|---|---|---|---|
| `GET` | `/health` | Checks the server is running | `{"status": "ok", ...}` |
| `POST` | `/process-next` | Same as `--process-next`. Uploads only if `auto_upload` is `true` | The batch result, as printed by `--process-next` |
| `POST` | `/upload-and-process` | Receives one `.pptx` file and queues it | `{"status": "queued", "file": "...", "status_url": "/jobs/..."}` |
| `GET` | `/jobs/{file name}` | Shows what happened to a presentation sent to `/upload-and-process` | Its status, the video's path once made, and its YouTube link once uploaded |

**`/process-next`**
- Returns `{"status": "idle", ...}` if `input_ppt/` is empty.
- Returns `{"status": "busy", ...}` if a batch is already running.
- Uses `max_workers` from `config.json`, like the terminal commands.

**`/upload-and-process`**
- Send the file as a form field called `file`:
  ```bash
  curl -X POST -F "file=@path/to/file.pptx" http://127.0.0.1:8000/upload-and-process
  ```
- **It replies at once** with `202 Accepted` and the name the file is stored
  under, which has a random prefix:
  ```json
  {
    "status": "queued",
    "file": "a1b2c3d4_MyFile.pptx",
    "message": "The presentation is queued. Its video will be made by the next batch.",
    "status_url": "/jobs/a1b2c3d4_MyFile.pptx"
  }
  ```
  The prefix stops two files with the same name overwriting each other. The
  output folder gets the same prefix.
- **The name it was sent with is saved** in `jobs.db`, in the `original_names`
  table, so the YouTube title doesn't include the prefix.
- **The video is made by a normal batch**, which the endpoint starts in the
  background. So uploads get the same duplicate check, `jobs.db` record and
  worker limit as every other batch.
- **If a batch is already running**, the background task tries again every 5
  seconds and starts as soon as that batch ends. After 2 hours it stops trying,
  and the file waits for the next batch. Both times can be changed with
  `BATCH_RETRY_SECONDS` and `BATCH_MAX_WAIT_SECONDS` at the top of `server.py`.
- **Errors, straight away:**
  - not a `.pptx` name: `400`
  - not a readable presentation: `400` with the reason, and the file is moved
    to `input_ppt/failed/`
- How the file travels:
  ```
  input_ppt/uploads/a1b2c3d4_MyFile.pptx    being received, checked
        │  moved in one step, so a batch never sees it half written
        ▼
  input_ppt/a1b2c3d4_MyFile.pptx            queued for the next batch
        │
        ▼
  input_ppt/processed/, failed/ or duplicates/
  ```
- "Upload" in its name means sending the file to the server. The video goes to
  YouTube only if `auto_upload` is `true`.

**`/jobs/{file name}`**
- Use the name returned by `/upload-and-process`, with its prefix:
  ```bash
  curl http://127.0.0.1:8000/jobs/a1b2c3d4_MyFile.pptx
  ```
- It also works for files put in `input_ppt/` by hand, using their original
  name, once a batch has registered them.

| `status` | Meaning | Extra fields |
|---|---|---|
| `queued` | Waiting in `input_ppt/` for a batch to start | |
| `processing` | A batch is making its video | `job_id`, `created_at` |
| `success` | The video is made | `video` (its path), `upload_status`, `job_id`, `created_at`. After an upload: `youtube_url`, or `upload_error` saying why it failed |
| `failed` | Making the video failed | `error` (why), `job_id`, `created_at` |
| `duplicate` | The same presentation was processed in the last 24 hours | `duplicate_of`: that earlier job |
| `rejected` | It wasn't a valid presentation | |

- Fields with no value are left out. For example, `youtube_url` only appears
  once the video is on YouTube.
- Unknown name: `404`. A name that isn't a `.pptx` file name: `400`.

A failed job, as `/jobs` shows it:

```json
{
  "file": "a1b2c3d4_MyFile.pptx",
  "status": "failed",
  "error": "LibreOffice failed (exit code 1): ...",
  "upload_status": "not_requested",
  "job_id": "...",
  "created_at": "..."
}
```

If a batch fails completely, `/process-next` returns error `500` with the error
message.

---

## 5. Code walkthrough

This section follows the code in the order it runs. To jump to a function in VS
Code, press `Cmd+T`, then type `#` and the function's name, for example
`#process_pptx`.

Each function is described in the same way:

- **Purpose:** what it is for
- **Called by / Calls:** how it connects to other functions
- **Input / Output:** what it receives and what it gives back
- **Steps:** what it does, in order
- **Notes:** things worth knowing, and links to problems in Section 7

### Map of the code

```
main()
├── setup_logging()
├── load_config()
├── authenticate()                 --auth            (5.17)
├── process_pptx()                 --input           (5.6)
└── process_next()                 --process-next    (5.5)
    ├── batch_lock()               one batch at a time (5.5a)
    ├── job_registry functions     job history       (5.18)
    └── _process_batch()           the batch itself  (5.5)
        ├── ready_files()          skip files being copied (5.5, Stage A)
        ├── process_pptx()         once per file, 2 at a time
        ├── _record_failed_job()   video failed      (5.5, Stage C)
        ├── _finish_successful_job()  video made     (5.5, Stage C)
        ├── _find_uploads_to_retry()  when uploading (5.5, Stage D)
        └── _upload_videos()       when uploading    (5.5, Stage D)
            ├── video_title()      title without the server's prefix (5.17)
            └── upload_to_youtube()                  (5.17)

process_pptx()                     makes one video   (5.6)
├── validate_pptx()                                  (5.7)
├── extract_slide_scripts()                          (5.8)
│   ├── is_hidden_slide()                            (5.8a)
│   ├── get_slide_notes()                            (5.9)
│   │   └── text_to_script()                         (5.10a)
│   ├── shape_texts()       slides without notes     (5.8b)
│   │   └── text_to_script()                         (5.10a)
│   └── clean_text()                                 (5.10)
├── render_slides()                                  (5.11)
│   ├── find_soffice()                               (5.12)
│   └── run_command()       LibreOffice              (5.12a)
├── build_video()                                    (5.13)
│   ├── find_ffmpeg()                                (5.12)
│   ├── make_tts_with_retry()                        (5.14)
│   │   └── make_tts()                               (5.14)
│   ├── probe_duration()                             (5.15)
│   │   └── run_command()   FFprobe                  (5.12a)
│   ├── run_command()       FFmpeg                   (5.12a)
│   ├── subtitle_cues()                              (5.13a)
│   │   └── subtitle_pieces()                        (5.13a)
│   └── srt_time()                                   (5.16)
└── claim_output_folder()                            (5.6a)
```

**Parts of this section**

- 5.1 [How Python starts the file](#51-how-python-starts-the-file)
- 5.2 [`main()`](#52-main)
- 5.3 [`load_config()`](#53-load_config)
- 5.4 [`setup_logging()`](#54-setup_logging)
- 5.5 [`process_next()`](#55-process_next)
- 5.5a [`batch_lock()`](#55a-batch_lock)
- 5.6 [`process_pptx()`](#56-process_pptx)
- 5.6a [`claim_output_folder()`](#56a-claim_output_folder)
- 5.7 [`validate_pptx()`](#57-validate_pptx)
- 5.8 [`extract_slide_scripts()`](#58-extract_slide_scripts)
- 5.8b [`shape_texts()`](#58b-shape_texts)
- 5.8a [`is_hidden_slide()`](#58a-is_hidden_slide)
- 5.9 [`get_slide_notes()`](#59-get_slide_notes)
- 5.10 [`clean_text()`](#510-clean_text)
- 5.10a [`text_to_script()`](#510a-text_to_script)
- 5.11 [`render_slides()`](#511-render_slides)
- 5.12 [`find_soffice()` and `find_ffmpeg()`](#512-find_soffice-and-find_ffmpeg)
- 5.12a [`run_command()`](#512a-run_command)
- 5.13 [`build_video()`](#513-build_video)
- 5.13a [`subtitle_pieces()` and `subtitle_cues()`](#513a-subtitle_pieces-and-subtitle_cues)
- 5.14 [`make_tts()` and `make_tts_with_retry()`](#514-make_tts-and-make_tts_with_retry)
- 5.15 [`probe_duration()`](#515-probe_duration)
- 5.16 [`srt_time()`](#516-srt_time)
- 5.17 [The YouTube functions](#517-the-youtube-functions)
- 5.18 [`job_registry.py`](#518-job_registrypy)
- 5.19 [`server.py`](#519-serverpy)

### 5.1 How Python starts the file

**File:** `ppt_youtube_agent.py`

Python reads the file from top to bottom:

1. **Imports** load the libraries the project uses.
2. **Constants** are set. These are values that never change while it runs.
3. Every `def` only **defines** a function. Its code doesn't run yet.
4. The last two lines decide whether to start:

```python
if __name__ == "__main__":
    main()
```

Python sets `__name__` for you:

| How the file is used | Value of `__name__` | Does `main()` run? |
|---|---|---|
| Run directly: `python ppt_youtube_agent.py` | `"__main__"` | Yes |
| Imported by another file, like `server.py` | `"ppt_youtube_agent"` | No |

This is what lets one file be both a program you run and a set of functions
`server.py` can use. Without the `if`, starting the server would run `main()`,
which would reject the server's own options and stop.

**Libraries used**

| Library | Used for |
|---|---|
| `python-pptx` (`pptx`) | Reading slides and their text |
| `pymupdf` | Turning PDF pages into images |
| `edge_tts` | Text to speech |
| `googleapiclient`, `google_auth_oauthlib`, `google.oauth2` | YouTube login and upload |
| `concurrent.futures` | Making several videos at the same time |
| `subprocess` | Running LibreOffice, FFmpeg and FFprobe |
| `job_registry` | The project's own job history module |

**Constants**

| Name | Value | Used for |
|---|---|---|
| `BASE` | The project folder, worked out from where this file is | Building every other path, so the project works wherever it's placed |
| `CONFIG_PATH` | `BASE / "config.json"` | Read by `load_config()` |
| `SCOPES` | The YouTube permissions: upload, and read-only | Asked for when logging in, in `youtube_service()` |

How `BASE` is worked out:

```python
BASE = Path(__file__).resolve().parent
```

| Part | Meaning |
|---|---|
| `__file__` | Where this Python file is |
| `Path(...)` | Turns that text into a path object |
| `.resolve()` | Makes it a full path, starting from `/` |
| `.parent` | The folder containing the file |

With path objects, `/` joins paths: `BASE / "config.json"` is the
`config.json` file inside the project folder.

### 5.2 `main()`

**Purpose:** reads the options typed in the terminal and starts the matching
action.

**Called by:** the last two lines of the file, when it's run directly.

**Calls:** `setup_logging()`, `load_config()`, then one of `authenticate()`,
`process_pptx()` or `process_next()`.

**Input:** the options typed after the file name. **Output:** nothing returned;
`--input` and `--process-next` print their result as JSON.

**Steps**

1. **Define the allowed options** with `argparse`:
   ```python
   parser.add_argument("--input", help="Process one .pptx file")
   parser.add_argument("--auth", action="store_true", ...)
   ```
   - `--input` needs a value after it. If it isn't typed, its value is `None`.
   - `action="store_true"` makes an on/off switch: `True` if typed, otherwise
     `False`.
   - `--upload` and `--no-upload` are in a *mutually exclusive group*, so only
     one of them can be used.

2. **Read what was typed:**
   ```python
   args = parser.parse_args()
   ```
   Dashes become underscores, so `--process-next` becomes `args.process_next`.
   For `--process-next --upload`:

   | `args.input` | `args.auth` | `args.process_next` | `args.upload` | `args.no_upload` |
   |---|---|---|---|---|
   | `None` | `False` | `True` | `True` | `False` |

   If the options are invalid, `parse_args()` prints an error and stops the
   program here.

3. **Prepare logging** with `setup_logging()`.

4. **Load the settings and run one action**, inside `try`/`except`. The first
   matching branch wins:
   ```python
   try:
       cfg = load_config()
       if args.auth:
           authenticate()
       elif args.input:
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
   ```

   - `--input --upload` first connects to YouTube with `youtube_service()`, so
     an expired login stops the run before any work is done. It then makes the
     video, uploads it with that connection, and saves its link with
     `save_youtube_url()`, the same helper the batch uses.
   - For `--process-next`, `upload` is `True` with `--upload`, `False` with
     `--no-upload`, and `None` with neither. `None` tells `process_next()` to
     use `auto_upload` from `config.json`.
   - `process_next()` reads `max_workers` from `config.json` itself.
   - `logging.exception()` writes the error **and its full traceback** to the
     terminal and to `logs/agent.log`. `sys.exit(1)` then stops the program with
     exit code `1`, which means "failed".

**Notes**
- `--no-upload` matters when `auto_upload` is `true`: it skips uploading for
  that one run. Being in the mutually exclusive group, it also stops
  `--upload --no-upload` (P15).

**Tested**

| Test | Result |
|---|---|
| `--input` with a file that doesn't exist | Exit code `1`; the error and traceback are in `agent.log` |
| `--input FILE --upload` (upload replaced by a stand-in) | Printed the YouTube link and saved `<name>_youtube_url.txt` |
| `--upload --no-upload` | Still refused by `argparse` |
| `--process-next` with `auto_upload` `true` / `false`, with and without `--upload` and `--no-upload` (upload replaced by a stand-in) | Uploaded exactly in the cases in the table in 4.1 |

### 5.3 `load_config()`

**Purpose:** reads `config.json`, checks it, and turns the folder settings into
full paths.

**Called by:** `main()`, `process_next()`, and `server.py` when the server starts.

**Calls:** `check_config()`.

**Input:** none (it reads `CONFIG_PATH`). **Output:** a dictionary with every
setting, for example `cfg["voice"]`.

**Steps**

1. **Read and parse** `config.json`. If the JSON is broken, raise `ValueError`
   with the line and column, for example *"config.json is not valid JSON:
   Expecting ',' delimiter at line 4, column 3. Check for a missing comma or
   quote."*
2. **Warn about unknown setting names.** Any name not in `KNOWN_SETTINGS` is
   logged as a warning. Each name is warned about **once** per run, which is
   kept in `_warned_unknown_settings`, so the server's background task, which
   reads the settings every 5 seconds while it waits, doesn't repeat it.
3. **Check the values** with `check_config()`. If it finds problems, raise
   `ValueError` listing all of them at once, so they can all be fixed in one go.
4. **Change the three folder settings to full paths.** `"work"` becomes
   `/Users/.../PPT_To_YouTube_Agent/work`, so the application finds its folders
   even when started from a different folder.
5. Return the dictionary.

**`check_config()`** returns a list of problems, one sentence each. Settings that
are left out are fine, except the folders:

| Settings | Rule |
|---|---|
| `input_dir`, `work_dir`, `output_dir` | Required, text |
| `youtube_privacy` | One of `private`, `unlisted`, `public` |
| `max_workers`, `fps`, `max_script_chars_per_slide` | Whole number, at least 1 |
| `video_width`, `video_height` | Even whole number. The H.264 video format with `yuv420p` colour can't have odd sizes |
| `rate`, `volume` | Like `"+0%"`, `"+10%"` or `"-10%"`. The sign is required by the voice service |
| `made_for_kids`, `contains_synthetic_media`, `delete_input_after_success` | `true` or `false`, without quotes |
| `voice`, `youtube_language`, `channel_description_suffix` | Text |
| `youtube_category_id` | A number |
| `youtube_tags` | A list of text |

`True` and `False` count as numbers in Python, so `is_int()` rules them out on
purpose: `"max_workers": true` is a mistake, not 1.

**Notes**
- If `youtube_privacy` is left out, uploads use `"private"`, the safe choice. It
  used to be `"public"` (fixes P14).
- `server.py` calls `setup_logging()` before `load_config()`, so warnings at
  start-up reach the log.

**Tested**

| Test | Result |
|---|---|
| Misspelt `"youtube_privcy"`, loaded twice | One warning; uploads used `private` |
| Six wrong values at once | All six listed in one error |
| A missing comma | Error with line 4, column 3 |
| A missing `output_dir` | Clear error instead of a `KeyError` |
| Your real `config.json` | No problems, no unknown settings |

### 5.4 `setup_logging()`

**Purpose:** makes log messages appear in the terminal and in `logs/agent.log`.

**Called by:** `main()`, `process_next()`, and `server.py` when the server starts.

**Calls:** nothing from this project.

**Input:** none. **Output:** none.

**Steps**

```python
log_dir = BASE / "logs"
log_dir.mkdir(exist_ok=True)
file_handler = logging.handlers.RotatingFileHandler(
    log_dir / "agent.log",
    maxBytes=LOG_MAX_BYTES,        # 5 MB
    backupCount=LOG_BACKUP_COUNT,  # 3
    encoding="utf-8",
)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[file_handler, logging.StreamHandler(sys.stdout)],
    force=True,
)
logging.getLogger("google_auth_oauthlib.flow").setLevel(logging.WARNING)
```

1. Create the `logs/` folder if it doesn't exist.
2. Set up logging:

   | Setting | Meaning |
   |---|---|
   | `level=logging.INFO` | Show `INFO`, `WARNING` and `ERROR` messages, but not `DEBUG` |
   | `format=...` | Each line looks like `2026-12-15 21:20:32,544 \| INFO \| Video created: ...` |
   | `RotatingFileHandler(...)` | Add each line to the end of `logs/agent.log`, and start a new file when it reaches 5 MB (see below) |
   | `StreamHandler(sys.stdout)` | Also print each line in the terminal |
   | `force=True` | Replace any logging setup that already exists |

3. **Keep the Google sign-in details out of the log.** The sign-in library
   writes its messages under its own name, `google_auth_oauthlib.flow`. Raising
   that name to `WARNING` hides its `INFO` messages, which hold the sign-in
   address and the one-time code. Its warnings and errors are still logged.

After this, any code can write a log line with `logging.info("...")`,
`logging.warning("...")` or `logging.error("...")`.

**How the log is rotated**

When `agent.log` reaches 5 MB:

```
agent.log.2  →  agent.log.3   (the old agent.log.3 is deleted)
agent.log.1  →  agent.log.2
agent.log    →  agent.log.1
(new, empty)    agent.log
```

So the logs never take more than about 20 MB, and the newest lines are always in
`agent.log`. The limits are `LOG_MAX_BYTES` and `LOG_BACKUP_COUNT`, just above
`setup_logging()`.

**Notes**
- `main()` and then `process_next()` both call `setup_logging()` and
  `load_config()`, so a `--process-next` run does each twice. It's harmless,
  but unnecessary.
- **The log no longer grows for ever** (fixes P18).
- **The sign-in address and one-time code are no longer logged** (fixes P19).
  The address is still printed on screen, for when the browser doesn't open by
  itself. Lines logged before this fix are still in older logs: delete
  `logs/agent.log` if you want them gone.
- If the server and a terminal command run at the same time, they share
  `agent.log`. When one of them starts a new file, the other may keep writing to
  `agent.log.1` until it next calls `setup_logging()`. No lines are lost.
- Tested: 300 lines with a 2,000-byte limit gave exactly `agent.log` and three
  older files, with the newest line in `agent.log`. Sign-in messages didn't
  reach the file, and the library's warnings still did.

### 5.5 `process_next()`

**Purpose:** manages a batch. It finds every presentation waiting in
`input_ppt/`, skips duplicates, makes the videos, records the results, moves
the files and, if asked, uploads the videos and tries again any uploads that
failed before.

**Called by:** `main()` for `--process-next`, and the server's `/process-next`.

**Calls:** `load_config()`, `setup_logging()`, `batch_lock()`, then
`_process_batch()`. That calls `process_pptx()`, several `job_registry`
functions, and four helpers described below: `_record_failed_job()`,
`_finish_successful_job()`, `_find_uploads_to_retry()` and `_upload_videos()`.

**Input:**

| Parameter | Default | Meaning |
|---|---|---|
| `upload` | `None` | Upload the videos after making them. `None` means: use `auto_upload` from `config.json` (`false` if it's missing) |
| `max_workers` | `2` | How many presentations to make into videos at the same time |
| `log_busy` | `True` | Log a warning when another batch is already running. The server's upload task sets it to `False` |

**Output:** a dictionary describing the batch, which `main()` prints:

```json
{
  "status": "completed",
  "total": 1,
  "successful": 1,
  "failed": 0,
  "duplicates": 0,
  "results": [
    {
      "file": "Renewable_Energy_Basics_Test.pptx",
      "status": "success",
      "video": ".../output_videos/Renewable_Energy_Basics_Test/Renewable_Energy_Basics_Test.mp4",
      "youtube_url": "https://www.youtube.com/watch?v=..."
    }
  ]
}
```

What a file's entry in `results` can contain:

| Entry | When |
|---|---|
| `"status": "success"`, `"video"` | The video was made |
| `"youtube_url"` | The video was uploaded |
| `"upload_error"` | The upload failed. It will be tried again (Stage D) |
| `"warnings"` | The video was made, but a step after it went wrong, such as moving the presentation |
| `"status": "failed"`, `"error"` | Making the video failed |
| `"status": "duplicate"`, `"duplicate_of"`, `"moved_to"` | The same presentation was processed in the last 24 hours. `duplicate_of` is that job's ID |

`total` = `successful` + `failed` + `duplicates`.

If the batch tried again uploads that failed before, the reply also has
`"retried_uploads"`: one entry per video, with `"file"`, `"video"`,
`"previous_error"` and then `"youtube_url"` or `"upload_error"`.

If there are no files and no uploads to retry, it returns
`{"status": "idle", "message": "No PowerPoint files found."}`. If another
batch is already running, it returns
`{"status": "busy", "message": "Another batch is already running."}`.

**How the code is split**

`process_next()` itself is short. It loads the settings, takes the batch lock
(see 5.5a), and hands the real work to `_process_batch()`. The `_` at the start
of the name means it's for use inside this file only.

```python
lock_path = Path(cfg["work_dir"]) / "process_next.lock"
with batch_lock(lock_path) as acquired:
    if not acquired:
        logging.warning("Another batch is already running. Skipping this run.")
        return {"status": "busy", ...}
    return _process_batch(cfg, upload, max_workers)
```

A busy run stops before looking at any files, so it can't disturb the batch
that is running.

`_process_batch()` works in five stages.

#### Stage A: Prepare and find files

```python
job_registry.initialize_database()
interrupted_jobs, interrupted_uploads = job_registry.fail_interrupted_jobs()

candidates = sorted(
    p for p in input_dir.glob("*.pptx")
    if not p.name.startswith("~$")
)
```

1. Make sure `jobs.db` and its table exist. (The settings and logging are
   already set up by `process_next()`.)
2. **Clean up after an interrupted run.** `fail_interrupted_jobs()` marks any
   job still `processing`, and any upload still `pending` or `uploading`, as
   `failed`, and a warning is logged if it finds any:
   ```
   Found work left by an interrupted run: marked 1 job(s) and 0 upload(s) as failed.
   ```
   This is safe because it runs inside the batch lock: no other batch can be
   running, so that work must belong to a run that was stopped or crashed.
   See the note on P3 below.
3. List every `.pptx` file directly inside `input_ppt/`, in alphabetical order.
   Subfolders such as `processed/` aren't searched.
4. Skip files starting with `~$`. PowerPoint creates these temporary files while
   a presentation is open.
5. **Skip files that are still being copied in**, with `ready_files()` (below).
   They're left for the next batch.
6. If this batch uploads, find the failed uploads that may be tried again
   (`_find_uploads_to_retry()`, see Stage D).
7. If there are no files and no uploads to retry, return `"idle"`.

**How `ready_files()` spots a file that is still being copied**

1. Look at each file's size and its last-change times. A file changed in the
   last `RECENT_CHANGE_SECONDS` (10) seconds is *recent*.
2. If no file is recent, stop: there is nothing to wait for.
3. Otherwise, wait `STILL_COPYING_WAIT` (2) seconds and look at the recent files
   again. A file whose size or times have changed is still being written. It is
   left out, and this is logged:
   ```
   MyFile.pptx is still being copied. It will be processed by the next batch.
   ```

A file sent to the server is moved into `input_ppt/` in one step, so it is
recent but doesn't change, and it is processed after the 2-second check.

Two times are checked: the *modification time*, and on macOS and Linux the
*change time*, which the system updates on every write. Some copy tools give the
copy the original file's modification time, but they can't set the change time.

#### Stage B: Register each file, or set it aside as a duplicate

```python
for pptx in candidates:
    file_hash = job_registry.calculate_file_hash(pptx)
    is_new, job_info = job_registry.register_job(
        filename=pptx.name, file_hash=file_hash, stored_path=pptx)
```

For each file:

1. **Calculate its hash.** A hash is a fingerprint of the file's contents (SHA-256).
   The same contents always give the same hash, even if the file is renamed.
2. **Try to register a job** in `jobs.db`. `register_job()` looks for a job with
   the same hash, created in the last 24 hours, whose status is `processing` or
   `success`.
   - **None found:** it creates a job with status `processing` and returns a new
     job ID. The file is added to the list of jobs to run.
   - **Found:** the file is a duplicate. It's moved to `input_ppt/duplicates/`, a
     warning is logged, and it's listed in `results` with
     `"status": "duplicate"` and the ID of the earlier job.

A job that **failed** doesn't count as a duplicate, so a fixed presentation can be
tried again straight away.

#### Stage C: Make the videos, several at a time

```python
with ThreadPoolExecutor(max_workers=max_workers) as executor:
    future_to_file = {
        executor.submit(process_pptx, job["pptx"], cfg): job
        for job in jobs_to_process
    }
    for future in as_completed(future_to_file):
        ...
```

**How running several at a time works:**

| Term | Meaning |
|---|---|
| `ThreadPoolExecutor(max_workers=2)` | A pool of 2 workers (threads). Each makes one video at a time |
| `executor.submit(process_pptx, ...)` | Hands one presentation to the pool. It returns a *future*: a ticket for a result that isn't ready yet |
| `as_completed(...)` | Gives back each future as soon as its video is finished, in the order they finish, not the order they started |
| `future.result()` | The value `process_pptx()` returned. If `process_pptx()` failed, this raises the same error |

With 5 presentations and 2 workers, two start immediately. Each time one
finishes, the next one starts.

Only `future.result()` is inside `try`. So only an error while **making the
video** makes the job fail:

```python
try:
    result = future.result()
except Exception as exc:
    _record_failed_job(pptx, job_id, exc, input_dir, results)
    continue

result = {"file": pptx.name, "status": "success", **result}
results.append(result)
_finish_successful_job(pptx, job_id, result, cfg, input_dir)
```

**When making the video fails**, `_record_failed_job()`:

1. Logs the error.
2. Sets the job's status to `failed` and **stores the error message** in the
   job's `error` column, so `/jobs/...` can show why.
3. Moves the presentation to `input_ppt/failed/`, with the first 8 characters of
   the job ID added to its name: `MyFile_6f00b89c.pptx`.
4. Adds the result, with the error message.

**When the video is made**, the job is a success from then on.
`_finish_successful_job()`:

1. Sets the job's status to `success` in `jobs.db`, with the video's path.
2. Deals with the presentation:
   - If `delete_input_after_success` is `true`, deletes it.
   - Otherwise moves it to `input_ppt/processed/`, also with the job ID in its
     name.
3. Records the presentation's new location in `jobs.db`.

Each of these steps is tried on its own. If one goes wrong, the error is logged
and a sentence is added to the result's `"warnings"`, but the job stays
`success`:

```json
{"file": "Second.pptx", "status": "success", "video": "...",
 "warnings": ["The video was made, but the presentation could not be moved out of input_ppt"]}
```

Then, if uploading, the job's upload status is set to `pending` and the video
is added to the upload list.

One failed presentation doesn't stop the others.

#### Stage D: Upload (only when the batch uploads)

Uploads start only after **all** videos are made, and run one at a time.
Videos whose upload failed in an earlier batch go first, then this batch's
videos:

```python
if upload:
    _upload_videos(retry_items + videos_to_upload, cfg)
```

**Which failed uploads are tried again.** `_find_uploads_to_retry()` asks
`job_registry.find_uploads_to_retry()` for jobs where:

- the video was made (`status` is `success`)
- the upload failed (`upload_status` is `failed`)
- it has failed fewer than 3 times (`upload_attempts` < `MAX_UPLOAD_ATTEMPTS`)
- the video was made in the last 7 days (`UPLOAD_RETRY_DAYS`)

If a video file no longer exists, the upload is marked so it's never tried
again, and a warning is logged.

The limit of 3 matters on the free tier: each upload can use 1600 of the 10,000
quota units a day, and the server or n8n may start a batch every 10 minutes.
`MAX_UPLOAD_ATTEMPTS` and `UPLOAD_RETRY_DAYS` are at the top of
`job_registry.py`.

A video made **without** uploading (`upload_status` `not_requested`) is never
uploaded later, even after you turn `auto_upload` on.

**How `_upload_videos()` works:**

1. **Log in once** with `youtube_service()`, for all the videos. If that fails,
   for example because the weekly login has expired, every video is marked
   `failed` with that message, and nothing is uploaded.
2. For each video:
   1. Set the upload status to `uploading`, then upload it with
      `upload_to_youtube()`.
   2. **If it succeeds:**
      - set the upload status to `success`, and save the link in the job's
        `youtube_url` column
      - add the link to that file's result
      - save the link in a text file next to the video:
        `output_videos/<name>/<name>_youtube_url.txt`
   3. **If it fails:** set the upload status to `failed`, store the error in
      `upload_error`, add one to `upload_attempts`, add `"upload_error"` to the
      result, and go on to the next video.
   4. **If YouTube says the daily limit is reached** (`quotaExceeded`), stop:
      this video and the rest are marked `failed` with a message saying so.

**Some failures don't count as a try**, because they aren't the video's fault
and every video would fail the same way:

| Failure | Counts as a try? | What happens next |
|---|---|---|
| The upload itself fails (network, YouTube error) | Yes | Tried again by the next uploading batch, up to 3 tries in all |
| The login is missing or expired | No | Tried again after you run `./authenticate_youtube.sh` |
| YouTube's daily limit is reached | No | Tried again by a batch the next day |

#### Stage E: Summarise

Count the successful, failed and duplicate files, log
`Batch completed. Successful: X, Failed: Y, Duplicates: Z`, and return the
result.

`successful` and `failed` only count **making videos**. A batch can show
`Successful: 1` even when the upload failed, so check `upload_error` or the
upload status.

#### Statuses in `jobs.db`

A job has two separate statuses:

```
status          processing ──► success
                           └─► failed      (also when its run was interrupted)

upload_status   not_requested ──► pending ──► uploading ──► success
                                                 ▲     └─► failed   (also when interrupted)
                                                 └─────────┘  tried again by a later uploading batch
```

`upload_status` stays `not_requested` when the batch doesn't upload.

The other columns that record what happened:

| Column | Holds |
|---|---|
| `output_path` | The video's path |
| `error` | Why making the video failed |
| `youtube_url` | The video's YouTube link |
| `upload_error` | Why the last upload failed. Cleared when an upload succeeds |
| `upload_attempts` | How many uploads failed in a way that counts as a try |

`initialize_database()` adds these columns to an older `jobs.db` without
touching its rows.

**Notes**
- **Interrupted runs are cleaned up** (fixes P3). Every file is registered as
  `processing` in Stage B, before any video is made. If the run was stopped
  (with `Ctrl+C`, a crash or the computer sleeping), those jobs used to stay
  `processing`, and for the next 24 hours the same files were treated as
  duplicates and moved to `duplicates/`. Now the next batch marks them `failed`
  first, so a failed job no longer blocks the file, and it is processed normally.

  Tested in a separate folder with its own database, with a job left
  `processing` and its file still waiting:

  | | Fix switched off | Fix switched on |
  |---|---|---|
  | The waiting file | Moved to `duplicates/` | Video made, moved to `processed/` |
  | The stuck job | Still `processing` | `failed`, plus a new `success` job |
  | An upload stuck at `uploading` | Still `uploading` | `failed` |

- An interrupted upload is handled in two ways:
  - still `pending`, so it never started: marked `failed` and tried again later.
  - `uploading`, so it stopped half way: the video may already be on YouTube.
    It's marked `failed`, is **never retried automatically**, and its
    `upload_error` says to check YouTube Studio.
- **Only one batch runs at a time** (fixes P20). Before the lock was added, a
  second run that started while a batch was going (for example n8n calling every
  10 minutes during a long batch) saw the files being worked on as duplicates and
  moved them away, breaking the first run.
- The server's `/upload-and-process` also goes through `process_next()`, so it
  is covered by the lock too. It passes `log_busy=False`, because it retries
  while a batch is running and writes its own single "waiting" message, instead
  of a "busy" warning every 5 seconds.
- **An error after the video is made no longer fails the job** (fixes P21). It
  used to: the whole block was in one `try`, so a failed move marked the job
  `failed` although the video existed.
- **Failed uploads are tried again** (fixes P4). Before, the only way was to make
  the video again, and the duplicate check blocked that for 24 hours.
- **A file still being copied in is left for the next batch** (fixes P22).
  Before, a large presentation copied in by hand could be read half written,
  fail as an invalid file and be moved to `failed/`. Tested: a file that kept
  growing was left out, while a new file that had finished arriving was kept.
- **Duplicates are listed in `results`** and counted in `duplicates` (fixes P23).
- **The YouTube link and the reasons for failures are saved in `jobs.db`**
  (fixes P24 and P39).

**Tested** with a separate test folder and database, and YouTube replaced by a
stand-in, so nothing was really uploaded:

| Test | Result |
|---|---|
| A copy of the real `jobs.db` | New columns added, all rows kept |
| A presentation that fails | Its error is in `jobs.db` and in `/jobs/...` |
| Moving the presentation fails after its video is made | Job `success`, with a warning in the result |
| A duplicate | Listed in `results`; `total` = `successful` + `failed` + `duplicates` |
| `auto_upload` `true` | Uploaded; link in `jobs.db`, the result, the text file and `/jobs/...` |
| Upload fails, then the next batch runs with no new files | Uploaded by the second batch |
| A batch that doesn't upload | Didn't retry |
| Upload fails 5 batches in a row | Stopped after 3 tries |
| Login expired for 4 batches, then signed in | No tries used up; uploaded after signing in |
| Daily limit reached with 2 videos | Both waited, no tries used up; both uploaded next time |
| Interrupted at `pending` / at `uploading` | Retried / not retried, with the YouTube Studio message |
| Video file deleted; job 8 days old | Not retried |
| A real presentation through LibreOffice and FFmpeg | Video made and "uploaded" |

### 5.5a `batch_lock()`

**Purpose:** makes sure only one batch runs at a time.

**Called by:** `process_next()`.

**Input:** `lock_path`, the lock file: `work/process_next.lock`. **Output:** used
with `with`, it gives `True` if this run got the lock, or `False` if another
batch holds it.

```python
with batch_lock(lock_path) as acquired:
    ...   # the lock is held until this block ends
```

`@contextmanager` is what lets the function be used with `with`. The code before
`yield` runs when the block starts, and the code after it runs when the block
ends, even if an error happens inside.

**Steps**

1. Create the `work/` folder if needed, and open the lock file.
2. Ask the operating system for an **exclusive, non-waiting lock** on that file:

   | Platform | Call | Meaning |
   |---|---|---|
   | Mac, Linux | `fcntl.flock(..., LOCK_EX \| LOCK_NB)` | `LOCK_EX`: only one holder. `LOCK_NB`: don't wait, fail at once if it's taken |
   | Windows | `msvcrt.locking(..., LK_NBLCK, 1)` | The same, by locking the file's first byte |

3. If the lock is taken, the call raises `OSError`, and the function gives
   `False`.
4. Otherwise it gives `True`. When the `with` block ends, the lock is released
   and the file is closed.

**Why an operating-system lock, and not just "does the file exist?"**

If a run crashes or is killed, it never gets to delete a lock file, so an
"exists" check would block every later run until someone deletes the file by
hand. An operating-system lock belongs to the open file. The system releases it
automatically when the program ends, however it ends. The lock file itself stays
in `work/`, but it does no harm.

**Tested**

| Test | Result |
|---|---|
| `--process-next` while another process holds the lock | Returns `busy` |
| The same command after that process ends | Runs normally (`idle`, as `input_ppt/` was empty) |
| The holder is killed with `kill -9`, then a new run starts | The new run gets the lock |
| Two threads in one process, like two server requests | One gets the lock, the other gets `False` |
| An error happens inside the `with` block | The lock is still released |

The Windows branch hasn't been tested, as it can only run on Windows.

### 5.6 `process_pptx()`

**Purpose:** turns one presentation into a finished video, with subtitles and a
thumbnail.

**Called by:** `main()` for `--input`, and `process_next()` once for each file.

**Calls:** `validate_pptx()`, `extract_slide_scripts()`, `render_slides()`,
`build_video()`, `claim_output_folder()`.

**Input:**

| Parameter | Meaning |
|---|---|
| `pptx_path` | The presentation file |
| `cfg` | The settings from `load_config()` |

**Output:** `{"video": "<full path of the MP4>", "youtube_url": None}`. If
anything goes wrong, it raises an error, which its caller handles.

**Steps**

1. **Make the path full** with `.resolve()`, then **check the file** with
   `validate_pptx()`.
2. **Create a work folder** for this run's temporary files:
   ```python
   work = Path(cfg["work_dir"]) / f"{pptx_path.stem}_{int(time.time())}_{uuid.uuid4().hex[:8]}"
   ```
   `stem` is the file name without `.pptx`. The current time and 8 random
   characters make the folder unique, for example
   `work/MyFile_1765813832_a1b2c3d4/`. This is why two presentations can be
   processed at the same time without mixing up their files.
3. **Get the text to speak** for each slide with `extract_slide_scripts()`, and
   save it as `scripts.json` in the work folder. That file is useful for
   checking exactly what will be said.
4. **Make an image of each slide** with `render_slides()`, at the video's size
   (`video_width` × `video_height`).
5. **Check the counts match:** there must be exactly one script per image. If
   not, it stops with `Slide/image count mismatch`.
6. **Make the video** inside the work folder with `build_video()`. This also
   makes the `.srt` subtitles and a thumbnail.
7. **Move the finished files** to `output_videos/<name>/`. If that folder
   already exists, they go in `<name>_2/`, `<name>_3/` and so on, chosen by
   `claim_output_folder()` (5.6a):

   | File | Contents |
   |---|---|
   | `<name>.mp4` | The video |
   | `<name>.srt` | Subtitles: one per sentence, timed to the narration |
   | `<name>_thumbnail.jpg` | The first slide, sized 1280 × 720 |

   The output folder is only created once the video exists, so a failed run
   doesn't leave an empty folder behind.
8. **Delete the work folder.** Its PDF, images, audio and clips aren't needed
   once the video exists.
9. **Return** the video's path.

**Notes**
- `youtube_url` is always `None` here. Uploading happens later, in
  `process_next()`.
- **The work folder is deleted after success and kept after a failure** (fixes
  P25). Before, every run left its files in `work/`, which kept growing. After a
  failure, the folder shows how far the run got: for example, if `slides/` is
  there but `segments/` is empty, FFmpeg failed. Delete old failed folders by
  hand when you no longer need them.
- Work folders from before this fix are still in `work/`. You can delete them.
  Don't delete `work/process_next.lock` while a batch is running.
- **An earlier video is never replaced** (fixes P26). Before, the output folder
  was always `output_videos/<name>/`, so a second presentation with the same file
  name, or the same one made again, silently overwrote the first video.
- **Hidden slides are left out of the video** (fixes P27). LibreOffice doesn't
  make images of hidden slides, so `extract_slide_scripts()` skips them too, and
  the scripts and images still match one to one. Before this fix, a deck with
  one hidden slide always failed with `Slide/image count mismatch`.

### 5.6a `claim_output_folder()`

**Purpose:** picks a new folder for a finished video, so no earlier video is
replaced.

**Called by:** `process_pptx()`, once the video is made.

**Input:** `output_dir` (`output_videos/`), `name` (the file name without
`.pptx`). **Output:** the folder, already created.

```python
number = 1
while True:
    folder = output_dir / (name if number == 1 else f"{name}_{number}")
    try:
        folder.mkdir()
    except FileExistsError:
        number += 1
        continue
    return folder
```

It tries `MyFile`, then `MyFile_2`, `MyFile_3` and so on, and uses the first one
that doesn't exist yet. If it isn't the first, it logs which folder it used.

**Notes**
- `mkdir()` without `exist_ok` fails if the folder exists. So creating the folder
  is the check: two runs at the same moment can't both get the same folder.
- Only the **folder** gets the number. The video inside keeps its name,
  `MyFile.mp4`, because the YouTube title is made from it.
- Making the same presentation again also gives a new folder. Delete old folders
  you don't need.

### 5.7 `validate_pptx()`

**Purpose:** rejects a bad file early, with a clear message, before any work
starts.

**Called by:** `process_pptx()`.

**Input:** `pptx_path`. **Output:** nothing if the file is fine; otherwise it
raises an error.

**Checks, in order**

| Check | Error if it fails |
|---|---|
| The file exists | `FileNotFoundError`: "PowerPoint file does not exist" |
| It's a file, not a folder | `ValueError`: "Expected a file" |
| Its name ends in `.pptx` (any capitals) | `ValueError`: "Unsupported file format" |
| It isn't empty (0 bytes) | `ValueError`: "... is empty" |
| `python-pptx` can open it | `ValueError`: "... is not a valid or readable PowerPoint presentation" |

**Notes**
- Old `.ppt` files are rejected. Save them as `.pptx` first.
- A password-protected presentation can't be opened, so it gets the "not valid"
  message, which doesn't explain the real reason.

### 5.8 `extract_slide_scripts()`

**Purpose:** decides what will be said on each slide.

**Called by:** `process_pptx()`.

**Calls:** `is_hidden_slide()`, `get_slide_notes()`, `shape_texts()`,
`text_to_script()`.

**Input:** `pptx_path`, `cfg`. **Output:** a list with one text per **visible**
slide, in slide order: `["text for slide 1", "text for slide 3", ...]`.

**Steps**

1. Open the presentation with `python-pptx`. `prs.slides` gives the slides in
   the order they appear in the presentation.
2. **Skip hidden slides.** For each slide, numbered from 1, check
   `is_hidden_slide()`. If it's hidden, log `Skipping hidden slide N.` and move
   on to the next slide.
3. For each visible slide, choose the text in this order:

   | Priority | Source | Example |
   |---|---|---|
   | 1 | The slide's **speaker notes**, from `get_slide_notes()` | The narration you typed in the Notes pane |
   | 2 | The slide's **visible text**: every text box, table and grouped shape, from `shape_texts()`. Each one goes through `text_to_script()`, so every bullet point and table row ends with a pause | Title and bullet points |
   | 3 | The words **"Slide N."** | When the slide has no text at all |

4. If the text is longer than `max_script_chars_per_slide` (5000), cut it to that
   length and log a warning.
5. If no slides are left (the deck is empty, or every slide is hidden), raise
   `ValueError`: "... has no visible slides. There is nothing to make a video
   from." Otherwise return the list.

**Notes**
- **Speaker notes give the best result.** Visible text is usually short bullet
  points, which don't sound natural when read aloud.
- For visible text, shapes are read in the order they were added to the slide,
  which isn't always top to bottom on screen.
- **Tables and grouped shapes are read** (fixes P28). Before, only plain text
  boxes were, so a slide whose content was a table was read as just its title.
- Text that is too long is cut at exactly 5000 characters, which can be in the
  middle of a word.
- In "Slide N.", N is the slide's number **in the deck**, counting hidden
  slides, so it matches what PowerPoint shows.

### 5.8b `shape_texts()`

**Purpose:** collects the visible text of a slide, from every kind of shape that
can hold text.

**Called by:** `extract_slide_scripts()`, for a slide without notes.

**Input:** `shapes`, a slide's shapes. **Output:** gives back one text per shape
(it's a *generator*: `yield` hands out one value at a time).

| Shape | What it gives |
|---|---|
| A **group** | The texts of the shapes inside it. It calls itself on the group, so groups inside groups work too |
| A **table** | One line per row, with the cells joined by commas. Empty cells are left out |
| A **text box** or placeholder | Its text, one line per paragraph |
| Anything else (picture, chart) | Nothing |

A table with the rows *Source / Cost* and *Solar / Low* gives:

```
Source, Cost
Solar, Low
```

and is then spoken as "Source, Cost. Solar, Low."

**Notes**
- Text inside charts and SmartArt isn't read.

### 5.8a `is_hidden_slide()`

**Purpose:** tells whether a slide is hidden in PowerPoint.

**Called by:** `extract_slide_scripts()`, once per slide.

**Input:** `slide`. **Output:** `True` if the slide is hidden, otherwise `False`.

```python
return slide._element.get("show") in ("0", "false")
```

When you hide a slide in PowerPoint (right-click it, then **Hide Slide**), it
adds `show="0"` to that slide's XML. `slide._element` is the slide's XML, and
`.get("show")` reads that mark. A visible slide has no mark at all, so it gives
`None`. XML allows `"false"` as well as `"0"`, so both are checked.

LibreOffice uses the same mark to leave a slide out of the PDF. That's why the
scripts and images always match.

**Notes**
- `python-pptx` has no public way to read this mark, so the code uses
  `_element`. The `_` means it's an internal part of the library, which could
  change in a future version.

**Tested**

| Test | Result |
|---|---|
| Slides A, B (hidden), C, where C has no notes | Scripts `["Notes for A", "Title C"]`, 2 images, video made. Image 2 shows C, with C's narration and subtitle |
| Every slide hidden | Stops at once with "... has no visible slides" |
| `Renewable_Energy_Basics_Test.pptx` (no hidden slides) | Scripts identical to before |

### 5.9 `get_slide_notes()`

**Purpose:** reads the speaker notes of one slide.

**Called by:** `extract_slide_scripts()`, once per slide.

**Calls:** `text_to_script()`.

**Input:** `slide`, one slide from `prs.slides`. **Output:** the slide's notes as
cleaned text, or `""` if it has none.

```python
def get_slide_notes(slide) -> str:
    if not slide.has_notes_slide:
        return ""
    notes_frame = slide.notes_slide.notes_text_frame
    if notes_frame is None:
        return ""
    return text_to_script(notes_frame.text)
```

**Steps**

1. `slide.has_notes_slide` checks whether the slide has a notes page. If not,
   return `""`. Checking first matters: reading `slide.notes_slide` on a slide
   without notes would create an empty notes page.
2. `notes_text_frame` is the text box where the notes are typed. If the notes
   page has no such box, return `""`.
3. Clean the text with `text_to_script()` and return it. Notes written as
   lines without full stops get a pause after each line, like bullet points. A
   notes box containing only spaces becomes `""`, so that slide falls back to its
   visible text.

The notes text box only holds the notes. Slide numbers, dates, headers and
footers are separate boxes, so they're never read.

**Notes**
- **History: this replaced `extract_notes_from_pptx()` to fix P2.** The old
  function opened the `.pptx` as a ZIP of XML files and matched notes to slides
  by the number in each slide's file name, such as `slide3.xml`. PowerPoint keeps
  those file names when slides are reordered, so after a reorder, notes were read
  over the wrong slides with no error. Reading notes from each slide object
  always follows the real order.

  Tested on a deck with the first slide moved to the end:

  | Position | Slide | Before the fix | After the fix |
  |---|---|---|---|
  | 1 | Text only, no notes | Another slide's notes | Its own text |
  | 2 | Blank | "Slide 2." | "Slide 2." |
  | 3 | Notes box with only spaces | Its own text | Its own text |
  | 4 | Has notes | Its title | Its notes |

  The scripts for `Renewable_Energy_Basics_Test.pptx`, which was never
  reordered, were identical before and after the fix.

### 5.10 `clean_text()`

**Purpose:** tidies text before it is spoken.

**Called by:** `extract_slide_scripts()`, `get_slide_notes()`.

**Input:** any text (or `None`). **Output:** the cleaned text.

```python
return re.sub(r"\s+", " ", s or "").strip()
```

- `s or ""` turns `None` into empty text.
- `re.sub(r"\s+", " ", ...)` replaces every run of spaces, tabs and new lines
  with one space.
- `.strip()` removes spaces at the start and end.

`"Point one\n\n  Point two  "` becomes `"Point one Point two"`.

`clean_text()` tidies one piece of text. To keep a pause between lines, text
with several lines goes through `text_to_script()` (5.10a) instead, which uses
`clean_text()` on each line.

### 5.10a `text_to_script()`

**Purpose:** turns text with one item per line (bullet points, notes, table
rows) into one line to be spoken, with a pause after each item.

**Called by:** `get_slide_notes()`, `extract_slide_scripts()`.

**Input:** text with line breaks. **Output:** one line of text.

**Steps**

1. Split the text into lines. A new paragraph (`\n`) and a line break inside a
   paragraph (`\v`, Shift+Enter in PowerPoint) both count.
2. Clean each line, and remove a bullet character typed at its start, such as
   `•`, `-` or `*`, so it isn't spoken. Empty lines are dropped.
3. **Add a full stop** to a line that doesn't end with punctuation
   (`. ! ? : ; , …`), if the next line starts with a capital letter or a number,
   or if it's the last line. The full stop makes the voice pause.
4. Join the lines with spaces.

| Text | Spoken as |
|---|---|
| `Solar power` / `Wind power` | `Solar power. Wind power.` |
| `This sentence wraps` / `onto the next line.` | `This sentence wraps onto the next line.` |
| `• First point` / `- Second point!` | `First point. Second point!` |
| `Welcome to the course.` | `Welcome to the course.` (unchanged) |

**Notes**
- **Bullet points now have pauses** (fixes P29). Before, all lines were joined
  with spaces, so bullets without full stops ran together: "Solar power Wind
  power".
- A line followed by one starting with a **lowercase** letter is treated as a
  sentence that wraps onto the next line, so no full stop is added.
- Checked on your two test decks, which have no notes: every slide now has a
  pause between its title and each bullet point. Notes written as full sentences
  don't change.

### 5.11 `render_slides()`

**Purpose:** makes one image of each slide.

**Called by:** `process_pptx()`.

**Calls:** `find_soffice()`, then the programs LibreOffice and PyMuPDF.

**Input:** `pptx_path`; `work`, the run's work folder; `width` and `height`, the
video's size (1920 × 1080 unless given). **Output:** a list of image paths, in slide order: `[.../slides/slide_001.jpg, .../slides/slide_002.jpg, ...]`.

**Steps**

1. **Create three folders** inside the work folder:

   | Folder | Contents |
   |---|---|
   | `pdf/` | The presentation as a PDF |
   | `slides/` | One JPG per slide |
   | `libreoffice_profile/` | LibreOffice's settings for this run only |

2. **Turn the presentation into a PDF** with LibreOffice:
   ```bash
   soffice --headless -env:UserInstallation=<profile folder> --convert-to pdf --outdir <pdf folder> <file.pptx>
   ```

   | Part | Meaning |
   |---|---|
   | `--headless` | Run without opening a window |
   | `-env:UserInstallation=...` | Use a separate settings folder for this run. Two LibreOffice copies sharing one settings folder can fail, so this is what makes running two at a time safe |
   | `--convert-to pdf` | Save as PDF, one page per slide |

   The code runs it with `run_command()` (see 5.12a), with a limit of 10
   minutes. If LibreOffice freezes, it's stopped, and if it fails, its own error
   message is shown.
3. **Check the PDF exists.** If not, it stops with "LibreOffice did not create the
   expected PDF".
4. **Turn each PDF page into a JPG** with PyMuPDF:
   ```python
   zoom = min(width / page.rect.width, height / page.rect.height)
   pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
   pix.save(out, jpg_quality=90)
   ```
   - `page.rect` is the page's size in points. A widescreen slide is 960 × 540
     points, so `zoom` is 2.0 and the image is exactly **1920 × 1080**.
   - `min(...)` makes a slide of another shape, such as 4:3, as big as fits:
     1440 × 1080. FFmpeg then adds black bars at the sides.
   - `alpha=False` means no transparency, so the background is solid.
   - `jpg_quality=90` is high quality, out of 100.

**Notes**
- **Images are made at the video's size** (fixes P32). Before, the zoom was
  always 1.8, so a widescreen slide became a 1728 × 972 image that FFmpeg
  enlarged to 1920 × 1080, which made text a little soft. The zoom now follows
  `video_width` and `video_height`.
- Animations, transitions and embedded videos are lost. Each slide becomes one
  still image of its final state.
- LibreOffice draws the slides, not PowerPoint, so fonts and layouts can look
  slightly different.
- LibreOffice has a time limit, and its error messages are shown (fixes P30
  and P31; see 5.12a).

### 5.12 `find_soffice()` and `find_ffmpeg()`

**Purpose:** find the LibreOffice and FFmpeg programs on the computer.

**Called by:** `render_slides()` and `build_video()`.

**Output:** the full path of the program, or a `FileNotFoundError` with
installation advice.

**`find_soffice()`** checks these places in order and returns the first that
exists:

| Place | Platform |
|---|---|
| Anywhere on the `PATH` (`shutil.which("soffice")`) | Any |
| `/Applications/LibreOffice.app/Contents/MacOS/soffice` | Mac |
| `C:\Program Files\LibreOffice\program\soffice.exe` and the `(x86)` folder | Windows |
| `/usr/bin/soffice`, `/usr/local/bin/soffice` | Linux |

The `PATH` is the list of folders the terminal searches when you type a
program's name.

**`find_ffmpeg()`** only searches the `PATH`.

### 5.12a `run_command()`

**Purpose:** runs an outside program (LibreOffice, FFmpeg or FFprobe) with a time
limit, and makes its failures easy to understand.

**Called by:** `render_slides()`, `probe_duration()` and `build_video()`. Every
outside program in the project is run through it.

**Input:**

| Parameter | Meaning |
|---|---|
| `cmd` | The command, as a list: `[program, option, option, ...]` |
| `description` | What is being done, for error messages, such as `"LibreOffice converting MyFile.pptx to PDF"` |
| `timeout` | The time limit, in seconds |

**Output:** the program's result, with its printed output in `.stdout`. If
anything goes wrong, it raises `RuntimeError`.

**Time limits**

They're set at the top of `ppt_youtube_agent.py` and are generous; each step
normally takes seconds:

| Constant | Value | Used for |
|---|---|---|
| `LIBREOFFICE_TIMEOUT` | 10 minutes | Presentation to PDF |
| `FFMPEG_CLIP_TIMEOUT` | 5 minutes | One clip per slide |
| `FFMPEG_JOIN_TIMEOUT` | 10 minutes | Joining the clips |
| `QUICK_COMMAND_TIMEOUT` | 1 minute | FFprobe, and the thumbnail |

**Steps**

1. **Start the program in its own process group.** A process group is a family:
   the program plus any helper processes it starts. On Mac and Linux this is
   `start_new_session=True`; on Windows it's `CREATE_NEW_PROCESS_GROUP`.
2. **Wait for it, up to the time limit**, with `process.communicate(timeout=...)`,
   which also collects what it printed.
3. **If it runs too long**, stop the whole family with `_stop_process_tree()`:
   `os.killpg()` on Mac and Linux, `taskkill /T` on Windows. Then raise
   `RuntimeError`, for example: *"LibreOffice converting MyFile.pptx to PDF took
   longer than 600 seconds and was stopped."*
4. **If it fails**, raise `RuntimeError` with the last 3 lines of its error output,
   found by `_last_lines()`, for example: *"FFmpeg making the clip for slide 1
   failed (exit code 254): ... Error opening input file ... No such file or
   directory"*.
5. Otherwise return the result.

**Why stop the whole family?** LibreOffice can start a helper process of its own.
Python's built-in time limit only stops the program it started, which can leave
the helper running in the background.

**Why it matters:** a batch holds the batch lock (5.5a) until it ends. Without
time limits, one frozen program would keep the lock forever, and every later
batch, n8n call and upload would only get "busy".

When a step fails or is stopped, the error goes up to `process_next()`. That
presentation is marked `failed` and moved to `failed/` with the message, and the
batch carries on with the others.

**Tested**

| Test | Result |
|---|---|
| A program that freezes and starts a helper, with a 2-second limit | Stopped after 2.0 s, and its helper was stopped too |
| A program that fails with "Error: disk full" | The error included "Error: disk full" |
| Real FFmpeg with a missing input file | The error included "Error opening input file ... No such file or directory" |
| A batch of two presentations, LibreOffice frozen on one (3-second limit) | The frozen one failed with the time-limit message and its helper was stopped; the other got its video; the lock was free afterwards |

The Windows branch hasn't been tested, as it can only run on Windows.

### 5.13 `build_video()`

**Purpose:** turns the scripts and slide images into the final MP4, plus
subtitles and a thumbnail.

**Called by:** `process_pptx()`.

**Calls:** `find_ffmpeg()`, `make_tts_with_retry()`, `probe_duration()`,
`subtitle_cues()`, `srt_time()`, then the program FFmpeg.

**Input:**

| Parameter | Meaning |
|---|---|
| `scripts` | The text for each slide, from `extract_slide_scripts()` |
| `slide_images` | The image of each slide, from `render_slides()` |
| `work` | The run's work folder |
| `out_mp4` | Where to save the video |
| `cfg` | The settings |

**Output:** `out_mp4`. The `.srt` and thumbnail are saved next to it.

The function works in five stages.

#### Stage 1: Make the narration

For each slide, one after another:

```python
make_tts_with_retry(script, audio, cfg, f"slide {i}")   # audio/slide_001.mp3
durations.append(probe_duration(ffmpeg, audio))         # e.g. 12.4 seconds
```

`make_tts_with_retry()` tries up to 3 times if the speech service fails (see
5.14). Each slide's audio length, plus the pause, decides how long that slide
stays on screen.

#### Stage 2: Make one video clip per slide

FFmpeg combines each image with its audio:

```bash
ffmpeg -y -loop 1 -framerate 25 -i slide_001.jpg -i slide_001.mp3 \
  -vf "scale=1920:1080:force_original_aspect_ratio=decrease,pad=1920:1080:(ow-iw)/2:(oh-ih)/2,setsar=1" \
  -af apad -t 12.900 -r 25 -c:v libx264 -preset veryfast -crf 23 \
  -c:a aac -b:a 160k -pix_fmt yuv420p segments/segment_001.mp4
```

| Part | Meaning |
|---|---|
| `-y` | Overwrite the output if it exists |
| `-loop 1 -i slide_001.jpg` | Repeat the image so it becomes a video |
| `-i slide_001.mp3` | The audio track |
| `scale=...:force_original_aspect_ratio=decrease` | Resize the image to fit inside 1920 × 1080 without stretching it |
| `pad=1920:1080:(ow-iw)/2:(oh-ih)/2` | Add black bars to fill 1920 × 1080, keeping the image centred |
| `setsar=1` | Use square pixels, so players show the right shape |
| `-af apad` | Add silence after the end of the audio, for as long as needed |
| `-t 12.900` | Make the clip as long as the narration (12.4 s) plus the pause (`slide_pause_seconds`, 0.5 s). Both the image and the padded audio go on for ever, so this is what ends the clip |
| `-r 25` | 25 frames per second (`fps` setting) |
| `-c:v libx264 -preset veryfast -crf 23` | Encode as H.264, the most compatible video format. `crf 23` is good quality; lower is better and larger |
| `-c:a aac -b:a 160k` | Encode the audio as AAC at 160 kbit/s |
| `-pix_fmt yuv420p` | A colour format every player supports |

The width, height and frame rate come from `config.json`.

#### Stage 3: Join the clips

1. Write a list of the clips to `concat.txt`:
   ```
   file '/.../segments/segment_001.mp4'
   file '/.../segments/segment_002.mp4'
   ```
   Each path is in single quotes. A `'` inside a path, as in `Sam's_Deck`, is
   written as `'\''`: close the quote, an escaped `'`, open a new quote.
2. Join them:
   ```bash
   ffmpeg -y -f concat -safe 0 -i concat.txt -c copy -movflags +faststart out.mp4
   ```

   | Part | Meaning |
   |---|---|
   | `-f concat -i concat.txt` | Read the clips from the list, one after another |
   | `-safe 0` | Allow full paths in the list |
   | `-c copy` | Join without re-encoding, which is fast and loses no quality. This works because every clip has the same format |
   | `-movflags +faststart` | Put the video's index at the start of the file, so it can start playing before it has fully downloaded |

#### Stage 4: Write the subtitles

One subtitle per sentence, made by `subtitle_cues()` (5.13a). `srt_time()`
formats the times:

```
1
00:00:00,000 --> 00:00:02,963
Energy sources.

2
00:00:02,963 --> 00:00:04,148
Solar.

3
00:00:04,148 --> 00:00:05,136
Wind.

4
00:00:05,636 --> 00:00:06,846
Costs.
```

Between subtitles 3 and 4 is the 0.5-second pause, with no subtitle.

#### Stage 5: Make the thumbnail

FFmpeg resizes the first slide's image to 1280 × 720, with black bars if needed,
and saves it as `<name>_thumbnail.jpg`.

**Notes**
- **A pause after each slide** (fixes P34). Before, the next slide's narration
  started the moment the previous one ended. The pause is set by
  `slide_pause_seconds`; `0` turns it off.
- **Subtitles are split by sentence** (fixes P36). Before, each subtitle was a
  whole slide's text, which could be a long paragraph on screen at once.
- The subtitles and thumbnail aren't uploaded to YouTube.
- Narration is made one slide at a time, even though the slides don't depend on
  each other.
- **File names with an apostrophe work** (fixes P35). Tested with
  `Sam's_Deck.pptx`: without the escaping, the `'` would end the quoted path
  early in Stage 3.
- Every FFmpeg step has a time limit, and its error messages are shown (fixes
  P30 and P31; see 5.12a).
- Leftover code was removed (fixes P37): an unused `pptx_path` parameter and
  a commented-out test line. Also removed elsewhere: an unused import,
  `PackageNotFoundError`, and an unused function in `job_registry.py`,
  `find_recent_failed_job()`.

**Tested** with real LibreOffice, text-to-speech and FFmpeg, on a test deck
called `Sam's_Deck.pptx` with bullet points, a table, a group and an empty slide:

| Check | Result |
|---|---|
| Slide images | All 1920 × 1080 |
| Each clip | Narration + 0.5 s; the end of each clip is silent |
| The whole video | As long as all the clips together; 1920 × 1080 with sound |
| Subtitles | 10, one per sentence, none during the pauses |
| Made twice | `Sam's_Deck/` and `Sam's_Deck_2/`; the first video kept |

### 5.13a `subtitle_pieces()` and `subtitle_cues()`

**Purpose:** split the narration into short subtitles and time them.

**Called by:** `build_video()`, Stage 4.

**`subtitle_pieces(script)`** splits one slide's text into pieces:

1. Split after every `.`, `!`, `?` or `…` that is followed by a space: one piece
   per sentence.
2. A sentence longer than `SUBTITLE_MAX_CHARS` (84 characters, about two lines)
   is split between words into parts of about equal length.

**`subtitle_cues(scripts, durations, pause)`** times the pieces. Each slide's
narration time is shared between its pieces **by their length**: a piece with a
quarter of the slide's characters is shown for a quarter of its narration. Then
the clock moves on by the pause, which has no subtitle.

It returns `(start, end, text)` for every subtitle.

For example, a slide with "Aa. Bbbbbbb." and 3 seconds of narration: "Aa." has 3
of the 11 characters, so it's shown for 3/11 × 3 = 0.82 seconds, then
"Bbbbbbb." until 3.0 seconds.

**Notes**
- Timing by length is an estimate: the voice doesn't speak every character at
  exactly the same speed, so a subtitle can be a little early or late.

### 5.14 `make_tts()` and `make_tts_with_retry()`

**Purpose:** turns one slide's text into spoken audio.

**Called by:** `make_tts()` is called by `make_tts_with_retry()`, which
`build_video()` calls once per slide.

**Input:** `text`, `out_file` (the MP3 to create), `cfg`. **Output:** none; it
saves the MP3.

```python
communicate = edge_tts.Communicate(
    text=text, voice=voice,
    rate=cfg.get("rate", "+0%"),
    volume=cfg.get("volume", "+0%"),
)
await communicate.save(str(out_file))
```

It sends the text to Microsoft's online text-to-speech service, with the voice,
speed and volume from `config.json`, and saves the reply as an MP3.

`async def` and `await` mean the function waits for the internet without
blocking. That's why it has to be started with `asyncio.run()`.

**`make_tts_with_retry(text, out_file, cfg, label)`** runs `make_tts()` and
tries again if it fails:

1. Run `make_tts()`, with a limit of `TTS_TIMEOUT` (120 seconds).
2. Check the MP3 exists and isn't empty. An empty file counts as a failure.
3. **If it failed:** delete any half-made file, log a warning, wait, and try
   again. The waits are in `TTS_RETRY_WAITS`: 2 seconds, then 5 seconds.
4. After 3 failed tries, raise an error that names the slide:
   ```
   Text-to-speech failed for slide 2 after 3 tries: <the last error>
   ```

The warning for a failed try looks like this:

```
Text-to-speech failed for slide 1 (try 1 of 3): <error>. Trying again in 2 s.
```

**Notes**
- **Brief network problems no longer fail the video** (fixes P33). Before, there
  was no retry and no time limit, so one dropped connection failed the whole
  video, and a frozen connection could wait for ever.
- It needs internet.
- `edge-tts` isn't an official Microsoft product. If Microsoft changes the
  service, it can stop working without notice.

### 5.15 `probe_duration()`

**Purpose:** measures how long an audio file is.

**Called by:** `build_video()`, once per slide.

**Input:** `ffmpeg` (FFmpeg's path), `audio_path`. **Output:** the length in
seconds, such as `12.4`.

**Steps**

1. Look for `ffprobe`, a tool that comes with FFmpeg. Check next to FFmpeg
   first, then on the `PATH`. If it isn't found, raise `FileNotFoundError`.
2. Ask it for the length only:
   ```bash
   ffprobe -v error -show_entries format=duration -of default=noprint_wrappers=1:nokey=1 slide_001.mp3
   ```
   This prints only a number, such as `12.400000`.
3. Return that number, but at least `0.5`, so a slide is never shown for less
   than half a second.

### 5.16 `srt_time()`

**Purpose:** formats seconds the way subtitle files need.

**Called by:** `build_video()`.

**Input:** seconds, such as `75.5`. **Output:** text in the form
`HH:MM:SS,mmm`, such as `00:01:15,500`.

It converts the seconds to milliseconds, then splits them into hours, minutes,
seconds and milliseconds with `divmod()`, which gives both the result of a
division and the remainder.

### 5.17 The YouTube functions

Five functions handle YouTube. They are all in `ppt_youtube_agent.py`.

| Function | Job | Called by |
|---|---|---|
| `youtube_service()` | Loads the saved login and connects to YouTube | `authenticate()`, `upload_to_youtube()`, `_upload_videos()` |
| `authenticate()` | Signs in and shows your channel | `main()` for `--auth` |
| `video_title()` | Works out a video's YouTube title | `_upload_videos()` |
| `upload_to_youtube()` | Uploads one video | `_upload_videos()`, `main()` for `--input --upload` |
| `save_youtube_url()` | Saves the link in a text file next to the video | `_upload_videos()`, `main()` for `--input --upload` |

**Two words used below:**

| Word | Meaning |
|---|---|
| **OAuth** | Google's way of letting an app act for you without seeing your password. You sign in on Google's own page, and Google gives the app a *token* |
| **Token** | A saved permission, kept in `token.json`. It has an *access token*, which works for about an hour, and a *refresh token*, which is used to get a new access token without signing in again. While the app is in Testing mode, the refresh token stops working after 7 days |

#### `youtube_service(interactive=False)`

**Purpose:** returns a connection to the YouTube Data API, using the saved login.

**Input:** `interactive`: whether it may open the browser to sign in. Only
`authenticate()` passes `True`. **Output:** a YouTube client object, used to
make requests such as `youtube.videos().insert(...)`.

**Steps**

1. **Check `credentials.json` exists.** It identifies the app to Google (see
   2.3). If it's missing, stop with `FileNotFoundError`.
2. **Load `token.json`**, if it exists:
   ```python
   creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)
   ```
   An empty or damaged file raises `ValueError`. That's logged as a warning, and
   the login is treated as missing.
3. **If the login is valid, use it.** `build("youtube", "v3", credentials=creds)`
   creates the client. This is the usual case.
4. **If it has expired, try to renew it** with the refresh token:
   ```python
   creds.refresh(Request())
   ```
   If Google refuses (`RefreshError`, usually `invalid_grant`), log a warning and
   treat the login as missing. That happens every 7 days in Testing mode, or if
   you removed the app's access in your Google account.
5. **If there is still no valid login:**
   - `interactive=False` (uploads): stop with the "YouTube login is missing or
     has expired" message from 2.3.
   - `interactive=True` (`--auth`): open the browser:
     ```python
     flow = InstalledAppFlow.from_client_secrets_file(str(creds_path), SCOPES)
     creds = flow.run_local_server(port=0)
     ```
     `run_local_server()` starts a small web server on your computer. `port=0`
     lets the system pick a free port. After you sign in, Google sends the
     browser back to that server with a one-time code, and the library swaps the
     code for a token.
6. **Save the login** to `token.json`, then return the client.

`SCOPES`, at the top of the file, lists what the app asks permission for:

| Scope | Allows |
|---|---|
| `youtube.upload` | Uploading videos |
| `youtube.readonly` | Reading your channel's name, which `--auth` shows |

**Notes**
- Step 6 only runs after a renewal or a new sign-in. A valid login returns at
  step 3 without rewriting `token.json`.
- Changing `SCOPES` means you must sign in again: an old token doesn't have the
  new permission.

#### `authenticate()`

**Purpose:** signs in to YouTube and confirms which channel is connected.

**Steps**

1. Get a client with `youtube_service(interactive=True)`. This opens the
   browser only if the saved login is missing or can't be renewed.
2. Ask YouTube for your own channel:
   ```python
   svc.channels().list(part="snippet", mine=True).execute()
   ```
   `mine=True` means "the channel of the signed-in account". `part="snippet"`
   asks for its basic details, such as the name.
3. If no channel comes back, stop: the Google account you signed in with has no
   YouTube channel.
4. Log each channel's name and ID:
   ```
   Authenticated YouTube channel: <channel name> (UC...)
   OAuth token saved. You can now upload automatically.
   ```

**Notes**
- If the saved login still works, `--auth` doesn't open the browser. It just
  shows the channel. That makes it a quick way to check the login.
- This request costs 1 quota unit (see the note on quota below).

#### `video_title(file_name)`

**Purpose:** gives the YouTube title for a presentation.

**Input:** the presentation's file name, as the batch knows it, such as
`a1b2c3d4_My_Course-Intro.pptx`. **Output:** the title, such as
`My Course Intro`.

**Steps**

1. Look up the name the file was sent with, with
   `job_registry.find_original_name()`. The server saves it for every upload
   (see 4.3). For a file you put in `input_ppt/` yourself there is none, so the
   file name itself is used.
2. Remove `.pptx`, turn `_` and `-` into spaces, and cut it to 100 characters,
   YouTube's limit for titles.

If looking up the name fails, the error is logged and the file name is used, so
a title problem never stops an upload.

#### `upload_to_youtube(video_path, cfg, title=None, youtube=None)`

**Purpose:** uploads one video and returns its YouTube video ID.

**Input:**

| Parameter | Meaning |
|---|---|
| `video_path` | The MP4 to upload |
| `cfg` | The settings |
| `title` | The title. If not given, it's made from the video's file name |
| `youtube` | A client from `youtube_service()`. A batch passes one, so that it signs in once for all its videos. If not given, it gets one itself |

**Output:** the video ID, such as `Ab12Cd34Ef5` (11 characters). The link is
`https://www.youtube.com/watch?v=<ID>`.

**Steps**

1. **Make the description:** the title, a fixed sentence ("In this video, the
   presentation slides are narrated in English."), then
   `channel_description_suffix` from `config.json`. It's cut to 5,000
   characters, YouTube's limit.
2. **Make the request body**, from `config.json`:

   | Part | Field | Setting |
   |---|---|---|
   | `snippet` | `title`, `description` | Steps above |
   | | `tags` | `youtube_tags` |
   | | `categoryId` | `youtube_category_id` |
   | | `defaultLanguage` | `youtube_language` |
   | `status` | `privacyStatus` | `youtube_privacy` (`private` if missing) |
   | | `selfDeclaredMadeForKids` | `made_for_kids` |
   | | `containsSyntheticMedia` | `contains_synthetic_media` |

3. **Prepare the file** for a *resumable* upload, in pieces of 8 MB:
   ```python
   media = MediaFileUpload(str(video_path), mimetype="video/mp4",
                           chunksize=8 * 1024 * 1024, resumable=True)
   request = youtube.videos().insert(part="snippet,status", body=body, media_body=media)
   ```
4. **Send it piece by piece.** Each `next_chunk()` sends one piece and logs the
   progress, such as `YouTube upload: 45.2%`. When the last piece is accepted,
   `response` holds the new video's details.
5. Log the link and return the ID.

**Notes**
- **Quota.** The free YouTube Data API allows 10,000 *units* a day. An upload
  costs about 1,600, so about 6 uploads a day. Reading the channel costs 1. The
  count resets at midnight Pacific Time. When it's used up, YouTube answers
  `quotaExceeded`, and the batch waits for a later day without using up any
  tries (see 5.5, Stage D).
- **If the upload fails half way**, this function raises the error. It doesn't
  try again itself. In a batch, the upload is tried again by a later batch, from
  the start.
- Only the video is uploaded. The subtitles (`.srt`) and the thumbnail are not.
  Uploading them would need more API requests: captions cost 400 quota units
  each, and custom thumbnails need a verified YouTube account.
- `selfDeclaredMadeForKids` and `containsSyntheticMedia` are declarations to
  YouTube. Check they're right for your videos.

#### `save_youtube_url(video, youtube_url)`

**Purpose:** saves the link in a text file next to the video:
`output_videos/<name>/<name>_youtube_url.txt`.

If the file can't be written, the error is logged but not raised. The upload has
already succeeded, and the link is also in `jobs.db` (for batches) and in the
printed result.

**Tested** (earlier, while fixing P5, P7 and P14, with stand-ins for Google):

| Test | Result |
|---|---|
| An expired token, checked with Google | `invalid_grant`, then the clear "login is missing or has expired" message |
| `token.json` empty or missing | The same message for uploads; `--auth` opened the sign-in flow and saved a new token |
| No internet while renewing | A network error, and no browser |
| `youtube_privacy` missing | Uploaded as `private` |
| Real `--auth` | Showed the channel name |

**Notes**
- **`--input FILE --upload` checks the login before making the video** (fixes
  P41). Before, it checked only when uploading: with an expired login, the video
  was made but not uploaded, and as `--input` isn't recorded in `jobs.db`, no
  batch could retry it. Now it stops at once with the "login is missing or has
  expired" message.

### 5.18 `job_registry.py`

**Purpose:** keeps the history of every presentation a batch has handled, in a
small database file, `jobs.db`. The batch uses it to spot duplicates, to know
which uploads to try again, and `/jobs/...` uses it to answer questions.

`jobs.db` is a **SQLite** database: a whole database in one file, built into
Python, with no server to install. The code talks to it in SQL, the standard
language for databases.

**Called by:** `_process_batch()` and its helpers in `ppt_youtube_agent.py`,
`video_title()`, and `server.py`.

#### The tables

**`jobs`**: one row per presentation a batch registered.

| Column | Holds | Set by |
|---|---|---|
| `job_id` | A unique ID, such as `6f00b89c-...` (a UUID) | `register_job()` |
| `filename` | The file name in `input_ppt/` when it was registered | `register_job()` |
| `file_hash` | The SHA-256 fingerprint of the file's contents | `register_job()` |
| `status` | `processing`, `success` or `failed` | `register_job()`, `update_job_status()` |
| `created_at` | When it was registered, in UTC, such as `2026-12-30T14:02:35+00:00` | `register_job()` |
| `output_path` | The video's path | `update_job_status()` |
| `stored_path` | Where the presentation is now: `processed/`, `failed/`, or empty if deleted | `update_job_stored_path()` |
| `error` | Why making the video failed | `update_job_status()` |
| `upload_status` | `not_requested`, `pending`, `uploading`, `success` or `failed` | `update_upload_status()` |
| `youtube_url` | The video's YouTube link | `update_upload_status()` |
| `upload_error` | Why the last upload failed | `update_upload_status()` |
| `upload_attempts` | How many failed uploads counted as a try (at most 3 are made) | `update_upload_status()` |

**`original_names`**: one row per file sent to the server.

| Column | Holds |
|---|---|
| `stored_name` | The name with the random prefix, such as `a1b2c3d4_MyFile.pptx` |
| `original_name` | The name it was sent with, `MyFile.pptx` |
| `created_at` | When it was received |

There's also an **index** on `file_hash` and `created_at`: a sorted list that
lets the duplicate check find matching rows without reading every row.

#### Settings at the top

| Name | Value | Meaning |
|---|---|---|
| `DB_PATH` | `jobs.db` in the project folder | Where the database is |
| `MAX_UPLOAD_ATTEMPTS` | `3` | Failed upload tries before giving up |
| `UPLOAD_RETRY_DAYS` | `7` | Only videos made in this many days are retried |

#### The functions

**Files**

| Function | What it does |
|---|---|
| `calculate_file_hash(file_path)` | Reads the file in 1 MB pieces and returns its SHA-256 fingerprint, 64 characters. Reading in pieces means a large file is never loaded into memory at once |
| `move_job_file(source_path, destination_dir, job_id)` | Moves a presentation into `processed/`, `failed/` or `duplicates/`, renaming it `<name>_<first 8 characters of job_id>.pptx`. Creates the folder if needed. Raises `FileExistsError` rather than replace a file |

**Connecting**

`get_connection()` is used as `with get_connection() as connection:` by every
function below:

1. Open `jobs.db`. `timeout=30` means: if another program is writing to it,
   wait up to 30 seconds instead of failing at once.
2. `row_factory = sqlite3.Row` makes each row readable by column name, as in
   `row["status"]`.
3. When the `with` block ends normally, **commit**: save the changes. If it ends
   with an error, **roll back**: undo every change made in the block, so the
   database is never left half updated. Either way, close the connection.

**Setting up**

`initialize_database()` makes sure the tables exist and are up to date. It's
called when the server starts and at the start of every batch, so it must be
safe to run many times:

1. `CREATE TABLE IF NOT EXISTS jobs (...)`: create the table only if it's
   missing.
2. `PRAGMA table_info(jobs)` lists the columns the table has. Each column added
   since the first version (`stored_path`, `upload_status`, `error`,
   `youtube_url`, `upload_error`, `upload_attempts`) is added with
   `ALTER TABLE ... ADD COLUMN` if it's missing. Existing rows are kept; they
   get the column's default value.
3. Create the index and the `original_names` table if they're missing.

This is how a `jobs.db` from an older version is upgraded in place.

**Registering a job**

`register_job(filename, file_hash, stored_path)` checks for a duplicate and
registers the file, **as one step**:

```python
connection.execute("BEGIN IMMEDIATE")
existing_job = connection.execute("""
    SELECT * FROM jobs
    WHERE file_hash = ? AND created_at >= ?
      AND status IN ('processing', 'success')
    ORDER BY created_at DESC LIMIT 1
""", (file_hash, cutoff_time)).fetchone()
```

1. `BEGIN IMMEDIATE` takes the database's write lock **before** checking. Two
   programs registering the same file at the same moment therefore can't both
   see "no duplicate" and both register it.
2. Look for a job with the same fingerprint, from the last 24 hours, that is
   `processing` or `success`. A `failed` job doesn't count, so a fixed file can
   be tried again at once.
3. Found: return `(False, that job)`. Not found: insert a new row with status
   `processing`, and return `(True, new job ID)`.

The `?` marks are filled in by SQLite from the values after the SQL. Never
building SQL by pasting values into the text keeps it safe from file names that
contain quotes.

**Updating a job**

| Function | What it does |
|---|---|
| `update_job_status(job_id, status, output_path=None, error=None)` | Sets `status`, `output_path` and `error`. Only `processing`, `success` and `failed` are allowed |
| `update_job_stored_path(job_id, stored_path)` | Records where the presentation is now (`None` if it was deleted) |
| `update_upload_status(job_id, upload_status, youtube_url=None, error=None, count_attempt=False)` | Sets `upload_status` and `upload_error`. `youtube_url` is kept once set. `count_attempt=True` adds one to `upload_attempts` |

Each raises `ValueError` if the job ID doesn't exist or the status isn't
allowed.

**Cleaning up and retrying**

| Function | What it does |
|---|---|
| `fail_interrupted_jobs()` | Marks work left by a run that stopped as `failed`, with a reason (see 5.5, Stage A). Returns how many jobs and uploads it changed |
| `find_uploads_to_retry()` | Lists the failed uploads that may be tried again, oldest first (see 5.5, Stage D) |
| `stop_upload_retries(job_id, reason)` | Sets `upload_attempts` to the maximum, so that upload is never tried again, and records why |

**Looking things up**

| Function | Returns | Used by |
|---|---|---|
| `find_recent_duplicate(file_hash)` | The newest `processing` or `success` job with that fingerprint from the last 24 hours, or `None` | `/jobs/...`, to say what a duplicate was a copy of |
| `find_latest_job_by_filename(filename)` | The newest job registered under that name, or `None` | `/jobs/...` |
| `save_original_name(stored_name, original_name)` | Nothing; saves the name a file was sent to the server with | `/upload-and-process` |
| `find_original_name(stored_name)` | That name, or `None` | `video_title()` |

#### Looking inside `jobs.db` yourself

The `sqlite3` program comes with macOS. Run it from the project folder:

```bash
# The last 5 jobs
sqlite3 -header -column jobs.db \
  "SELECT filename, status, upload_status, youtube_url, created_at
   FROM jobs ORDER BY created_at DESC LIMIT 5"

# Failed jobs and why
sqlite3 -header -column jobs.db \
  "SELECT filename, error FROM jobs WHERE status = 'failed'"

# Failed uploads, their tries and why
sqlite3 -header -column jobs.db \
  "SELECT filename, upload_attempts, upload_error FROM jobs WHERE upload_status = 'failed'"
```

Only read it this way. To change it, use the application: editing rows by hand
can make the duplicate check or the retries behave unexpectedly.

**Notes**
- Times are stored in UTC as text in one fixed format, so comparing them as text
  (`created_at >= ?`) gives the right order.
- `jobs.db` is never cleaned up. Each job is one small row, so it stays small
  for years.
- Deleting `jobs.db` is safe while no batch is running: it's created again,
  empty. You lose the history, the duplicate check forgets everything, and
  failed uploads are no longer retried.

### 5.19 `server.py`

**Purpose:** a small local web server, so that other programs, such as n8n or
`curl`, can start batches and send presentations. Section 4.3 explains how to
*use* each endpoint; this section explains the code.

It's built with **FastAPI**, a library for writing web servers in Python, and
run by **uvicorn**, the program that listens for requests and hands them to
FastAPI.

#### Starting

`./start_agent.sh` runs:

```bash
python -m uvicorn server:app --host 127.0.0.1 --port 8000
```

| Part | Meaning |
|---|---|
| `server:app` | Load `server.py` and serve the object called `app` in it |
| `--host 127.0.0.1` | Only answer requests from this computer |
| `--port 8000` | Listen on port 8000, so the address is `http://127.0.0.1:8000` |

When uvicorn loads `server.py`, the code at the top runs **once**:

```python
app = FastAPI(title="PPT-to-YouTube Agent", version="1.0")
setup_logging()
cfg = load_config()
job_registry.initialize_database()
```

1. Create the FastAPI app. The title appears on the `/docs` page.
2. Set up logging first, so any warning about `config.json` is logged.
3. Load `config.json`. If it has a problem, the server doesn't start, and the
   problem is shown.
4. Make sure `jobs.db` is ready.

#### How an endpoint is written

```python
@app.get("/health")
def health():
    return {"status": "ok", "service": "ppt-to-youtube-agent"}
```

`@app.get("/health")` is a *decorator*: it tells FastAPI to call the function
below for a `GET` request to `/health`. FastAPI turns the returned dictionary
into JSON. `@app.post(...)` does the same for `POST` requests.

These functions are plain `def`, not `async def`, so FastAPI runs each request
in a separate worker thread. A long batch therefore doesn't stop the server from
answering other requests, such as `/health` or `/jobs/...`.

FastAPI also builds the `/docs` page by itself, from these functions and their
descriptions.

#### `POST /process-next`: `run_queue()`

Calls `process_next()` and returns its result. If it raises an error, the reply
is error `500` with the message.

The request waits until the batch has finished, which can take many minutes.
That's why the n8n workflow allows its request up to 1 hour.

#### `POST /upload-and-process`: `upload_and_process()`

1. **Check the name** ends in `.pptx`. If not: error `400`.
2. **Choose a stored name** with a random prefix:
   ```python
   stored_name = f"{uuid.uuid4().hex[:8]}_{Path(file.filename).name}"
   ```
   `Path(...).name` keeps only the last part of the name the sender gave, so a
   name like `../../secret.pptx` can't place the file outside `input_ppt/`.
3. **Save the upload** to `input_ppt/uploads/<stored name>`.
4. **Check it** with `validate_pptx()`. If it isn't a readable presentation, move
   it to `input_ppt/failed/` and reply `400` with the reason.
5. **Save the original name** with `job_registry.save_original_name()`, for the
   YouTube title.
6. **Move it into `input_ppt/`** with `replace()`. A move within one disk happens
   in one step, so a batch never sees it half written.
7. **Queue a background batch**: `background_tasks.add_task(run_batch_in_background)`.
   FastAPI runs it **after** sending the reply.
8. **Reply** at once with `202 Accepted`, the stored name and `status_url`.

`status_code=202` in the decorator sets the reply code. 202 means "accepted, but
not finished".

#### `run_batch_in_background()`

Runs after an upload has been answered:

```python
while True:
    result = process_next(log_busy=False)
    if result.get("status") != "busy":
        return
    ...
    time.sleep(BATCH_RETRY_SECONDS)
```

1. Start a batch. If none was running, the batch processes the new file (and
   anything else waiting) and the task ends.
2. If another batch is running, log once that the file will be processed when it
   finishes, wait `BATCH_RETRY_SECONDS` (5), and try again.
3. After `BATCH_MAX_WAIT_SECONDS` (2 hours), log a warning and stop. The file
   stays in `input_ppt/` for the next batch.

Any error is logged with its traceback. There's no one to reply to: the reply
was sent before the task started.

#### `GET /jobs/{file name}`: `job_status()`

`{file_name}` in the address becomes the function's `file_name` parameter.

1. **Check the name.** It must be a plain file name ending in `.pptx`, with no
   folder in it. If not: `400`.
2. **Look in `jobs.db`** with `find_latest_job_by_filename()`. Found: reply with
   `job_reply(job)`. That covers `processing`, `success` and `failed`.
3. **Look in the folders**, for files no batch has registered:

   | Found in | Status |
   |---|---|
   | `input_ppt/<name>` | `queued` |
   | `input_ppt/duplicates/<stem>_*.pptx` | `duplicate`, plus `duplicate_of`: the earlier job with the same fingerprint |
   | `input_ppt/failed/<name>` | `rejected` |

4. **Look in `jobs.db` once more.** A batch may have registered the file while
   the folders were being checked.
5. Nothing found: `404`.

`job_reply(job)` turns a `jobs` row into the reply, leaving out empty fields.

`glob.escape(stem)` is used in the duplicates search because a file name can
contain characters such as `[` that `glob` would otherwise treat as a pattern.

**Notes**
- `cfg` is read once, when the server starts. `process_next()` reads
  `config.json` again for every batch, so most changes apply at once. But
  `/upload-and-process` and `/jobs/...` use the folders from start-up: restart
  the server after changing `input_dir`.
- There's no password. Anything that can reach the server can use it, which is
  why it only listens on `127.0.0.1`.
- The `version="1.0"` shown on `/docs` is fixed text. It isn't updated.

---

## 6. Data and folders

Where everything the application uses and makes is kept.

```
PPT_To_YouTube_Agent/
├── input_ppt/                  presentations waiting to be made into videos
│   ├── uploads/                files arriving through the server
│   ├── processed/              made into a video: <name>_<job id>.pptx
│   ├── failed/                 the video couldn't be made, or not a valid file
│   └── duplicates/             already processed in the last 24 hours
├── work/                       temporary files while a video is being made
│   ├── <name>_<time>_<random>/ one folder per run; deleted after success
│   └── process_next.lock       held while a batch runs (5.5a)
├── output_videos/
│   └── <name>/                 <name>_2/, <name>_3/ ... if it already exists
│       ├── <name>.mp4                  the video
│       ├── <name>.srt                  subtitles
│       ├── <name>_thumbnail.jpg        the first slide, 1280 × 720
│       └── <name>_youtube_url.txt      the link, once uploaded
├── logs/
│   ├── agent.log               the newest log lines
│   └── agent.log.1 ... .3      older logs, up to 5 MB each
├── jobs.db                     the job history (5.18)
├── config.json                 the settings (4.2)
├── credentials.json            identifies the app to Google (2.3). PRIVATE
├── token.json                  your saved YouTube login. PRIVATE
└── .ytagent/                   the Python environment (2.2)
```

### 6.1 The life of one presentation

```
you or the server put MyFile.pptx in input_ppt/
        │
        ▼  a batch starts (./run_once.sh, the server, n8n)
registered in jobs.db: processing
        │
        ├─ same file in the last 24 hours ─► input_ppt/duplicates/
        │
        ▼
work/MyFile_<time>_<random>/   PDF, slide images, audio, clips
        │
        ├─ fails ─► jobs.db: failed, with the error
        │           input_ppt/failed/MyFile_<id>.pptx
        │           work folder kept, to see what went wrong
        │
        ▼
output_videos/MyFile/   video, subtitles, thumbnail
jobs.db: success
input_ppt/processed/MyFile_<id>.pptx   (or deleted: delete_input_after_success)
work folder deleted
        │
        ▼  only if the batch uploads
jobs.db: upload_status uploading ─► success: youtube_url saved,
                                              <name>_youtube_url.txt written
                                └─► failed: tried again by a later batch
```

### 6.2 What each item is, and what you can delete

| Item | Made by | In git? | Safe to delete? |
|---|---|---|---|
| `input_ppt/` (the folder) | You. An empty `.gitkeep` file keeps it in git | Only `.gitkeep` | No, but you can empty its subfolders |
| `input_ppt/processed/`, `failed/`, `duplicates/` | Batches | No | Yes, once you don't need the presentations. Their history stays in `jobs.db` |
| `input_ppt/uploads/` | The server | No | Yes, while the server isn't receiving a file |
| `work/<run folders>` | `process_pptx()` | No | Yes, while no batch is running. Only failed runs leave one now |
| `work/process_next.lock` | `batch_lock()` | No | Only while no batch is running. It's made again |
| `output_videos/` | `process_pptx()` | No | Yes, once uploaded or copied elsewhere. A failed upload can't be retried if its video is gone |
| `logs/` | `setup_logging()` | No | Yes. A new log is started |
| `jobs.db` | `job_registry.py` | No | While no batch is running. See the note in 5.18 for what you lose |
| `config.json` | You | Yes | No: the application won't start without it |
| `credentials.json` | You, from Google Cloud | **Never** | It's needed to sign in. Download it again from Google Cloud if lost |
| `token.json` | `--auth` | **Never** | Yes: run `./authenticate_youtube.sh` to sign in again |
| `.ytagent/` | You (2.2) | No | Only to rebuild it: run the commands in 2.2 again |
| `ppts/` | You: your test presentations | No (untracked) | It's yours. The application never reads it |

"In git?" follows `.gitignore`, which lists the folders and files git must never
commit.

### 6.3 Private files

| File | Why it's private | If it leaks |
|---|---|---|
| `token.json` | Lets anyone upload to your channel | In your Google Account, under **Security**, remove this app's access, then sign in again |
| `credentials.json` | Identifies your Google Cloud app | Delete the OAuth client in Google Cloud and create a new one |
| `logs/` | Contains file names and paths. Logs from before the P19 fix also contain a used sign-in code | Low risk; delete old logs if you share the computer |

Both secret files are in `.gitignore`, so `git add .` can't commit them by
accident.

### 6.4 Keeping disk use down

The application cleans up its own temporary files: work folders are deleted
after success, and the logs are capped at about 20 MB. What grows is:

- `output_videos/`: every video, about 1 MB for each minute of video at the
  current settings (measured on the two test decks). Delete or move old ones.
- `input_ppt/processed/` and the other subfolders: a copy of every presentation.
  Set `"delete_input_after_success": true` to delete presentations once their
  video is made.


---

## 7. Known problems and improvements

Problems found while exploring the code. Each has an ID so other sections can
refer to it.

| ID | Problem | Where | Status |
|---|---|---|---|
| P1 | Finished videos were recorded as failed in `jobs.db` | `process_next()` | Fixed |
| P2 | Speaker notes were read over the wrong slide after slides were reordered (tested) | `extract_slide_scripts()`, now `get_slide_notes()` | Fixed |
| P3 | A run that was interrupted left its job as `processing`, so a rerun within 24 hours was treated as a duplicate | `_process_batch()`, `fail_interrupted_jobs()` | Fixed |
| P4 | A failed upload couldn't be retried without making the video again. Now later uploading batches try it again, up to 3 times | `process_next()`, `job_registry.py` | Fixed |
| P5 | An expired YouTube login crashed instead of opening the browser. Now `--auth` signs in again, and upload runs stop with a clear message | `youtube_service()` | Fixed |
| P6 | The server and n8n never uploaded. Now they do when `"auto_upload"` is `true` in `config.json` (off by default) | `server.py`, `process_next()` | Fixed |
| P7 | `--input` ignored `--upload` without any warning. It now uploads | `main()` | Fixed |
| P8 | There was no shortcut script that uploads. Now `run_and_upload.sh` and `.bat` | `*.sh`, `*.bat` | Fixed |
| P9 | The `.sh` scripts ended with a stray `EOF` line, which printed `EOF: command not found`. Removed | `*.sh` | Fixed |
| P10 | The `.bat` scripts started with a stray `\` line and used a `.venv` folder instead of `.ytagent`. Both fixed | `*.bat` | Fixed |
| P11 | `README.md` called the server endpoint `/upload-and-publish`, but the code calls it `/upload-and-process`. The README was rewritten: it was also out of date on the platform, the privacy default and uploading | `README.md` | Fixed |
| P12 | The server's `/process-next` always used 2 workers. `process_next()` now reads `max_workers` from `config.json` | `process_next()` | Fixed |
| P13 | `/upload-and-process` wasn't recorded in `jobs.db` and didn't check for duplicates. It now queues files for a normal batch. (It still reads `input_dir` from `config.json` only when the server starts) | `server.py` | Fixed |
| P14 | If `youtube_privacy` was missing, videos were uploaded as **public**. Now `private` | `upload_to_youtube()` | Fixed |
| P15 | `--no-upload` is never checked. Intended: it's the default and documented as an explicit option | `main()` | Fixed (documented) |
| P16 | When `--input` or `--auth` failed, the error wasn't written to `logs/agent.log`. Now it is, with exit code 1 | `main()` | Fixed |
| P17 | `config.json` wasn't checked. Unknown settings now give a warning, and wrong values a clear error | `load_config()`, `check_config()` | Fixed |
| P18 | `logs/agent.log` was never cleared or rotated, so it kept growing. Now a new file at 5 MB, keeping 3 old ones | `setup_logging()` | Fixed |
| P19 | The log stored the Google sign-in address and its one-time code. No longer logged | `setup_logging()` | Fixed |
| P20 | Two runs at the same time (for example n8n and a manual run) could break each other: the second moved the first run's files to `duplicates/` | `process_next()`, now `batch_lock()` | Fixed |
| P21 | An error after the video was made, such as when moving the presentation, marked the job `failed` even though the video existed. Now the job stays `success`, with a warning | `process_next()` | Fixed |
| P22 | A presentation that was still being copied into `input_ppt/` could be picked up half finished. Now left for the next batch | `process_next()`, `ready_files()` | Fixed |
| P23 | Duplicates were counted in `total` but not listed in `results`. Now listed, and counted in `duplicates` | `process_next()` | Fixed |
| P24 | The YouTube link was saved in a text file, but not in `jobs.db`. Now in both, and shown by `/jobs/...` | `process_next()`, `job_registry.py` | Fixed |
| P25 | The `work/` folder was never cleaned up, so it kept growing. Now a run's folder is deleted after success, kept after failure | `process_pptx()` | Fixed |
| P26 | A different presentation with the same file name replaced the earlier video without a warning. Now the new video goes in `<name>_2/` and so on | `process_pptx()` | Fixed |
| P27 | A presentation with a hidden slide always failed with `Slide/image count mismatch` (tested) | `extract_slide_scripts()`, `is_hidden_slide()` | Fixed |
| P28 | Text in tables and grouped shapes wasn't read when a slide had no notes. Now it is | `extract_slide_scripts()`, `shape_texts()` | Fixed |
| P29 | Bullet points without full stops ran together when spoken, with no pause. Now each line ends with a pause | `text_to_script()` | Fixed |
| P30 | LibreOffice and FFmpeg had no time limit, so if one froze, the run waited forever while holding the batch lock | `run_command()` | Fixed |
| P31 | When LibreOffice or FFmpeg failed, its own error message wasn't shown or logged | `run_command()` | Fixed |
| P32 | Slide images were 1728 × 972 and were enlarged to 1920 × 1080, which made text slightly soft. Now they're made at the video's size | `render_slides()` | Fixed |
| P33 | Text-to-speech had no retry, so a brief network problem failed the whole video. Now 3 tries, each with a time limit | `make_tts_with_retry()` | Fixed |
| P34 | There was no pause between slides. Now 0.5 s, set by `slide_pause_seconds` | `build_video()` | Fixed |
| P35 | A file name containing an apostrophe would break joining the clips. Now escaped, and tested | `build_video()` | Fixed |
| P36 | Each subtitle showed a whole slide's text at once. Now one per sentence | `subtitle_cues()` | Fixed |
| P37 | Leftover code: an unused `pptx_path` parameter and a commented-out test line. Removed, with an unused import and function | `build_video()` | Fixed |
| P38 | The server's `/upload-and-process` didn't use the batch lock, so a batch running at the same time could pick up its file | `server.py` | Fixed |
| P39 | The reason a job failed wasn't stored in `jobs.db`, so `/jobs/...` could only say `failed`. Now stored and shown | `process_next()`, `job_registry.py` | Fixed |
| P40 | A video made from a server upload got the random prefix in its YouTube title, such as "616e96c5 Cybersecurity Hygiene Test". Now the server saves the original name, and the title uses it | `video_title()`, `server.py` | Fixed |
| P41 | `--input FILE --upload` checked the YouTube login only after making the video, so with an expired login the video was made but not uploaded, and couldn't be retried. Now the login is checked first | `main()` | Fixed |
