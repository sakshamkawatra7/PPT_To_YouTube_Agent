# PPT-to-YouTube Agent

Turns PowerPoint presentations (`.pptx`) into narrated videos and, if you
choose, uploads them to your YouTube channel.

For each slide it reads the speaker notes (or, if there are none, the text on
the slide), turns them into English speech with an Indian-English voice, and
shows the slide while the narration plays. The result is an MP4 with subtitles
and a thumbnail. Everything runs on your own computer.

**The full guide is [docs/DOCUMENTATION.md](docs/DOCUMENTATION.md).** It explains
every command, setting and function. This README covers the essentials.

## What it costs

- Python, LibreOffice, FFmpeg and self-hosted n8n: free.
- YouTube Data API: free, within Google's daily quota (about 6 uploads a day).
- `edge-tts` uses Microsoft's online speech service. It needs internet, has no
  API key and no guarantee: if the service changes, it can stop working.

## 1. Install the tools

- **Python 3.11 or newer**: https://www.python.org/downloads/
- **LibreOffice**, which draws the slides: https://www.libreoffice.org/download/
- **FFmpeg**, which makes the video:
  - macOS: `brew install ffmpeg`
  - Windows: `winget install Gyan.FFmpeg`, then open a new terminal
- **n8n** (optional, for running automatically): https://docs.n8n.io/

Check FFmpeg with `ffmpeg -version` and `ffprobe -version`.

## 2. Set up Python

The scripts expect the Python environment in a folder called `.ytagent`.

macOS / Linux:

```bash
python3 -m venv .ytagent
source .ytagent/bin/activate
pip install -r requirements.txt
```

Windows (PowerShell):

```powershell
py -3 -m venv .ytagent
.\.ytagent\Scripts\Activate.ps1
pip install -r requirements.txt
```

## 3. Connect your YouTube channel

Only needed for uploading. You can make videos without it.

1. In https://console.cloud.google.com/, create a project and enable
   **YouTube Data API v3**.
2. In **Google Auth Platform**, set up the consent screen as **External**, and
   add your own Google account as a **test user**.
3. Create an **OAuth client ID** of type **Desktop app**, download its JSON
   file, rename it to `credentials.json` and put it in this folder.
4. Run `./authenticate_youtube.sh` (Windows: `authenticate_youtube.bat`). A
   browser opens. Sign in with the account that owns the channel. The login is
   saved in `token.json`.

While the app is in **Testing** mode, Google ends the login after 7 days. Run
the same script again to sign in again.

Keep `credentials.json` and `token.json` private. Never commit or share them.

## 4. Prepare your presentations

- Save as `.pptx`, not the old `.ppt`.
- Write the narration for each slide in its **Notes**. Without notes, the
  slide's own text is read out, with a pause after each bullet point. A slide
  with no text at all is read as "Slide N."
- Hidden slides are left out.
- Animations, transitions and embedded videos aren't kept: each slide becomes
  one still image.

## 5. Make videos

Put presentations in `input_ppt/`, then run one of these:

| Command (Windows: the `.bat` file with the same name) | What it does |
|---|---|
| `./run_once.sh` | Makes a video for every presentation in `input_ppt/` |
| `./run_and_upload.sh` | Same, then uploads the videos to YouTube |
| `.ytagent/bin/python ppt_youtube_agent.py --input path/to/file.pptx` | Makes one video from any file, to try it out |

Videos go to `output_videos/<name>/`. Presentations move to
`input_ppt/processed/`, `failed/` or `duplicates/`. Every run is logged in
`logs/agent.log`.

**Uploads are private by default.** Change `youtube_privacy` in `config.json` to
`"unlisted"` or `"public"` once you've checked a few videos. Also check
`made_for_kids` and `contains_synthetic_media`: they are declarations to
YouTube.

## 6. The local server

`./start_agent.sh` (Windows: `start_agent.bat`) starts a server at
`http://127.0.0.1:8000`. Its pages are listed at http://127.0.0.1:8000/docs.

| Request | What it does |
|---|---|
| `GET /health` | Checks the server is running |
| `POST /process-next` | Makes videos for everything in `input_ppt/` |
| `POST /upload-and-process` | Receives one `.pptx` and queues it for a video |
| `GET /jobs/<file name>` | Shows what happened to a file sent to `/upload-and-process` |

```bash
curl -X POST -F "file=@path/to/presentation.pptx" http://127.0.0.1:8000/upload-and-process
```

The server's batches upload to YouTube only if `"auto_upload"` is `true` in
`config.json`. It's `false` by default.

The server has no password. Keep it on `127.0.0.1` and don't expose it to the
internet.

## 7. Run automatically with n8n (optional)

1. Install n8n once (free, needs Node.js 24 or newer): `npm install -g n8n`.
2. Start the server.
3. In another terminal, start n8n with `./start_n8n.sh` (Windows:
   `start_n8n.bat`), then open http://localhost:5678.
4. Create a workflow, choose **⋯ → Import from File** → `n8n_workflow.json`,
   then publish it.

`start_n8n.sh` keeps n8n reachable only from your computer, and lets Safari
log in over plain `http://localhost`.

Every 10 minutes, n8n asks the server to process anything in `input_ppt/`. n8n
must run on the same computer: in n8n Cloud, `127.0.0.1` would mean n8n's own
machine.

## Troubleshooting

- **LibreOffice not found**: install LibreOffice. On Windows, make sure
  `soffice.exe` is in its standard Program Files folder or on the `PATH`.
- **FFmpeg not found**: install FFmpeg and open a new terminal.
- **Text-to-speech error**: check your internet connection. Each slide is tried
  3 times before the video fails.
- **"YouTube login is missing or has expired"**: run `./authenticate_youtube.sh`.
- **Upload quota reached**: YouTube allows about 6 uploads a day on the free
  quota. Failed uploads are tried again by later batches that upload.

More in [docs/DOCUMENTATION.md](docs/DOCUMENTATION.md).

## Official references

- YouTube Data API, uploading: https://developers.google.com/youtube/v3/guides/uploading_a_video
- YouTube API Python quickstart: https://developers.google.com/youtube/v3/quickstart/python
- n8n documentation: https://docs.n8n.io/
- LibreOffice: https://www.libreoffice.org/
- FFmpeg: https://ffmpeg.org/
