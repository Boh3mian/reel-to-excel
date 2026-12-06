"""
Reel -> Excel
Paste an Instagram reel link and this script:
  1. downloads the reel's audio + caption (yt-dlp)
  2. transcribes the speech (faster-whisper, runs locally, free)
  3. asks Google Gemini (free tier) to extract each website mentioned
  4. checks that each URL loads
  5. appends one row per site to sites.xlsx
"""

import base64
import datetime
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
from pathlib import Path
from urllib.parse import urlparse

# Silence harmless Hugging Face warnings on Windows (must be set before importing)
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
os.environ.setdefault("HF_HUB_DISABLE_TELEMETRY", "1")

import numpy as np
import requests
import yt_dlp
from faster_whisper import WhisperModel
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# --------------------------------------------------------------------------
# Settings (override any of these in the .env file next to this script)
# --------------------------------------------------------------------------
HERE = Path(__file__).resolve().parent


def load_env():
    env_file = HERE / ".env"
    if env_file.exists():
        for line in env_file.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


load_env()

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.8-flash")
WHISPER_MODEL = os.environ.get("WHISPER_MODEL", "small")  # tiny / base / small / medium
EXCEL_FILE = Path(os.environ.get("EXCEL_FILE", HERE / "sites.xlsx"))
COOKIES_BROWSER = os.environ.get("COOKIES_BROWSER", "")  # e.g. firefox, chrome, edge
COOKIES_FILE = os.environ.get("COOKIES_FILE", "")  # path to a cookies.txt export
# Full path to a browser profile folder (needed for Zen and other Firefox forks)
COOKIES_PROFILE = os.environ.get("COOKIES_PROFILE", "")
# Read on-screen text by sending video frames to Gemini (set USE_FRAMES=0 to turn off)
USE_FRAMES = os.environ.get("USE_FRAMES", "1") != "0"
# Frames are only captured around moments where the creator says a trigger phrase.
MAX_FRAMES = int(os.environ.get("MAX_FRAMES", "8"))  # hard cap per reel
FALLBACK_FRAMES = int(os.environ.get("FALLBACK_FRAMES", "3"))  # used if no trigger is heard
TRIGGER_BEFORE = float(os.environ.get("TRIGGER_BEFORE", "1"))  # seconds before the phrase
TRIGGER_AFTER = float(os.environ.get("TRIGGER_AFTER", "5"))  # seconds after the phrase
GEMINI_TIMEOUT = int(os.environ.get("GEMINI_TIMEOUT", "240"))  # seconds to wait for a reply
FRAME_WIDTH = int(os.environ.get("FRAME_WIDTH", "640"))  # smaller = faster upload
FRAME_STEP = float(os.environ.get("FRAME_STEP", "1.5"))  # seconds between frames in a window

DEFAULT_TRIGGERS = [
    "website", "web site", "websites", "site", "sites", "url", "link", "links",
    "dot com", "dot io", "dot ai", "dot app", "dot co", "dot org", "dot net",
    "go to", "head to", "head over to", "check out", "check this out", "visit",
    "log on to", "type in", "search for", "this tool", "this app", "this platform",
    "free tool", "free website", "free app", "sign up", "sign in", "log in", "register",
    "extension", "plugin", "browser", "google", "search", "download",
]
# Add your own in .env as: EXTRA_TRIGGERS=word one, another phrase, third
EXTRA_TRIGGERS = [
    t.strip().lower() for t in os.environ.get("EXTRA_TRIGGERS", "").split(",") if t.strip()
]
TRIGGERS = DEFAULT_TRIGGERS + EXTRA_TRIGGERS
# Spoken or written web addresses such as "notion dot com" or "canva.com"
DOMAIN_RE = re.compile(
    r"\b[\w-]+\s*(?:dot|\.)\s*(?:com|io|ai|app|co|net|org|dev|so|me|xyz|tools|page)\b",
    re.I,
)

HEADERS = [
    "Date Added",
    "Site Name",
    "URL",
    "Summary",
    "Requires Sign-up",
    "URL Check",
    "Reel Link",
]

_whisper = None


# --------------------------------------------------------------------------
# Step 1: download the reel's audio and caption
# --------------------------------------------------------------------------
def clean_reel_url(url: str) -> str:
    """Strip tracking parameters so the same reel always has the same link."""
    return url.split("?")[0].rstrip("/") + "/"


def _ydl_options(tmp_dir: str, want_video: bool):
    opts = {
        "outtmpl": str(Path(tmp_dir) / "reel.%(ext)s"),
        "quiet": True,
        "no_warnings": True,
        "noplaylist": True,
    }
    if want_video:
        import imageio_ffmpeg

        opts["format"] = "bv*[height<=720]+ba/b[height<=720]/b"
        opts["ffmpeg_location"] = imageio_ffmpeg.get_ffmpeg_exe()
        opts["merge_output_format"] = "mp4"
    else:
        opts["format"] = "bestaudio/best"
    if COOKIES_FILE:
        opts["cookiefile"] = COOKIES_FILE
    elif COOKIES_BROWSER:
        if COOKIES_PROFILE:
            opts["cookiesfrombrowser"] = (COOKIES_BROWSER, COOKIES_PROFILE)
        else:
            opts["cookiesfrombrowser"] = (COOKIES_BROWSER,)
    return opts


def download_reel(url: str, tmp_dir: str):
    """Returns (media_path, caption, uploader, duration, has_video)."""
    has_video = USE_FRAMES
    try:
        with yt_dlp.YoutubeDL(_ydl_options(tmp_dir, USE_FRAMES)) as ydl:
            info = ydl.extract_info(url, download=True)
    except Exception as first_error:
        if not USE_FRAMES:
            raise
        print("   Video download failed, falling back to audio only (no on-screen text).")
        for f in Path(tmp_dir).glob("reel.*"):
            f.unlink(missing_ok=True)
        has_video = False
        with yt_dlp.YoutubeDL(_ydl_options(tmp_dir, False)) as ydl:
            info = ydl.extract_info(url, download=True)

    files = [f for f in Path(tmp_dir).glob("reel.*") if f.suffix != ".part"]
    if not files:
        raise RuntimeError("Download finished but no media file was found.")
    caption = info.get("description") or info.get("title") or ""
    uploader = info.get("uploader") or info.get("channel") or ""
    return str(files[0]), caption, uploader, info.get("duration"), has_video


# --------------------------------------------------------------------------
# Step 2: transcribe audio
# --------------------------------------------------------------------------
def decode_audio(media_path: str):
    """Convert any media file to 16 kHz mono float samples using a bundled ffmpeg."""
    import imageio_ffmpeg

    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    cmd = [
        ffmpeg, "-nostdin", "-loglevel", "error",
        "-i", media_path,
        "-vn", "-ac", "1", "-ar", "16000", "-f", "s16le", "-",
    ]
    proc = subprocess.run(cmd, capture_output=True)
    if not proc.stdout:
        err = proc.stderr.decode(errors="ignore")
        if proc.returncode == 0 or "does not contain any stream" in err:
            return np.zeros(0, dtype=np.float32)  # reel has no audio track
        raise RuntimeError("ffmpeg could not read the audio: " + proc.stderr.decode(errors="ignore")[:200])
    return np.frombuffer(proc.stdout, dtype=np.int16).astype(np.float32) / 32768.0


def transcribe(media_path: str):
    """Returns (full_text, segments) where segments = [(start, end, text), ...]."""
    global _whisper
    if _whisper is None:
        print("   Loading speech model (first run downloads it, be patient)...")
        _whisper = WhisperModel(WHISPER_MODEL, device="cpu", compute_type="int8")
    print("   Transcribing...")
    audio = decode_audio(media_path)
    if audio.size == 0:
        return "", []
    raw_segments, _info = _whisper.transcribe(audio, vad_filter=True)
    segments = [(seg.start, seg.end, seg.text.strip()) for seg in raw_segments]
    text = " ".join(t for _s, _e, t in segments).strip()
    return text, segments


# --------------------------------------------------------------------------
# Choosing WHICH moments to capture
# --------------------------------------------------------------------------
def find_trigger_windows(segments, duration):
    """Time windows around the moments a trigger phrase is spoken."""
    windows = []
    hits = []
    for start, end, text in segments:
        low = text.lower()
        matched = [t for t in TRIGGERS if re.search(r"\b" + re.escape(t) + r"\b", low)]
        if DOMAIN_RE.search(low):
            matched.append("web address")
        if matched:
            hits.append((start, matched[0]))
            windows.append([max(0.0, start - TRIGGER_BEFORE), end + TRIGGER_AFTER])

    windows.sort()
    merged = []
    for w in windows:
        if merged and w[0] <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], w[1])
        else:
            merged.append(w)
    if duration:
        merged = [[a, min(b, duration)] for a, b in merged if a < duration]
    return merged, hits


def pick_timestamps(windows, duration):
    """Turn windows into a capped list of frame times (seconds)."""
    times = []
    for a, b in windows:
        t = a
        while t <= b:
            times.append(round(t, 2))
            t += FRAME_STEP
    if len(times) > MAX_FRAMES:  # keep evenly spread ones
        step = (len(times) - 1) / (MAX_FRAMES - 1) if MAX_FRAMES > 1 else 0
        times = [times[round(i * step)] for i in range(MAX_FRAMES)]
    if not times and FALLBACK_FRAMES > 0 and duration:
        n = FALLBACK_FRAMES
        times = [round(duration * (i + 0.5) / n, 2) for i in range(n)]
    return times


def extract_frames(media_path: str, tmp_dir: str, timestamps):
    """Grab one frame at each timestamp as a base64 JPEG."""
    import imageio_ffmpeg

    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    frames = []
    for i, t in enumerate(timestamps):
        out = Path(tmp_dir) / f"frame_{i:03d}.jpg"
        cmd = [
            ffmpeg, "-nostdin", "-loglevel", "error",
            "-ss", f"{t:.2f}", "-i", media_path,
            "-frames:v", "1", "-vf", f"scale={FRAME_WIDTH}:-2", "-q:v", "5", str(out),
        ]
        subprocess.run(cmd, capture_output=True)
        if out.exists():
            frames.append(base64.b64encode(out.read_bytes()).decode())
    return frames


# --------------------------------------------------------------------------
# Step 3: extract structured data with Gemini
# --------------------------------------------------------------------------
PROMPT = """You are helping someone catalogue useful websites and web tools that are \
recommended in short Instagram reels.

Below are the reel's caption and a speech transcript (the transcript may contain \
mis-heard words, especially domain names; use the caption to correct them when possible).

Extract EVERY website, web app or online tool the reel recommends. Ignore Instagram itself \
and the creator's own social accounts unless the reel is promoting a site.

Return ONLY a JSON array. Each element must have exactly these keys:
- "site_name": the name of the site/tool
- "url": the site's URL. Use a URL given in the caption/transcript. If none is given but you are \
highly confident of the official domain, provide it. Otherwise use "".
- "summary": 1-2 plain sentences on what it does and why it is useful
- "requires_signup": "Yes", "No", or "Unknown" (use "Unknown" unless the reel says or clearly implies it)

If the reel mentions no websites, return [].

{frame_note}
Creator: {uploader}

CAPTION:
{caption}

TRANSCRIPT:
{transcript}
"""


def extract_sites(caption: str, transcript: str, uploader: str, frames=None):
    frames = frames or []
    if not GEMINI_API_KEY:
        raise RuntimeError("GEMINI_API_KEY is missing. Put it in the .env file.")

    endpoint = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"{GEMINI_MODEL}:generateContent"
    )
    frame_note = (
        f"{len(frames)} images are attached: video frames in time order, taken around the "
        "moments where the creator talks about a website or tool. "
        "Read all on-screen text in them (site names, URLs, logos, browser address bars, "
        "captions) and combine that with the caption and transcript. On-screen text is "
        "often the most reliable source for the exact name and URL."
        if frames
        else ""
    )
    parts = [
        {
            "text": PROMPT.format(
                uploader=uploader or "unknown",
                caption=caption or "(none)",
                transcript=transcript or "(no speech detected)",
                frame_note=frame_note,
            )
        }
    ]
    for b64 in frames:
        parts.append({"inline_data": {"mime_type": "image/jpeg", "data": b64}})
    body = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "temperature": 0.2,
            "responseMimeType": "application/json",
        },
    }

    last_error = None
    for attempt in range(4):
        try:
            resp = requests.post(
                endpoint,
                params={"key": GEMINI_API_KEY},
                json=body,
                timeout=(15, GEMINI_TIMEOUT),
            )
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            wait = 5 * (attempt + 1)
            print(f"   No reply from Gemini in time, retrying in {wait}s... ({attempt + 1}/4)")
            time.sleep(wait)
            last_error = str(e)
            continue
        if resp.status_code in (429, 500, 503):
            wait = 5 * (attempt + 1)
            print(f"   Gemini busy ({resp.status_code}), retrying in {wait}s...")
            time.sleep(wait)
            last_error = resp.text
            continue
        if resp.status_code != 200:
            raise RuntimeError(f"Gemini error {resp.status_code}: {resp.text[:300]}")

        data = resp.json()
        try:
            text = data["candidates"][0]["content"]["parts"][0]["text"]
        except (KeyError, IndexError):
            raise RuntimeError(f"Unexpected Gemini response: {str(data)[:300]}")

        text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
        parsed = json.loads(text)
        if isinstance(parsed, dict):
            parsed = [parsed]
        return parsed

    raise RuntimeError(f"Gemini kept failing: {str(last_error)[:300]}")


# --------------------------------------------------------------------------
# Step 4: check URLs
# --------------------------------------------------------------------------
def normalise_url(url: str) -> str:
    url = (url or "").strip()
    if not url:
        return ""
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    return url


def check_url(url: str) -> str:
    if not url:
        return "No URL found"
    try:
        host = urlparse(url).netloc
        if "." not in host:
            return "Check: invalid URL"
        r = requests.get(
            url,
            timeout=10,
            allow_redirects=True,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
            stream=True,
        )
        r.close()
        if r.status_code < 400:
            return "OK"
        if r.status_code in (401, 403, 429, 999):
            return "Probably OK (blocks bots)"
        return f"Check: HTTP {r.status_code}"
    except requests.RequestException:
        return "Check: could not reach"


# --------------------------------------------------------------------------
# Step 5: write to Excel
# --------------------------------------------------------------------------
def open_workbook():
    if EXCEL_FILE.exists():
        wb = load_workbook(EXCEL_FILE)
        return wb, wb.active
    wb = Workbook()
    ws = wb.active
    ws.title = "Sites"
    ws.append(HEADERS)
    header_fill = PatternFill("solid", start_color="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")
    for col, width in zip("ABCDEFG", (18, 26, 34, 70, 16, 24, 40)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    return wb, ws


def already_saved(ws, reel_link: str) -> bool:
    col = HEADERS.index("Reel Link") + 1
    for row in ws.iter_rows(min_row=2, min_col=col, max_col=col, values_only=True):
        if row[0] == reel_link:
            return True
    return False


def save_rows(reel_link: str, sites: list) -> int:
    wb, ws = open_workbook()
    if already_saved(ws, reel_link):
        print("   This reel is already in the spreadsheet, skipping.")
        return -1

    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    added = 0
    for s in sites:
        name = (s.get("site_name") or "").strip()
        if not name:
            continue
        url = normalise_url(s.get("url", ""))
        print(f"   Checking {name} ...")
        status = check_url(url)
        ws.append(
            [
                now,
                name,
                url,
                (s.get("summary") or "").strip(),
                (s.get("requires_signup") or "Unknown").strip(),
                status,
                reel_link,
            ]
        )
        row = ws.max_row
        if url:
            ws.cell(row=row, column=3).hyperlink = url
            ws.cell(row=row, column=3).font = Font(color="0563C1", underline="single")
        ws.cell(row=row, column=4).alignment = Alignment(wrap_text=True, vertical="top")
        if status.startswith("Check"):
            ws.cell(row=row, column=6).fill = PatternFill("solid", start_color="FFF2CC")
        added += 1

    try:
        wb.save(EXCEL_FILE)
    except PermissionError:
        print(
            f"\n   !! Could not save. Close '{EXCEL_FILE.name}' in Excel and paste the "
            "link again."
        )
        raise
    return added


# --------------------------------------------------------------------------
# Main flow
# --------------------------------------------------------------------------
def process_reel(raw_url: str) -> dict:
    """Returns {"status": added|duplicate|none|locked|error, "sites": [...], "message": str}."""
    reel_link = clean_reel_url(raw_url)
    print(f"\n-> {reel_link}")
    tmp_dir = tempfile.mkdtemp(prefix="reel_")
    try:
        print("   Downloading...")
        media, caption, uploader, duration, has_video = download_reel(raw_url, tmp_dir)
        transcript, segments = transcribe(media)
        if not duration and segments:
            duration = segments[-1][1] + TRIGGER_AFTER
        frames = []
        if has_video:
            windows, hits = find_trigger_windows(segments, duration)
            if hits:
                spots = ", ".join(f"{t:.0f}s ('{w}')" for t, w in hits[:6])
                print(f"   Trigger phrases heard at: {spots}")
            elif FALLBACK_FRAMES > 0:
                print("   No trigger phrase heard; sampling a few frames anyway.")
            times = pick_timestamps(windows, duration)
            if times:
                print(f"   Capturing {len(times)} frame(s) to read on-screen text...")
                frames = extract_frames(media, tmp_dir, times)
        print(f"   Extracting site details ({len(frames)} frames sent)...")
        sites = extract_sites(caption, transcript, uploader, frames)
        if not sites:
            print("   No websites found in this reel.")
            print(f"   Caption heard/read ({len(caption)} chars): {caption[:200]!r}")
            print(f"   Transcript ({len(transcript)} chars): {transcript[:300]!r}")
            if not frames:
                print("   (No frames were analysed, so on-screen text could not be read.)")
            return {"status": "none", "sites": [], "message": ""}
        added = save_rows(reel_link, sites)
        if added == -1:
            return {"status": "duplicate", "sites": [], "message": ""}
        if added == 0:
            return {"status": "none", "sites": [], "message": ""}
        names = ", ".join(s.get("site_name", "?") for s in sites)
        print(f"   Added {added} row(s): {names}")
        return {"status": "added", "sites": sites, "message": ""}
    except PermissionError:
        return {"status": "locked", "sites": [], "message": ""}
    except yt_dlp.utils.DownloadError as e:
        print(f"   Download failed: {str(e)[:250]}")
        print("   Tip: check COOKIES_BROWSER / COOKIES_PROFILE in .env and that you are logged in to Instagram.")
        return {"status": "error", "sites": [],
                "message": "Download failed. Instagram may be blocking it; check that you are still logged in on the PC's browser."}
    except Exception as e:
        print(f"   Error: {e}")
        print("   --- details (send me this if the problem persists) ---")
        print("   " + traceback.format_exc().replace("\n", "\n   "))
        return {"status": "error", "sites": [], "message": str(e)[:200]}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def find_links(text: str):
    return re.findall(r"https?://(?:www\.)?instagram\.com/\S+", text)


def main():
    print("=" * 56)
    print(" Reel -> Excel   (saving to: %s)" % EXCEL_FILE)
    print(" Paste one or more Instagram links. Type q to quit.")
    print("=" * 56)

    # Links passed on the command line are processed first
    for link in find_links(" ".join(sys.argv[1:])):
        process_reel(link)

    while True:
        try:
            text = input("\nPaste reel link: ").strip()
        except (EOFError, KeyboardInterrupt):
            break
        if text.lower() in ("q", "quit", "exit"):
            break
        links = find_links(text)
        if not links:
            print("   That doesn't look like an Instagram link.")
            continue
        for link in links:
            process_reel(link)

    print("Done.")


if __name__ == "__main__":
    main()
