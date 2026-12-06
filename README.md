# Reel to Excel

Turn Instagram reels about "useful websites" into a searchable Excel sheet, for free.

Paste a reel link (or share it to a Telegram bot from your phone) and the tool records, for every site the reel mentions:

| Column | Example |
|---|---|
| Site Name | Notion |
| URL | https://notion.so (clickable, and checked to see if it loads) |
| Summary | One or two sentences on what it does |
| Requires Sign-up | Yes / No / Unknown |
| Reel Link | Where you found it |

Everything runs on your own computer, using free tools and the free tier of the Gemini API.

## How it works

1. **yt-dlp** downloads the reel (video, audio and caption), using your logged-in browser's cookies.
2. **faster-whisper** transcribes the speech locally, with timestamps.
3. The script looks for **trigger phrases** ("go to", "check out", "dot com", "free tool", ...) and grabs a few video frames around those moments, so site names shown only on screen can be read without sending the whole video to the API.
4. **Gemini** reads the caption, transcript and frames and returns the sites as structured data.
5. Each URL is checked, then the rows are appended to `sites.xlsx`.

## Requirements

- Python 3.10 or newer (tested on Windows with Python 3.13)
- A free Gemini API key from [Google AI Studio](https://aistudio.google.com/)
- A browser where you are logged in to Instagram (Chrome, Edge, Firefox, or a Firefox-based browser such as Zen)

No separate ffmpeg install is needed; a copy is installed through `imageio-ffmpeg`.

## Setup

```
git clone https://github.com/Boh3mian/reel-to-excel.git
cd reel-to-excel
python -m pip install -r requirements.txt
```

Copy `.env.example` to `.env` and fill it in:

```
GEMINI_API_KEY=your_key_here
COOKIES_BROWSER=firefox
```

Use `python -m pip` rather than plain `pip` so packages go into the same Python that runs the script.

### Letting yt-dlp use your Instagram login

Set `COOKIES_BROWSER` to the browser where you are logged in to Instagram (`firefox`, `chrome`, `edge`, ...). Notes:

- **Firefox-based browsers (Zen, LibreWolf, ...)**: keep `COOKIES_BROWSER=firefox` and add the profile folder path as `COOKIES_PROFILE`. In the browser, open `about:support` and use "Profile Folder / Open Folder" to find it.
- **Chrome and Edge** on recent Windows versions sometimes fail to share cookies. Use Firefox, or export a `cookies.txt` with a browser extension and set `COOKIES_FILE=path\to\cookies.txt`.
- Close the browser completely if you get a "database is locked" error.

## Usage

```
python reel_to_excel.py
```

Paste a reel link when prompted (you can paste several at once). Rows are appended to `sites.xlsx` next to the script. Close the file in Excel before pasting a link, because Excel locks it while open.

On Windows you can also double-click `run.bat`.

### Optional: Telegram bot

Share reels from your phone to your own private bot while the script runs on your PC.

1. In Telegram, talk to **@BotFather**, send `/newbot`, and copy the token.
2. Add `TELEGRAM_BOT_TOKEN=...` to `.env`.
3. Run `python telegram_bot.py` (or `run_bot.bat`), open your bot and press Start. It replies with your chat ID.
4. Add `TELEGRAM_CHAT_ID=...` to `.env` and restart the bot. It now ignores everyone else.

Your PC must be on with the bot window open. Links sent while it was off are processed when it starts again.

## Configuration

All settings go in `.env`.

| Setting | Default | Purpose |
|---|---|---|
| `GEMINI_API_KEY` | none | Required |
| `GEMINI_MODEL` | `gemini-3.8-flash` | Google retires model names often; change this if you get a 404 |
| `GEMINI_TIMEOUT` | 240 | Seconds to wait for Gemini |
| `WHISPER_MODEL` | `small` | `tiny`, `base`, `small`, `medium`; smaller is faster but less accurate |
| `EXCEL_FILE` | `sites.xlsx` | Output file |
| `COOKIES_BROWSER` / `COOKIES_PROFILE` / `COOKIES_FILE` | none | Instagram login, see above |
| `USE_FRAMES` | 1 | `0` turns frame reading off (audio and caption only) |
| `MAX_FRAMES` | 8 | Max frames sent per reel |
| `FALLBACK_FRAMES` | 3 | Frames sent when no trigger phrase is heard (`0` to disable) |
| `FRAME_WIDTH` | 640 | Frame width in pixels |
| `EXTRA_TRIGGERS` | none | Extra comma-separated trigger phrases |
| `TRIGGER_BEFORE` / `TRIGGER_AFTER` | 1 / 5 | Seconds captured around a trigger phrase |
| `TELEGRAM_BOT_TOKEN` / `TELEGRAM_CHAT_ID` | none | Telegram bot, optional |

## Limitations

- Instagram can block downloads, change its pages, or rate-limit you. If downloads fail, check your login and update yt-dlp: `python -m pip install -U yt-dlp`.
- If a site is neither spoken, written in the caption, nor shown during a trigger moment, it will be missed.
- LLMs can guess a domain wrongly, so check rows flagged "Check" in the URL Check column.
- "Requires Sign-up" says Unknown unless the reel says so.

## Privacy and responsible use

- Your API key, bot token and Instagram cookies stay in `.env` on your machine. `.env`, `cookies.txt` and `sites.xlsx` are excluded by `.gitignore`. Never commit them.
- Reel captions, transcripts and a few frames are sent to Google's Gemini API for analysis.
- This is meant for personal note-taking on content you can already view. Respect Instagram's Terms of Use and creators' rights, and don't use it for bulk scraping. You are responsible for how you use it.

## License

MIT. See `LICENSE`.
