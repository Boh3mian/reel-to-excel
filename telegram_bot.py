"""
Telegram front-end for reel_to_excel.py

Share (or paste) an Instagram reel link to your private bot on your phone.
This script, running on your PC, processes it and replies with what it saved.

Needs in .env:
    TELEGRAM_BOT_TOKEN=...   (from @BotFather)
    TELEGRAM_CHAT_ID=...     (your own chat id; the bot tells you what it is)
"""

import os
import sys
import time

import requests

import reel_to_excel as rt  # also loads .env

TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
ALLOWED_CHAT = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
API = f"https://api.telegram.org/bot{TOKEN}"

HELP = (
    "Send me an Instagram reel link (paste it, or use Share > Telegram on the reel) "
    "and I'll add the websites it mentions to your Excel sheet."
)


def tg(method: str, **params):
    r = requests.post(f"{API}/{method}", json=params, timeout=(10, 60))
    if r.status_code in (401, 404):
        sys.exit("Telegram rejected the bot token. Check TELEGRAM_BOT_TOKEN in .env.")
    if r.status_code == 409:
        sys.exit("Another copy of this bot is already running. Close it and start again.")
    r.raise_for_status()
    return r.json()


def send(chat_id, text: str):
    try:
        tg("sendMessage", chat_id=chat_id, text=text[:4000], disable_web_page_preview=True)
    except Exception as e:
        print(f"   (could not send Telegram reply: {e})")


def format_result(res: dict) -> str:
    status = res.get("status")
    if status == "added":
        lines = []
        for i, s in enumerate(res["sites"], 1):
            name = (s.get("site_name") or "?").strip()
            url = (s.get("url") or "no URL found").strip()
            summary = (s.get("summary") or "").strip()
            signup = (s.get("requires_signup") or "Unknown").strip()
            lines.append(f"{i}. {name}: {url}\n   {summary}\n   Sign-up: {signup}")
        return f"✅ Added {len(res['sites'])} site(s):\n\n" + "\n\n".join(lines)
    if status == "duplicate":
        return "ℹ️ That reel is already in your sheet."
    if status == "none":
        return "🤷 No websites found in that reel."
    if status == "locked":
        return (
            f"⚠️ Couldn't save because {rt.EXCEL_FILE.name} is open in Excel. "
            "Close it and send the link again."
        )
    return "❌ " + (res.get("message") or "Something went wrong. Check the PC window.")


def handle(update: dict):
    msg = update.get("message") or {}
    chat_id = str(msg.get("chat", {}).get("id", ""))
    text = msg.get("text") or msg.get("caption") or ""
    if not chat_id:
        return

    if not ALLOWED_CHAT:
        send(
            chat_id,
            f"Hi! Your chat ID is {chat_id}\n\nAdd this line to your .env file, then "
            f"restart the bot:\nTELEGRAM_CHAT_ID={chat_id}",
        )
        print(f"First contact from chat id {chat_id}. Put it in .env as TELEGRAM_CHAT_ID.")
        return

    if chat_id != ALLOWED_CHAT:
        print(f"Ignored a message from an unknown chat ({chat_id}).")
        return

    links = rt.find_links(text)
    if not links:
        send(chat_id, HELP)
        return

    for link in links:
        send(chat_id, "⏳ Working on it... (about a minute)")
        result = rt.process_reel(link)
        send(chat_id, format_result(result))


def main():
    if not TOKEN:
        sys.exit("TELEGRAM_BOT_TOKEN is missing. Add it to the .env file.")
    print("=" * 56)
    print(" Telegram bot running. Leave this window open.")
    print(" Saving to:", rt.EXCEL_FILE)
    if not ALLOWED_CHAT:
        print(" No TELEGRAM_CHAT_ID yet: message the bot once to get it.")
    print(" Press Ctrl+C to stop.")
    print("=" * 56)

    offset = None
    while True:
        try:
            data = tg("getUpdates", offset=offset, timeout=30, allowed_updates=["message"])
        except KeyboardInterrupt:
            break
        except requests.exceptions.RequestException:
            print("Network problem, retrying in 10 seconds...")
            time.sleep(10)
            continue
        try:
            for update in data.get("result", []):
                offset = update["update_id"] + 1
                handle(update)
        except KeyboardInterrupt:
            break
    print("Bot stopped.")


if __name__ == "__main__":
    main()
