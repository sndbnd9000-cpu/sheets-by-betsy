#!/usr/bin/env python3
"""Betsy Telegram bot — polls for commands and delegates to betsy_builder.py."""

import json
import os
import shlex
import subprocess
import sys
import threading
import time
from pathlib import Path

import requests

# Allow importing from the same directory (betsy_builder)
sys.path.insert(0, str(Path.home() / "betsy_tools"))
from betsy_builder import build_bundle
from betsy_etsy import post_product, ETSY_API_KEY

# ---------------------------------------------------------------------------
# Environment setup
# ---------------------------------------------------------------------------

ENV_PATH = Path.home() / ".env"


def load_dotenv(path: Path) -> None:
    if not path.exists():
        return
    with open(path) as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, value = line.partition("=")
            value = value.strip().strip('"').strip("'")
            os.environ.setdefault(key.strip(), value)


load_dotenv(ENV_PATH)

TOKEN = os.environ["BETSY_TELEGRAM_TOKEN"]
CHAT_ID = str(os.environ["BETSY_CHAT_ID"])
API_BASE = f"https://api.telegram.org/bot{TOKEN}"
OUTPUT_DIR = Path.home() / "betsy_data" / "output"
BUILDER_SCRIPT = Path.home() / "betsy_tools" / "betsy_builder.py"
POLL_TIMEOUT = 30  # long-poll seconds
PREFIX = "betsy:"

# ---------------------------------------------------------------------------
# Telegram helpers
# ---------------------------------------------------------------------------


def send_chat_action(action: str = "typing", chat_id: str = CHAT_ID) -> None:
    """Send a chat action (e.g. 'typing') to show activity in Telegram."""
    try:
        requests.post(
            f"{API_BASE}/sendChatAction",
            json={"chat_id": chat_id, "action": action},
            timeout=5,
        )
    except Exception:
        pass


def send_message(text: str, chat_id: str = CHAT_ID) -> None:
    """Send text, splitting on newlines to stay within the 4000-char limit."""
    chunks = _chunk(text, 4000)
    for chunk in chunks:
        requests.post(
            f"{API_BASE}/sendMessage",
            json={"chat_id": chat_id, "text": chunk},
            timeout=15,
        )


def _chunk(text: str, limit: int) -> list[str]:
    """Split text into chunks of at most `limit` chars, breaking on newlines."""
    if len(text) <= limit:
        return [text]
    chunks: list[str] = []
    lines = text.splitlines(keepends=True)
    current: list[str] = []
    size = 0
    for line in lines:
        if size + len(line) > limit and current:
            chunks.append("".join(current))
            current = []
            size = 0
        # If a single line exceeds the limit, hard-split it
        while len(line) > limit:
            chunks.append(line[:limit])
            line = line[limit:]
        current.append(line)
        size += len(line)
    if current:
        chunks.append("".join(current))
    return chunks


def send_document(file_path: Path, caption: str = "", chat_id: str = CHAT_ID) -> None:
    """Upload a local file to Telegram as a document."""
    print(f"[DEBUG send_document] Attempting to send: {file_path} (exists={file_path.exists()})")
    try:
        with open(file_path, "rb") as fh:
            resp = requests.post(
                f"{API_BASE}/sendDocument",
                data={"chat_id": chat_id, "caption": caption},
                files={"document": (file_path.name, fh)},
                timeout=60,
            )
        print(f"[DEBUG send_document] Telegram API response: status={resp.status_code} body={resp.text}")
    except Exception as exc:
        print(f"[DEBUG send_document] Exception: {exc}")
        send_message(f"Could not send file {file_path.name}: {exc}")


def get_updates(offset: int) -> list[dict]:
    try:
        resp = requests.get(
            f"{API_BASE}/getUpdates",
            params={"offset": offset, "timeout": POLL_TIMEOUT},
            timeout=POLL_TIMEOUT + 5,
        )
        data = resp.json()
        if data.get("ok"):
            return data["result"]
    except Exception as exc:
        print(f"[poll error] {exc}")
    return []


# ---------------------------------------------------------------------------
# Command handlers
# ---------------------------------------------------------------------------


def cmd_build(niche: str) -> None:
    send_chat_action("typing")
    send_message(f"Building listing for niche: {niche} ...")

    done_event = threading.Event()

    def typing_loop():
        while not done_event.wait(timeout=3):
            send_chat_action("typing")

    threading.Thread(target=typing_loop, daemon=True).start()

    def run():
        time.sleep(3)
        try:
            build_start = time.time()
            result = subprocess.run(
                ["python3", str(BUILDER_SCRIPT), niche],
                capture_output=True,
                text=True,
            )
            output = result.stdout.strip()

            # Send the listing text (.txt) produced after build_start
            txt_files = sorted(
                (p for p in OUTPUT_DIR.glob("*.txt") if p.stat().st_mtime >= build_start),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            if txt_files:
                content = txt_files[0].read_text()
                send_message(f"Listing ({txt_files[0].name}):\n\n{content}")
            elif output:
                send_message(f"Builder output:\n\n{output}")
            else:
                err = result.stderr.strip()
                send_message(f"Build finished with no output.\n{err}" if err else "Build finished.")

            # Send the .xlsx spreadsheet produced after build_start
            all_xlsx = list(OUTPUT_DIR.glob("*.xlsx"))
            print(f"[DEBUG build] All .xlsx in OUTPUT_DIR: {[str(p) for p in all_xlsx]}")
            xlsx_files = sorted(
                (p for p in all_xlsx if p.stat().st_mtime >= build_start),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            print(f"[DEBUG build] build_start={build_start}, .xlsx files after build_start: {[str(p) for p in xlsx_files]}")
            if xlsx_files:
                print(f"[DEBUG build] Sending xlsx: {xlsx_files[0]}")
                send_document(xlsx_files[0], caption=f"Spreadsheet: {xlsx_files[0].name}")
            else:
                send_message("No .xlsx file was produced by the builder.")
        except Exception as exc:
            send_message(f"Build error: {exc}")
        finally:
            done_event.set()

    threading.Thread(target=run, daemon=True).start()


def cmd_bundle(arg: str) -> None:
    """Handle: betsy: bundle "Bundle Name" niche1 niche2 ..."""
    try:
        parts = shlex.split(arg)
    except ValueError as exc:
        send_message(f"Could not parse bundle command: {exc}\nUsage: betsy: bundle \"Bundle Name\" niche1 niche2 ...")
        return

    if len(parts) < 2:
        send_message("Usage: betsy: bundle \"Bundle Name\" niche1 niche2 ...\nExample: betsy: bundle \"Budget Bundle\" budget biweekly savings")
        return

    bundle_name = parts[0]
    niche_list  = parts[1:]

    send_chat_action("typing")
    send_message(f"Building bundle \"{bundle_name}\" with niches: {', '.join(niche_list)} ...")

    done_event = threading.Event()

    def typing_loop():
        while not done_event.wait(timeout=3):
            send_chat_action("typing")

    threading.Thread(target=typing_loop, daemon=True).start()

    def run():
        try:
            result = build_bundle(bundle_name, niche_list)
            xlsx_name = Path(result["xlsx_path"]).name
            txt_path  = Path(result["listing_path"])
            listing_content = txt_path.read_text()

            summary = (
                f"Bundle built!\n"
                f"File: {xlsx_name}\n"
                f"Niches: {', '.join(result['niches'])}\n"
                f"Individual total: ${result['individual_total']}.00\n"
                f"Bundle price: ${result['bundle_price']}.00\n\n"
                f"Listing copy ({txt_path.name}):\n\n{listing_content}"
            )
            send_message(summary)
        except Exception as exc:
            send_message(f"Bundle error: {exc}")
        finally:
            done_event.set()

    threading.Thread(target=run, daemon=True).start()


def cmd_status() -> None:
    json_files = sorted(
        OUTPUT_DIR.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True
    )
    if not json_files:
        send_message("No JSON results found in output directory.")
        return
    latest = json_files[0]
    try:
        content = json.loads(latest.read_text())
        pretty = json.dumps(content, indent=2)
        send_message(f"Latest result ({latest.name}):\n\n{pretty}")
    except Exception as exc:
        send_message(f"Could not read {latest.name}: {exc}")


def cmd_list() -> None:
    if not OUTPUT_DIR.exists():
        send_message("Output directory does not exist.")
        return
    files = sorted(OUTPUT_DIR.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True)[:10]
    if not files:
        send_message("No files in output directory.")
        return
    lines = [f"{i+1}. {p.name}" for i, p in enumerate(files)]
    send_message("Last 10 output files:\n" + "\n".join(lines))


def cmd_post(niche: str) -> None:
    """Handle: betsy: post <niche> — build + publish to Etsy."""
    if not ETSY_API_KEY:
        send_message("Etsy API key not yet active — check back soon")
        return

    send_chat_action("typing")
    send_message(f"Posting {niche} to Etsy ...")

    done_event = threading.Event()

    def typing_loop():
        while not done_event.wait(timeout=3):
            send_chat_action("typing")

    threading.Thread(target=typing_loop, daemon=True).start()

    def run():
        try:
            listing_url = post_product(niche)
            send_message(f"Live on Etsy!\n{listing_url}")
        except Exception as exc:
            send_message(f"Etsy post error: {exc}")
        finally:
            done_event.set()

    threading.Thread(target=run, daemon=True).start()


def cmd_help() -> None:
    send_message(
        "Betsy commands:\n"
        "  betsy: build <niche>                      — build a listing for a niche\n"
        "  betsy: bundle \"Name\" niche1 niche2 ...  — build a multi-niche bundle\n"
        "    e.g. betsy: bundle \"Budget Bundle\" budget biweekly savings\n"
        "  betsy: post <niche>                       — build + publish live to Etsy\n"
        "  betsy: status                              — show last JSON result\n"
        "  betsy: list                                — list last 10 output files\n"
        "  betsy: help                                — show this message\n"
        "\nValid niches: budget, biweekly, wedding, business, debt, savings"
    )


# ---------------------------------------------------------------------------
# Dispatch
# ---------------------------------------------------------------------------


def handle_message(msg: dict) -> None:
    chat_id = str(msg.get("chat", {}).get("id", ""))
    if chat_id != CHAT_ID:
        return  # silently ignore unauthorized chats

    text: str = msg.get("text", "").strip()
    if not text.startswith(PREFIX):
        if "betsy" in text.lower():
            send_message("Hi! I'm Betsy 🛍️ Type betsy: help to see what I can do.")
        return

    body = text[len(PREFIX):].strip()
    parts = body.split(None, 1)
    command = parts[0].lower() if parts else ""
    arg = parts[1].strip() if len(parts) > 1 else ""

    if command == "build":
        if not arg:
            send_message("Usage: betsy: build <niche>")
        else:
            cmd_build(arg)
    elif command == "bundle":
        if not arg:
            send_message("Usage: betsy: bundle \"Bundle Name\" niche1 niche2 ...")
        else:
            cmd_bundle(arg)
    elif command == "post":
        if not arg:
            send_message("Usage: betsy: post <niche>")
        else:
            cmd_post(arg)
    elif command == "status":
        cmd_status()
    elif command == "list":
        cmd_list()
    elif command == "help":
        cmd_help()
    else:
        send_message(f"Unknown command: {command}. Try: betsy: help")


# ---------------------------------------------------------------------------
# Main loop
# ---------------------------------------------------------------------------


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"Betsy bot started. Listening on chat {CHAT_ID} ...")
    send_message("Betsy bot online. Type betsy: help for commands.")

    offset = 0
    while True:
        updates = get_updates(offset)
        for update in updates:
            offset = update["update_id"] + 1
            if "message" in update:
                try:
                    handle_message(update["message"])
                except Exception as exc:
                    print(f"[handler error] {exc}")
        time.sleep(0.1)


if __name__ == "__main__":
    main()
