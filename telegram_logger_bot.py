#!/usr/bin/env python3
"""
Telegram Timekeeper Bot
- per-user monthly worksheet: "<username> - <Month Year>"
- columns: Date | Time In | Time Out | Total Breaks (min) | Status
- commands: /work, /break, /back, /offwork, /status, /help
"""

import logging
import json
from datetime import datetime, date, time as dtime, timedelta
from typing import List, Dict, Optional

import pytz
import gspread
from google.oauth2.service_account import Credentials

from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes

# ---------------- CONFIG ----------------
BOT_TOKEN = "8366267066:AAHHyaCt7tHKDmy4VM13zfvOG4CrKYr6w2o"  # <- replace this



TZ = pytz.timezone("Asia/Manila")

# business rules
BREAK_ALLOWANCE_SECONDS = 1.5 * 3600  # 1.5 hours in seconds
REQUIRED_NET_SECONDS = 7.5 * 3600  # 7.5 hours in seconds
WORK_WINDOW_START = dtime(11, 30)
WORK_WINDOW_END = dtime(12, 0)
OFF_WINDOW_START = dtime(21, 0)
OFF_WINDOW_END = dtime(21, 30)

# ---------------- logging ----------------
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# ---------------- Google Sheets auth ----------------

SERVICE_ACCOUNT_FILE = "service_account.json"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]
SPREADSHEET_NAME = "EMPLOYEE_TIMELOGS"

CREDS = Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
gc = gspread.authorize(CREDS)


# ---------------- helpers ----------------
def now_manila() -> datetime:
    return datetime.now(TZ)


def fmt_time(dt: datetime) -> str:
    return dt.astimezone(TZ).strftime("%I:%M %p")


def month_title_for(dt: Optional[date] = None) -> str:
    dt = dt or now_manila().date()
    return dt.strftime("%B %Y")  # e.g. "October 2025"


def user_sheet_title(username: str, dt: Optional[date] = None) -> str:
    # sheet per user per month
    base = username.lstrip("@")
    return f"{base} - {month_title_for(dt)}"


def ensure_spreadsheet() -> gspread.Spreadsheet:
    try:
        sh = gc.open(SPREADSHEET_NAME)
    except gspread.SpreadsheetNotFound:
        sh = gc.create(SPREADSHEET_NAME)
        try:
            sh.share(CREDS.service_account_email, perm_type="user", role="writer")
        except Exception:
            pass
    return sh


def ensure_user_worksheet(username: str, dt: Optional[date] = None):
    """
    Create (or get) a worksheet for the user for the month.
    Columns: Date, Time In, Time Out, Total Breaks (min), Status
    """
    sh = ensure_spreadsheet()
    title = user_sheet_title(username, dt)
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows="100", cols="10")
        # header row:
        ws.update("A1:E1", [["Date", "Time In", "Time Out", "Total Breaks (min)", "Status"]])
    return ws


def find_date_row(ws, target_date: date) -> int:
    """
    Return row index for the date (1-based), creating the row if missing.
    Date stored as ISO yyyy-mm-dd in column A.
    """
    col_a = ws.col_values(1)
    iso = target_date.isoformat()
    for idx, val in enumerate(col_a[1:], start=2):  # skip header at index 1
        if val == iso:
            return idx
    # append new row
    ws.append_row([iso, "", "", "", ""])
    # new row index is len(col_a) + 1
    return len(col_a) + 1


# ---------------- Sessions stored in Sessions - <Month> worksheet ----------------
def ensure_sessions_sheet(dt: Optional[date] = None):
    sh = ensure_spreadsheet()
    month = month_title_for(dt)
    title = f"Sessions - {month}"
    try:
        sess_ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        sess_ws = sh.add_worksheet(title=title, rows="2000", cols="6")
        # columns: username | date | start_iso | breaks_json | total_break_seconds | end_iso
        sess_ws.append_row(["username", "date", "start_iso", "breaks_json", "total_break_seconds", "end_iso"])
    return sess_ws


def find_session_row(sess_ws, username: str, target_date: date) -> Optional[int]:
    recs = sess_ws.get_all_records()
    for i, r in enumerate(recs, start=2):
        if r.get("username") == username and r.get("date") == target_date.isoformat():
            return i
    return None


def read_session(sess_ws, username: str, target_date: date) -> Optional[Dict]:
    recs = sess_ws.get_all_records()
    for r in recs:
        if r.get("username") == username and r.get("date") == target_date.isoformat():
            return r
    return None


def upsert_session(sess_ws, username: str, target_date: date,
                   start_iso: Optional[str] = None,
                   breaks_json: Optional[str] = None,
                   total_break_seconds: Optional[float] = None,
                   end_iso: Optional[str] = None):
    idx = find_session_row(sess_ws, username, target_date)
    if idx:
        if start_iso is not None:
            sess_ws.update_cell(idx, 3, start_iso)
        if breaks_json is not None:
            sess_ws.update_cell(idx, 4, breaks_json)
        if total_break_seconds is not None:
            sess_ws.update_cell(idx, 5, str(int(total_break_seconds)))
        if end_iso is not None:
            sess_ws.update_cell(idx, 6, end_iso)
    else:
        sess_ws.append_row([
            username,
            target_date.isoformat(),
            start_iso or "",
            breaks_json or "[]",
            str(int(total_break_seconds or 0)),
            end_iso or ""
        ])


def parse_iso(s: Optional[str]) -> Optional[datetime]:
    if not s:
        return None
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None


def total_break_seconds_from_breaks(breaks: List[Dict]) -> float:
    total = 0.0
    for b in breaks:
        s = b.get("start_iso")
        e = b.get("end_iso")
        if s and e:
            sd = parse_iso(s)
            ed = parse_iso(e)
            if sd and ed:
                total += max(0, (ed - sd).total_seconds())
    return total


def compute_net_seconds(start_iso: str, end_iso: str, total_break_seconds: float) -> float:
    start_dt = parse_iso(start_iso)
    end_dt = parse_iso(end_iso)
    if not start_dt or not end_dt:
        return 0.0
    total = max(0.0, (end_dt - start_dt).total_seconds())
    deducted = min(total_break_seconds, BREAK_ALLOWANCE_SECONDS)
    return max(0.0, total - deducted)


def determine_status_from_session(start_iso: str, end_iso: str, total_break_seconds: float) -> str:
    if not start_iso and not end_iso:
        return "Absent"
    if not start_iso or not end_iso:
        return "Late"
    net = compute_net_seconds(start_iso, end_iso, total_break_seconds)
    if total_break_seconds > BREAK_ALLOWANCE_SECONDS:
        return "Late"
    if net >= REQUIRED_NET_SECONDS:
        return "Completed"
    return "Late"


# ---------------- Telegram username helper ----------------
def username_from_update(update: Update) -> str:
    user = update.effective_user
    if user.username:
        return user.username  # keep the @less username
    # fallback: first_last
    name = (user.first_name or "") + ((" " + user.last_name) if user.last_name else "")
    return name.strip() or str(user.id)


# ---------------- Command handlers ----------------
async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (
        "Commands (casual):\n"
        "/work - start work (accepted anytime; outside 11:30–12:00 marked Late)\n"
        "/break - start a break (can do multiple)\n"
        "/back - end the most recent break\n"
        "/offwork - end work (accepted anytime; outside 21:00–21:30 marked Late)\n"
        "/status - show today's session (timestamps and breaks)\n"
        "/help - this message"
    )
    await update.message.reply_text(text)


async def cmd_work(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uname = username_from_update(update)
    now = now_manila()
    today = now.date()

    sess_ws = ensure_sessions_sheet(today)

    existing = read_session(sess_ws, uname, today)
    if existing and existing.get("start_iso"):
        start_dt = parse_iso(existing.get("start_iso"))
        if start_dt:
            await update.message.reply_text(f"✅ You already started at {fmt_time(start_dt)}.")
            return

    # always record start
    upsert_session(sess_ws, uname, today, start_iso=now.isoformat(), breaks_json=(existing.get("breaks_json") if existing else "[]"), total_break_seconds=(float(existing.get("total_break_seconds") or 0) if existing else 0))

    # message about lateness but session active
    t = now.time()
    if not (WORK_WINDOW_START <= t <= WORK_WINDOW_END):
        await update.message.reply_text(f"⚠️ Work recorded at {fmt_time(now)} — outside 11:30–12:00, will be marked Late unless other rules satisfied.")
    else:
        await update.message.reply_text(f"✅ Work recorded at {fmt_time(now)}. Have a good day!")


async def cmd_break(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uname = username_from_update(update)
    now = now_manila()
    today = now.date()
    sess_ws = ensure_sessions_sheet(today)

    row = read_session(sess_ws, uname, today)
    if not row or not row.get("start_iso"):
        # we require /work first
        await update.message.reply_text("⚠️ Please use /work first before starting a break.")
        return

    # parse breaks
    try:
        breaks = json.loads(row.get("breaks_json") or "[]")
    except Exception:
        breaks = []

    # if last break open, prevent nested
    if breaks and breaks[-1].get("start_iso") and not breaks[-1].get("end_iso"):
        await update.message.reply_text("⚠️ You already have an open break. Use /back to end it.")
        return

    breaks.append({"start_iso": now.isoformat(), "end_iso": ""})
    total_break_seconds = total_break_seconds_from_breaks(breaks)
    upsert_session(sess_ws, uname, today, breaks_json=json.dumps(breaks), total_break_seconds=total_break_seconds)
    await update.message.reply_text(f"☕ Break started at {fmt_time(now)}.")


async def cmd_back(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uname = username_from_update(update)
    now = now_manila()
    today = now.date()
    sess_ws = ensure_sessions_sheet(today)

    row = read_session(sess_ws, uname, today)
    if not row:
        await update.message.reply_text("❌ No session for today. Use /work to start.")
        return

    try:
        breaks = json.loads(row.get("breaks_json") or "[]")
    except Exception:
        breaks = []

    if not breaks or breaks[-1].get("end_iso"):
        await update.message.reply_text("❌ You do not have an active break to end.")
        return

    breaks[-1]["end_iso"] = now.isoformat()
    total_break_seconds = total_break_seconds_from_breaks(breaks)
    upsert_session(sess_ws, uname, today, breaks_json=json.dumps(breaks), total_break_seconds=total_break_seconds)
    mins = int(total_break_seconds // 60)
    await update.message.reply_text(f"✅ Break ended at {fmt_time(now)}. Total break today: {mins} minutes.")


async def cmd_offwork(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uname = username_from_update(update)
    now = now_manila()
    today = now.date()
    logs_ws = ensure_user_worksheet(uname, today)
    sess_ws = ensure_sessions_sheet(today)

    row = read_session(sess_ws, uname, today)
    if not row or not row.get("start_iso"):
        # no start found: record end and mark Late
        upsert_session(sess_ws, uname, today, start_iso="", breaks_json="[]", total_break_seconds=0, end_iso=now.isoformat())
        # write to user's sheet
        r = find_date_row(logs_ws, today)
        logs_ws.update_cell(r, 2, "")  # Time In
        logs_ws.update_cell(r, 3, now.isoformat())
        logs_ws.update_cell(r, 4, "0")
        logs_ws.update_cell(r, 5, "Late")
        await update.message.reply_text("❌ No /work found for today. End recorded and marked Late.")
        return

    # close open break if any
    try:
        breaks = json.loads(row.get("breaks_json") or "[]")
    except Exception:
        breaks = []
    if breaks and breaks[-1].get("start_iso") and not breaks[-1].get("end_iso"):
        breaks[-1]["end_iso"] = now.isoformat()

    total_break_seconds = total_break_seconds_from_breaks(breaks)
    upsert_session(sess_ws, uname, today, breaks_json=json.dumps(breaks), total_break_seconds=total_break_seconds, end_iso=now.isoformat())

    start_iso = row.get("start_iso") or ""
    start_dt = parse_iso(start_iso) if start_iso else None

    # base status from durations
    status = determine_status_from_session(start_iso, now.isoformat(), total_break_seconds)

    # off-window check: if off outside allowed window, mark Late
    t = now.time()
    if not (OFF_WINDOW_START <= t <= OFF_WINDOW_END):
        status = "Late" if status == "Completed" else status

    # write to user worksheet: Date | Time In | Time Out | Total Breaks (min) | Status
    r = find_date_row(logs_ws, today)
    # Time In cell
    logs_ws.update_cell(r, 2, start_iso if start_iso else "")
    # Time Out cell
    logs_ws.update_cell(r, 3, now.isoformat())
    # total breaks in minutes
    logs_ws.update_cell(r, 4, str(int(total_break_seconds // 60)))
    # status
    logs_ws.update_cell(r, 5, status)

    if status == "Completed":
        await update.message.reply_text(f"✅ Work ended at {fmt_time(now)}. Status: Completed. Good job!")
    else:
        await update.message.reply_text(f"⚠️ Work ended at {fmt_time(now)}. Status: {status}.")

    logger.info("User %s ended at %s -> %s (breaks %d min)", uname, fmt_time(now), status, int(total_break_seconds // 60))


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uname = username_from_update(update)
    today = now_manila().date()
    sess_ws = ensure_sessions_sheet(today)
    row = read_session(sess_ws, uname, today)
    if not row:
        await update.message.reply_text("No session found for today.")
        return
    start_iso = row.get("start_iso") or ""
    breaks_json = row.get("breaks_json") or "[]"
    end_iso = row.get("end_iso") or ""
    lines = [f"User: {uname}", f"Date: {today.isoformat()}"]
    lines.append("Time In: " + (fmt_time(parse_iso(start_iso)) if start_iso else "—"))
    if breaks_json and breaks_json != "[]":
        try:
            breaks = json.loads(breaks_json)
        except Exception:
            breaks = []
        br_lines = []
        for b in breaks:
            s = b.get("start_iso")
            e = b.get("end_iso")
            if s and e:
                br_lines.append(f"{fmt_time(parse_iso(s))}–{fmt_time(parse_iso(e))}")
            elif s:
                br_lines.append(f"{fmt_time(parse_iso(s))}–(ongoing)")
        lines.append("Breaks: " + ", ".join(br_lines))
    else:
        lines.append("Breaks: None")
    lines.append("Time Out: " + (fmt_time(parse_iso(end_iso)) if end_iso else "—"))
    await update.message.reply_text("\n".join(lines))


# ---------------- daily sweep to mark Absent for users with no session ----------------
def run_daily_sweep_for_date(dt: Optional[date] = None):
    dt = dt or now_manila().date()
    sess_ws = ensure_sessions_sheet(dt)
    sh = ensure_spreadsheet()
    # collect usernames from sessions sheet
    sess_recs = sess_ws.get_all_records()
    users = set(r.get("username") for r in sess_recs if r.get("username"))
    # ensure each user sheet exists and mark absent if needed
    for uname in users:
        logs_ws = ensure_user_worksheet(uname, dt)
        row = read_session(sess_ws, uname, dt)
        if not row or (not row.get("start_iso") and not row.get("end_iso")):
            # mark absent
            r = find_date_row(logs_ws, dt)
            logs_ws.update_cell(r, 5, "Absent")


def schedule_daily_sweep():
    now = now_manila()
    tomorrow = now.date() + timedelta(days=1)
    next_midnight = datetime.combine(tomorrow, dtime(0, 0, 0)).replace(tzinfo=TZ)
    delay = (next_midnight - now).total_seconds()
    logger.info("Scheduling daily sweep in %d seconds", int(delay))

    def _run():
        try:
            run_daily_sweep_for_date()
        except Exception as e:
            logger.exception("Daily sweep failed: %s", e)
        schedule_daily_sweep()

    import threading
    t = threading.Timer(delay, _run)
    t.daemon = True
    t.start()


# ---------------- App setup ----------------
def main():
    # warm up and create current sheets
    ensure_spreadsheet()
    ensure_sessions_sheet()
    schedule_daily_sweep()

    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler(["help", "start"], cmd_help))
    app.add_handler(CommandHandler("work", cmd_work))
    app.add_handler(CommandHandler("break", cmd_break))
    app.add_handler(CommandHandler("back", cmd_back))
    app.add_handler(CommandHandler("offwork", cmd_offwork))
    app.add_handler(CommandHandler("status", cmd_status))
    logger.info("Bot starting (polling)...")
    app.run_polling()


if __name__ == "__main__":
    main()

