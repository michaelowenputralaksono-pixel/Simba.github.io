#!/usr/bin/env python3
"""
WEBSITE ALAT SORTIR BARANG
ESP32 --(HTTP POST)--> Flask API --> SQLite --> Dashboard live + Download Excel per shift

Jalankan:   python app.py
Dashboard:  http://localhost:5000        (dari HP/laptop lain: http://IP-SERVER:5000)
"""
import io
import os
import sqlite3
import time
from datetime import datetime, timedelta, timezone

from flask import Flask, abort, g, jsonify, render_template, request, send_file

from excel_report import NAMA_BARANG, build_workbook

# ===================== KONFIGURASI =====================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("DB_PATH", os.path.join(BASE_DIR, "sortir.db"))
API_KEY = os.environ.get("API_KEY", "sortir123")        # SAMA dengan di kode ESP32
PORT = int(os.environ.get("PORT", 5000))
WIB = timezone(timedelta(hours=7))
SHIFT_START = {1: 7, 2: 15, 3: 23}                      # jam mulai tiap shift
# =======================================================

app = Flask(__name__)


# ---------------------- Database ----------------------
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    con = sqlite3.connect(DB_PATH)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("""CREATE TABLE IF NOT EXISTS logs (
                       id    INTEGER PRIMARY KEY AUTOINCREMENT,
                       ts    INTEGER NOT NULL,      -- epoch detik (UTC)
                       shift INTEGER NOT NULL)""")
    con.execute("CREATE INDEX IF NOT EXISTS idx_logs_ts ON logs(ts)")
    con.commit()
    con.close()


# ---------------------- Logika shift ----------------------
def now_wib():
    return datetime.now(WIB).replace(tzinfo=None)


def to_epoch(dt):
    return int(dt.replace(tzinfo=WIB).timestamp())


def from_epoch(ts):
    return datetime.fromtimestamp(ts, WIB).replace(tzinfo=None)


def shift_of(dt):
    if 7 <= dt.hour < 15:
        return 1
    if 15 <= dt.hour < 23:
        return 2
    return 3


def window_of(dt):
    """(nomor_shift, mulai, selesai) dari shift yang memuat waktu dt (naive WIB)."""
    s = shift_of(dt)
    day = dt.date() - timedelta(days=1) if (s == 3 and dt.hour < 7) else dt.date()
    start = datetime(day.year, day.month, day.day, SHIFT_START[s])
    return s, start, start + timedelta(hours=8)


def window_from(date_str, shift):
    d = datetime.strptime(date_str, "%Y-%m-%d")
    start = d.replace(hour=SHIFT_START[shift])
    return start, start + timedelta(hours=8)


def fetch_times(start, end):
    cur = get_db().execute(
        "SELECT ts FROM logs WHERE ts >= ? AND ts < ? ORDER BY ts",
        (to_epoch(start), to_epoch(end)))
    return [from_epoch(r["ts"]) for r in cur.fetchall()]


# ---------------------- API untuk ESP32 ----------------------
@app.post("/api/hitung")
def api_hitung():
    """ESP32 memanggil ini setiap ada 1 barang. Body JSON opsional: {"ts": epoch}."""
    if request.headers.get("X-API-Key") != API_KEY:
        return jsonify(ok=False, error="API key salah"), 401
    data = request.get_json(silent=True) or {}
    try:
        ts = int(data.get("ts", 0))
    except (TypeError, ValueError):
        ts = 0
    # jam ESP32 belum sinkron / tidak dikirim -> pakai jam server
    if ts < 1_600_000_000 or ts > time.time() + 3600:
        ts = int(time.time())
    shift = shift_of(from_epoch(ts))
    db = get_db()
    db.execute("INSERT INTO logs (ts, shift) VALUES (?, ?)", (ts, shift))
    db.commit()
    return jsonify(ok=True, shift=shift), 201


# ---------------------- API untuk dashboard ----------------------
@app.get("/api/status")
def api_status():
    now = now_wib()
    s, start, end = window_of(now)
    times = fetch_times(start, end)

    hourly = [0] * 8
    for t in times:
        hourly[min(int((t - start).total_seconds() // 3600), 7)] += 1
    labels = [(start + timedelta(hours=h)).strftime("%H:%M") for h in range(8)]

    elapsed = max((now - start).total_seconds() / 3600, 0)
    rate = len(times) / elapsed if elapsed >= 0.05 else 0
    last_seen = int((now - times[-1]).total_seconds()) if times else None

    return jsonify(
        nama_barang=NAMA_BARANG,
        shift=s,
        start=start.strftime("%d %b %Y %H:%M"),
        end=end.strftime("%H:%M"),
        now=now.strftime("%H:%M:%S"),
        total=len(times),
        rate=round(rate, 1),
        hourly=[{"label": l, "count": c} for l, c in zip(labels, hourly)],
        current_hour=min(int(elapsed), 7),
        last_seen_sec=last_seen,
        recent=[t.strftime("%H:%M:%S") for t in times[-10:][::-1]],
        progress=round(min(elapsed / 8, 1) * 100),
    )


@app.get("/api/reports")
def api_reports():
    days = min(int(request.args.get("days", 7)), 60)
    now = now_wib()
    cur_s, cur_start, _ = window_of(now)
    out = []
    for d in range(days):
        day = (now - timedelta(days=d)).date()
        for s in (3, 2, 1):
            start = datetime(day.year, day.month, day.day, SHIFT_START[s])
            if start > now:
                continue
            end = start + timedelta(hours=8)
            n = get_db().execute(
                "SELECT COUNT(*) c FROM logs WHERE ts >= ? AND ts < ?",
                (to_epoch(start), to_epoch(end))).fetchone()["c"]
            running = (start == cur_start)
            if n == 0 and not running:
                continue
            out.append(dict(
                date=start.strftime("%Y-%m-%d"),
                date_label=start.strftime("%a, %d %b %Y"),
                shift=s,
                jam=f"{start:%H:%M} - {end:%H:%M}",
                total=n,
                running=running,
                url=f"/download/{start:%Y-%m-%d}/{s}",
            ))
    return jsonify(out)


# ---------------------- Download Excel ----------------------
@app.get("/download/<date_str>/<int:shift>")
def download(date_str, shift):
    if shift not in SHIFT_START:
        abort(404)
    try:
        start, end = window_from(date_str, shift)
    except ValueError:
        abort(400)
    if start > now_wib():
        abort(400, "Shift ini belum dimulai")
    times = fetch_times(start, end)
    buf = io.BytesIO()
    build_workbook(times, shift, start, end, buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True,
        download_name=f"Sortir_{date_str}_Shift{shift}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/")
def index():
    return render_template("index.html", nama_barang=NAMA_BARANG)


init_db()

if __name__ == "__main__":
    print(f"Dashboard : http://localhost:{PORT}")
    print(f"API key   : {API_KEY}   (ubah dengan environment variable API_KEY)")
    app.run(host="0.0.0.0", port=PORT, threaded=True)
