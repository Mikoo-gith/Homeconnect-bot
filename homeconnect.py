"""
Bot Tiket HOME SURVEY - Telegram + Google Sheets (v4)
Jalankan: python homeconnect.py (konfigurasi di file .env atau Streamlit Secrets)
"""
import asyncio
import html
import io
import json
import logging
import math
import os
import re
import statistics
import threading
import time
from datetime import datetime
from urllib.parse import quote, unquote
from zoneinfo import ZoneInfo

import gspread
import httpx
from dotenv import load_dotenv
from gspread.utils import rowcol_to_a1
from telegram import (
    BotCommand, InlineKeyboardButton, InlineKeyboardMarkup, KeyboardButton,
    ReplyKeyboardMarkup, Update,
)
from telegram.constants import ParseMode
from telegram.error import RetryAfter
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler, ContextTypes,
    ConversationHandler, MessageHandler, filters,
)

load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("tiketbot")


def _load_streamlit_secrets():
    """Sinkronkan st.secrets ke os.environ & tulis credentials.json jika berjalan di Streamlit Cloud."""
    try:
        import streamlit as st
        if not hasattr(st, "secrets"):
            return
        for k, v in st.secrets.items():
            if isinstance(v, (str, int, float, bool)):
                os.environ.setdefault(str(k), str(v))
        creds_path = os.getenv("GOOGLE_CREDS_FILE", "credentials.json").strip() or "credentials.json"
        if not os.path.exists(creds_path):
            if "GOOGLE_CREDS_JSON" in st.secrets:
                raw = st.secrets["GOOGLE_CREDS_JSON"]
                data = json.loads(raw) if isinstance(raw, str) else dict(raw)
                with open(creds_path, "w", encoding="utf-8") as f:
                    json.dump(data, f)
            elif "gcp_service_account" in st.secrets:
                with open(creds_path, "w", encoding="utf-8") as f:
                    json.dump(dict(st.secrets["gcp_service_account"]), f)
    except Exception:
        pass


_load_streamlit_secrets()


def env(key, default=""):
    return os.getenv(key, default).strip()


BOT_TOKEN = env("BOT_TOKEN")
SHEET_ID = env("SHEET_ID")
CREDS_FILE = env("GOOGLE_CREDS_FILE", "credentials.json")
START_LINK = env("START_LINK")
START_COORD = env("START_COORD")  # opsional: "lat,lng" (menggantikan START_LINK)
# Batas batch dapat dinaikkan lewat .env. Default 100, sehingga >20 tiket dapat diproses.
MAX_TICKETS = max(1, int(env("MAX_TICKETS", "100")))
# Pesan teks Telegram tetap dibatasi 4096 karakter. Untuk satu kiriman yang lebih panjang,
# kirim sebagai dokumen .txt (batas bot ini 1 MB).
MAX_INPUT_CHARS = max(4096, int(env("MAX_INPUT_CHARS", "1048576")))
STOPS_PER_LINK = min(int(env("STOPS_PER_LINK", "10")), 10)  # 9 waypoint + 1 tujuan
TZ = ZoneInfo(env("TIMEZONE", "Asia/Jakarta"))
ALLOWED = [int(x) for x in env("ALLOWED_USER_IDS").split(",") if x.strip()]
PETUGAS_NAMA = env("PETUGAS_NAMA", "Jatmiko Satrio Wibowo")
PETUGAS_NIK = env("PETUGAS_NIK")
PERUSAHAAN = env("PERUSAHAAN", "TelkomAkses Telkom")
CLOSE_KETERANGAN = env("CLOSE_KETERANGAN", "DONE DAN SCC")
OSRM_URL = env("OSRM_URL", "https://router.project-osrm.org").rstrip("/")
CLUSTER_MAX_M = float(env("CLUSTER_MAX_M", "1000"))

if not BOT_TOKEN or not SHEET_ID or not ALLOWED:
    raise SystemExit("BOT_TOKEN, SHEET_ID, dan ALLOWED_USER_IDS wajib diisi di .env / Secrets")

UA = {"User-Agent": "Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 Chrome/120 Mobile Safari/537.36"}
GEO_UA = {"User-Agent": "HomeSurveyTiketBot/1.0"}

BASE_HEADERS = [
    "received_at", "ticket_date", "inc", "jenis", "sa", "pic", "odp", "nama",
    "telepon", "lat", "lng", "alamat", "link_maps", "times_received", "last_seen_at",
]
HEADERS_AKTIF = BASE_HEADERS + ["layanan", "note"]
HEADERS_SELESAI = BASE_HEADERS + ["closed_at", "layanan"]
HEADERS_LOG = ["logged_at", "inc", "event", "ticket_date"]
HEADERS_KENDALA = [
    "logged_at", "ticket_date", "inc", "jenis_kendala", "detail",
    "odp", "nama", "telepon", "layanan", "link_maps", "status", "resolved_at",
]
# Tab baru untuk cache jarak tempuh (tidak menyentuh sheet lama).
HEADERS_JARAK = ["computed_at", "key_from", "key_to", "dist_m", "dur_s", "profil"]
IDX = {h: i for i, h in enumerate(HEADERS_AKTIF)}
IDX_KENDALA = {h: i for i, h in enumerate(HEADERS_KENDALA)}


# ================================================================ Google Sheets
class Store:
    def __init__(self):
        sh = gspread.service_account(filename=CREDS_FILE).open_by_key(SHEET_ID)
        self.aktif = self._ws(sh, "Aktif", HEADERS_AKTIF)
        self.selesai = self._ws(sh, "Selesai", HEADERS_SELESAI)
        self.log = self._ws(sh, "Log", HEADERS_LOG)
        self.kendala = self._ws(sh, "Kendala", HEADERS_KENDALA)
        self.jarak = self._ws(sh, "Jarak", HEADERS_JARAK)

    @staticmethod
    def _ws(sh, name, headers):
        try:
            ws = sh.worksheet(name)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=name, rows=1000, cols=len(headers))
        if ws.row_values(1) != headers:
            ws.update(range_name="A1", values=[headers])
        return ws

    def load_aktif(self):
        out = {}
        for n, r in enumerate(self.aktif.get_all_values()[1:], start=2):
            r = r + [""] * (len(HEADERS_AKTIF) - len(r))
            d = dict(zip(HEADERS_AKTIF, r))
            d["row"] = n
            if d["inc"]:
                out[d["inc"]] = d
        return out

    def set_note(self, inc, note, now=None):
        """Simpan/timpa kolom note untuk satu tiket di tab Aktif. Tidak mengubah status."""
        row = self.load_aktif().get(inc)
        if not row:
            return None
        note = (note or "").strip()
        if len(note) > 900:
            note = note[:900]
        col = IDX["note"] + 1
        self.aktif.update_cell(row["row"], col, note)
        return row["row"]

    def load_jarak(self):
        """Baca cache jarak dari tab Jarak -> {(from, to): (dist_m, dur_s)}."""
        out = {}
        try:
            for r in self.jarak.get_all_values()[1:]:
                if len(r) < 4 or not r[1] or not r[2]:
                    continue
                try:
                    out[(r[1], r[2])] = (float(r[3] or 0), float(r[4] or 0))
                except ValueError:
                    continue
        except Exception:
            log.exception("Gagal membaca cache jarak")
        return out

    def save_jarak_rows(self, rows):
        """Tambahkan baris cache jarak baru (list of [computed_at, from, to, dist, dur, profil])."""
        if not rows:
            return
        try:
            self.jarak.append_rows(rows, value_input_option="RAW")
        except Exception:
            log.exception("Gagal menyimpan cache jarak")

    def load_selesai_inc(self):
        return set(self.selesai.col_values(IDX["inc"] + 1)[1:])

    def save(self, new_rows, updates, logs):
        if new_rows:
            self.aktif.append_rows(new_rows, value_input_option="RAW")
        if updates:
            self.aktif.batch_update(updates, value_input_option="RAW")
        if logs:
            self.log.append_rows(logs, value_input_option="RAW")

    def add_kendala(self, rows):
        """Simpan atau perbarui kendala ke worksheet Kendala tanpa duplikasi status OPEN."""
        if not rows:
            return
        try:
            existing_vals = self.kendala.get_all_values()[1:]
            open_map = {}
            for n, r in enumerate(existing_vals, start=2):
                r = r + [""] * (len(HEADERS_KENDALA) - len(r))
                d = dict(zip(HEADERS_KENDALA, r))
                d["row"] = n
                if d.get("status") == "OPEN":
                    key = (
                        (d["inc"], d["jenis_kendala"], d["detail"])
                        if d["inc"] == "-"
                        else (d["inc"], d["jenis_kendala"])
                    )
                    open_map[key] = d

            updates = []
            to_append = []
            for raw in rows:
                if isinstance(raw, dict):
                    item = {h: str(raw.get(h, "")) for h in HEADERS_KENDALA}
                else:
                    padded = list(raw) + [""] * (len(HEADERS_KENDALA) - len(raw))
                    item = {h: str(padded[i]) for i, h in enumerate(HEADERS_KENDALA)}
                if not item.get("inc"):
                    item["inc"] = "-"
                if not item.get("status"):
                    item["status"] = "OPEN"

                if item["status"] == "OPEN":
                    key = (
                        (item["inc"], item["jenis_kendala"], item["detail"])
                        if item["inc"] == "-"
                        else (item["inc"], item["jenis_kendala"])
                    )
                    if key in open_map:
                        ex = open_map[key]
                        row_idx = ex["row"]
                        merged = dict(ex)
                        merged["logged_at"] = item["logged_at"] or ex["logged_at"]
                        if item["detail"]:
                            merged["detail"] = item["detail"]
                        for fld in ("ticket_date", "odp", "nama", "telepon", "layanan", "link_maps"):
                            if item.get(fld) and item[fld] != "-" and merged.get(fld) in ("", "-"):
                                merged[fld] = item[fld]
                        row_vals = [merged.get(h, "") for h in HEADERS_KENDALA]
                        updates.append({
                            "range": f"A{row_idx}:{rowcol_to_a1(row_idx, len(HEADERS_KENDALA))}",
                            "values": [row_vals],
                        })
                        open_map[key].update(merged)
                        continue

                row_vals = [item.get(h, "") for h in HEADERS_KENDALA]
                to_append.append(row_vals)
                if item["status"] == "OPEN":
                    key = (
                        (item["inc"], item["jenis_kendala"], item["detail"])
                        if item["inc"] == "-"
                        else (item["inc"], item["jenis_kendala"])
                    )
                    stub = dict(item)
                    stub["row"] = len(existing_vals) + len(to_append) + 1
                    open_map[key] = stub

            if updates:
                self.kendala.batch_update(updates, value_input_option="RAW")
            if to_append:
                self.kendala.append_rows(to_append, value_input_option="RAW")
        except Exception:
            log.exception("Gagal menyimpan data ke sheet Kendala")

    def load_kendala(self, status_filter=None):
        """Muat daftar baris kendala dari worksheet Kendala (opsional filter status)."""
        try:
            out = []
            for n, r in enumerate(self.kendala.get_all_values()[1:], start=2):
                r = r + [""] * (len(HEADERS_KENDALA) - len(r))
                d = dict(zip(HEADERS_KENDALA, r))
                d["row"] = n
                if status_filter and d.get("status") != status_filter:
                    continue
                out.append(d)
            return out
        except Exception:
            log.exception("Gagal membaca data dari sheet Kendala")
            return []

    def resolve_kendala(self, inc, jenis=None, now=None):
        """Tandai kendala berstatus OPEN milik INC tertentu menjadi TERATASI."""
        if not inc or inc == "-":
            return
        now = now or datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
        try:
            updates = []
            c_status = IDX_KENDALA["status"] + 1
            c_res = IDX_KENDALA["resolved_at"] + 1
            for n, r in enumerate(self.kendala.get_all_values()[1:], start=2):
                r = r + [""] * (len(HEADERS_KENDALA) - len(r))
                d = dict(zip(HEADERS_KENDALA, r))
                if d.get("inc") != inc or d.get("status") != "OPEN":
                    continue
                jk = d.get("jenis_kendala", "")
                if jenis is not None:
                    if isinstance(jenis, str):
                        if jenis.endswith("*"):
                            if not jk.startswith(jenis[:-1]):
                                continue
                        elif jk != jenis:
                            continue
                    elif jk not in jenis:
                        continue
                updates.append({
                    "range": f"{rowcol_to_a1(n, c_status)}:{rowcol_to_a1(n, c_res)}",
                    "values": [["TERATASI", now]],
                })
            if updates:
                self.kendala.batch_update(updates, value_input_option="RAW")
        except Exception:
            log.exception("Gagal memperbarui status kendala untuk %s", inc)

    def close(self, incs, now, addr_overrides=None):
        """Pindahkan dari Aktif ke Selesai dan tutup kendala OPEN. Return (found, missing, sisa aktif)."""
        aktif = self.load_aktif()
        addr_overrides = addr_overrides or {}
        found = []
        for i in incs:
            if i in aktif:
                d = dict(aktif[i])
                if i in addr_overrides and addr_overrides[i]:
                    d["alamat"] = addr_overrides[i]
                found.append(d)
        missing = [i for i in incs if i not in aktif]
        if found:
            rows = [[dict(d, closed_at=now).get(h, "") for h in HEADERS_SELESAI] for d in found]
            self.selesai.append_rows(rows, value_input_option="RAW")
            for d in sorted(found, key=lambda x: -x["row"]):
                self.aktif.delete_rows(d["row"])
                aktif.pop(d["inc"], None)
            self.log.append_rows(
                [[now, d["inc"], "SELESAI", d["ticket_date"]] for d in found],
                value_input_option="RAW",
            )
            for d in found:
                self.resolve_kendala(d["inc"], jenis=None, now=now)
        return found, missing, aktif


store: Store = None


# ================================================================ parsing & geocoding
COORD_PATTERNS = [
    r"[?&](?:q|ll|query|destination|center)=(-?\d+\.\d+)(?:,|%2C)(-?\d+\.\d+)",
    r"@(-?\d+\.\d+),(-?\d+\.\d+)",
    r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)",
]


def extract_coord(text):
    text = unquote(text or "")
    for p in COORD_PATTERNS:
        m = re.search(p, text)
        if m:
            return float(m.group(1)), float(m.group(2))
    return None


def extract_gmaps_place_name(url):
    """Ambil nama jalan/perumahan dari URL Google Maps /maps/place/<nama>/ jika tersedia."""
    if not url:
        return ""
    u = unquote(url)
    m = re.search(r"/maps/place/([^/@?]+)", u)
    if not m:
        return ""
    raw = m.group(1).replace("+", " ").strip()
    if re.match(r"^-?\d+\.\d+\s*,\s*-?\d+\.\d+$", raw):
        return ""
    if re.search(r"\d+°\d+'\d+", raw):
        return ""
    return raw


async def resolve_coord(client, url):
    if not url:
        return None
    c = extract_coord(url)
    if c:
        return c
    try:
        r = await client.get(url, follow_redirects=True, timeout=15)
        return extract_coord(str(r.url)) or extract_coord(r.text)
    except Exception:
        return None


def clean_text(text):
    """Bersihkan hasil copy-paste: link markdown [teks](tel:..), karakter tak terlihat, dll."""
    def md(m):
        label, target = m.group(1), m.group(2).strip()
        if target.lower().startswith("http") and not label.lower().startswith("http"):
            return f"{label} {target}"
        return label

    text = re.sub(r"\[([^\]]*)\]\(([^)]*)\)", md, text)
    text = re.sub(r"[\u200b\u200c\u200d\u2060\ufeff]", "", text)
    return text.replace("\xa0", " ").replace("\r", "")


def parse_input(text, default_date):
    """Kembalikan list tiket. Blok tanpa URL tetap diproses; blok tanpa INC dicatat rusak."""
    text = clean_text(text)

    def finds(rx):
        return [(m.start(), m) for m in re.finditer(rx, text, re.M | re.I)]

    dates = finds(r"^[ \t]*(\d{1,2})[/-](\d{1,2})[/-](\d{4})[ \t]*$")
    sas = finds(r"^[ \t]*SA[ \t]*:[ \t]*(.+?)[ \t]*$")
    pics = finds(r"^[ \t]*PIC[ \t]*:[ \t]*(\S+)")
    jenis = finds(r"^[ \t]*TIKET[ \t]+(.+?)[ \t]*$")

    def last(lst, pos, fmt=lambda m: m.group(1), default="-"):
        val = default
        for p, m in lst:
            if p < pos:
                val = fmt(m)
        return val

    marks = [m.start() for m in re.finditer("🏠", text)]
    if not marks:
        marks = [m.start() for m in re.finditer(r"(?m)^[ \t]*(?:[-•*]\s*)?INC\d+", text, re.I)]

    tickets = []
    for k, pos in enumerate(marks):
        end = marks[k + 1] if k + 1 < len(marks) else len(text)
        b = text[pos:end]
        inc = re.search(r"INC\d+", b, re.I)
        url = re.search(r"https?://[^\s\"”]+", b)
        before_cp = re.split(r"CP[ \t]*:", b, maxsplit=1)[0]
        layanan = re.search(r"(?<![\w])(\d{8,16})(?![\w])", before_cp)
        odp = re.search(r"ODP-[\w\-/]+", b, re.I)
        name = re.search(r"CP[ \t]*:[ \t]*([^\n(]+)", b)
        phone = re.search(r"CP[ \t]*:[^\n]*?\([ \t]*\+?([\d \-]+?)[ \t]*\)", b)
        t_date = last(
            dates, pos,
            lambda m: f"{int(m.group(1)):02d}-{int(m.group(2)):02d}-{m.group(3)}",
            default_date,
        )
        t_jenis = last(jenis, pos)
        t_sa = last(sas, pos)
        t_pic = last(pics, pos)

        if not inc:
            tickets.append({
                "inc": "-",
                "layanan": layanan.group(1) if layanan else "-",
                "odp": odp.group(0).upper() if odp else "-",
                "name": name.group(1).strip() if name and name.group(1).strip() else "-",
                "phone": phone.group(1).replace(" ", "") if phone and phone.group(1).strip() else "-",
                "url": url.group(0) if url else "",
                "ticket_date": t_date,
                "jenis": t_jenis,
                "sa": t_sa,
                "pic": t_pic,
                "coord": None,
                "address": "-",
                "status": "FORMAT_TIKET_RUSAK",
                "since": "",
                "raw_text": b.strip(),
            })
            continue

        tickets.append({
            "inc": inc.group(0).upper(),
            "layanan": layanan.group(1) if layanan else "-",
            "odp": odp.group(0).upper() if odp else "-",
            "name": name.group(1).strip() if name and name.group(1).strip() else "-",
            "phone": phone.group(1).replace(" ", "") if phone and phone.group(1).strip() else "-",
            "url": url.group(0) if url else "",
            "ticket_date": t_date,
            "jenis": t_jenis,
            "sa": t_sa,
            "pic": t_pic,
            "coord": None, "address": "", "status": None, "since": "",
        })
    return tickets


def needs_full_address(addr):
    """True jika alamat kosong atau tidak mencantumkan nama jalan / nama perumahan."""
    a = (addr or "").strip().lower()
    if not a or a in ("-", "(alamat tidak ditemukan)"):
        return True
    has_detail = bool(re.search(
        r"\b(jl\.?|jalan|perum\.?|perumahan|gg\.?|gang|komp\.?|komplek|blok|cluster|raya|kav\.?|residences?|villa|griya|bukit|taman|pesona|pondok)\b",
        a,
    ))
    return not has_detail


def format_wilayah_address(addr):
    """Ambil bagian alamat mulai dari Kelurahan, Kecamatan, Kota/Kabupaten, Provinsi, Kode Pos."""
    raw = (addr or "").strip()
    if not raw or raw in ("-", "(alamat tidak ditemukan)"):
        return "-"
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    while parts and parts[-1].lower() in ("indonesia", "java", "jawa"):
        parts.pop()
    if not parts:
        return "-"

    has_postcode = bool(re.fullmatch(r"\d{5}", parts[-1]))
    take = 5 if has_postcode else 4
    selected = parts[-take:] if len(parts) >= take else list(parts)

    non_wilayah_rx = re.compile(
        r"^(rt\.?|rw\.?|jl\.?|jalan|gg\.?|gang|perum\.?|perumahan|komp\.?|komplek|blok|cluster|raya|kav\.?|no\.?|villa|griya|taman|pesona|pondok)\b",
        re.I,
    )
    while len(selected) > 1 and non_wilayah_rx.match(selected[0]):
        selected.pop(0)

    return ", ".join(selected) if selected else "-"


def _format_nominatim(data, url_place=""):
    addr = data.get("address") or {}
    place = (data.get("name") or "").strip()
    if re.match(r"^(rw|rt)\b", place, re.I):
        place = ""

    road = (
        addr.get("road")
        or addr.get("pedestrian")
        or addr.get("footway")
        or addr.get("path")
        or addr.get("street")
        or ""
    ).strip()
    house_no = (addr.get("house_number") or "").strip()
    if road and house_no and house_no not in road:
        road = f"{road} No. {house_no}"

    residential = (
        addr.get("residential")
        or addr.get("allotments")
        or addr.get("estate")
        or addr.get("complex")
        or ""
    ).strip()

    neighbourhood = (
        addr.get("neighbourhood")
        or addr.get("quarter")
        or addr.get("hamlet")
        or ""
    ).strip()
    village = (addr.get("suburb") or addr.get("village") or addr.get("town_district") or "").strip()
    district = (addr.get("city_district") or addr.get("district") or "").strip()
    city = (
        addr.get("city")
        or addr.get("town")
        or addr.get("municipality")
        or addr.get("county")
        or ""
    ).strip()
    state = (addr.get("state") or "").strip()
    postcode = (addr.get("postcode") or "").strip()

    parts = []
    for item in (url_place, place, residential, road, neighbourhood, village, district, city, state, postcode):
        if not item:
            continue
        low = item.lower()
        if any(low == p.lower() or low in p.lower() for p in parts):
            continue
        parts.append(item)

    if parts:
        return ", ".join(parts)
    return (data.get("display_name") or "").strip()


async def reverse_geocode(client, lat, lng, maps_link=""):
    """Alamat lengkap beserta nama jalan / perumahan via OpenStreetMap Nominatim."""
    url_place = extract_gmaps_place_name(maps_link)
    if not url_place and maps_link and "maps.google" not in maps_link and "google.com/maps" not in maps_link:
        try:
            r_redir = await client.get(maps_link, follow_redirects=True, timeout=15)
            url_place = extract_gmaps_place_name(str(r_redir.url))
        except Exception:
            pass

    best_addr = ""
    for zoom in (18, 17, 16):
        try:
            r = await client.get(
                "https://nominatim.openstreetmap.org/reverse",
                headers=GEO_UA,
                timeout=20,
                params={
                    "format": "jsonv2",
                    "lat": lat,
                    "lon": lng,
                    "zoom": zoom,
                    "addressdetails": 1,
                    "accept-language": "id",
                },
            )
            data = r.json()
            cand = _format_nominatim(data, url_place=url_place)
            if cand and (not best_addr or len(cand) > len(best_addr)):
                best_addr = cand
            await asyncio.sleep(1.1)
            if best_addr and not needs_full_address(best_addr):
                break
        except Exception:
            await asyncio.sleep(1.1)

    return best_addr or url_place or "(alamat tidak ditemukan)"


_start_cache = None


async def get_start(client):
    global _start_cache
    if _start_cache:
        return _start_cache
    if START_COORD:
        lat, lng = (float(x) for x in START_COORD.split(","))
        _start_cache = (lat, lng)
    else:
        c = await resolve_coord(client, START_LINK) if START_LINK else None
        if not c:
            raise RuntimeError("Titik awal gagal dibaca. Isi START_COORD (lat,lng) di .env")
        _start_cache = c
    return _start_cache


# ================================================================ WhatsApp & template
def norm_phone(p):
    """Ubah nomor ke format internasional untuk wa.me (62xxxxxxxx)."""
    d = re.sub(r"\D", "", p or "")
    if not d:
        return ""
    if d.startswith("0"):
        d = "62" + d[1:]
    elif d.startswith("8"):
        d = "62" + d
    return d


def _short_maps_link(t):
    """Kembalikan link Maps pendek (koordinat) agar URL wa.me tidak melebihi batas & terpotong."""
    raw = (t.get("url") or t.get("link_maps") or "").strip()
    coord = t.get("coord")
    if coord is None:
        coord = extract_coord(raw)
    if coord:
        return f"https://www.google.com/maps?q={coord[0]:.6f},{coord[1]:.6f}"
    if not raw or raw == "-":
        return "-"
    return raw


def wa_text(t):
    """Template WA yang transparan; kirim hanya kepada pelanggan dengan tiket/izin yang sah."""
    nama_pelanggan = (t.get("name") or "").strip()
    sapaan = (
        f"Halo Bapak/Ibu {nama_pelanggan}, semoga dalam keadaan baik."
        if nama_pelanggan and nama_pelanggan != "-"
        else "Halo Bapak/Ibu, semoga dalam keadaan baik."
    )
    inc = (t.get("inc") or "-").strip()
    layanan = (t.get("layanan") or "-").strip()
    maps_link = _short_maps_link(t)
    return (
        f"{sapaan}\n\n"
        f"Perkenalkan, saya Jatmiko, teknisi dari PT Telkom Akses (IndiHome). "
        f"Menginformasikan bahwa tiket {inc} dengan nomor layanan {layanan} terdaftar untuk kegiatan Home Survey, "
        "yaitu pengecekan dan pencocokan data alamat serta titik layanan di rumah Bapak/Ibu. "
        "Kegiatan ini GRATIS, tanpa biaya dan tanpa penawaran produk.\n\n"
        "📌 Data yang perlu dikonfirmasi:\n"
        f"• Nama terdaftar: {nama_pelanggan or '-'}\n"
        f"• Nomor layanan: {layanan}\n"
        f"• Titik lokasi (pin Maps): {maps_link}\n\n"
        "📷 Jika bapak/ibu berkenan, nanti petugas izin akan mengujungi titik lokasi pada link maps tersebut dengan kebutuhan foto depan rumah dan foto belakang modem saja tanpa hal lain. Nanti nya setelah petugas sudah selesai input survey, Bapak/Ibu akan mendapatkan notifikasi resmi dari indihome bahwasanya rumah sudah disurvey berdasarkan nomer yang sudah terdaftar di Indihome.\n\n"
        "Jika bapak/ibu kurang memperkenankan mungkin mohon meminta bantuan konfirmasi titik lokasi pada link maps tersebut dengan screenshot foto depan rumah saja. Supaya petugas hanya berkunjung dan mohon izin foto depan rumah secara mandiri tanpa hal lain. bertujuan hanya mencocokan lokasi dari data pusat dengan lokasi nyata🙏.\n\n"
        "Apakah data di atas sudah benar? Jika ada yang salah, mohon bantuannya untuk menginformasikan alamat terpasang yang benar.\n\n"
        "Petugas kami datang dengan seragam Telkom/IndiHome dan membawa identitas resmi. "
        "Informasi ini dapat diverifikasi melalui Call Center resmi Telkom di 188. Terima kasih."
    )


def wa_link(t):
    num = norm_phone(t["phone"])
    return f"https://wa.me/{num}?text={quote(wa_text(t), safe='')}" if num else ""


# ================================================================ Antrian WA (file .txt)
ANTRIAN_FILE = env("ANTRIAN_FILE", "antrian_wa.txt")
KIRIM_BATCH = max(1, int(env("KIRIM_BATCH", "5")))


def _antrian_to_line(r):
    return (
        f"[{r['status']}] {r['inc']} | {r['nama']} | {r['telepon']} | "
        f"{r['layanan']} | {r['odp']} | {r['maps']}"
    )


def _item_to_antrian(item, status="AKTIF"):
    return {
        "status": status,
        "inc": (item.get("inc") or "-").strip(),
        "nama": (item.get("name") or "-").strip(),
        "telepon": norm_phone(item.get("phone") or ""),
        "layanan": (item.get("layanan") or "-").strip(),
        "odp": (item.get("odp") or "-").strip(),
        "maps": _short_maps_link(item),
    }


def load_antrian():
    rows = []
    if not os.path.exists(ANTRIAN_FILE):
        return rows
    try:
        with open(ANTRIAN_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                m = re.match(r"^\[(AKTIF|SENT|SELESAI)\]\s*(.+)$", line)
                if not m:
                    continue
                parts = [p.strip() for p in m.group(2).split("|")]
                parts += [""] * (6 - len(parts))
                rows.append({
                    "status": m.group(1),
                    "inc": parts[0], "nama": parts[1], "telepon": parts[2],
                    "layanan": parts[3], "odp": parts[4], "maps": parts[5],
                })
    except Exception:
        log.exception("Gagal membaca file antrian WA")
    return rows


def save_antrian(rows):
    try:
        with open(ANTRIAN_FILE, "w", encoding="utf-8") as f:
            for r in rows:
                f.write(_antrian_to_line(r) + "\n")
    except Exception:
        log.exception("Gagal menulis file antrian WA")


def append_antrian(items):
    """Tambahkan tiket baru (yang punya nomor WA valid) ke bawah file antrian tanpa duplikasi."""
    rows = load_antrian()
    existing = {r["inc"].upper() for r in rows if r["inc"] != "-"}
    for t in items:
        inc = (t.get("inc") or "-").strip()
        if inc == "-" or inc.upper() in existing:
            continue
        if not norm_phone(t.get("phone") or ""):
            continue
        rows.append(_item_to_antrian(t, "AKTIF"))
        existing.add(inc.upper())
    save_antrian(rows)
    return rows


def mark_antrian_status(incs, status):
    if not incs:
        return
    inc_set = {i.strip().upper() for i in incs}
    rows = load_antrian()
    changed = False
    for r in rows:
        if r["inc"].upper() in inc_set and r["status"] != status:
            r["status"] = status
            changed = True
    if changed:
        save_antrian(rows)
    return rows


def _wa_link_from_row(r):
    num = r["telepon"]
    if not num:
        return ""
    t = {"name": r["nama"], "inc": r["inc"], "layanan": r["layanan"], "url": r["maps"], "coord": None}
    return f"https://wa.me/{num}?text={quote(wa_text(t), safe='')}"


def close_template(d):
    loc = d.get("link_maps")
    if not loc:
        try:
            loc = maps_url((to_float(d["lat"]), to_float(d["lng"])))
        except ValueError:
            loc = "-"
    return (
        f"{d['inc']} | {d.get('layanan') or '-'} | {d['odp']} |\n"
        f"CP : {d['nama']} ({d['telepon']})\n"
        f"Lokasi : {loc}\n\n"
        f"PIC : {PETUGAS_NAMA.upper()}\n"
        f"NIK : {PETUGAS_NIK}\n"
        f"KETERANGAN : {CLOSE_KETERANGAN}"
    )


# ================================================================ routing & clustering
def hav(a, b):
    """Hitung jarak garis lurus Haversine dalam kilometer antara dua titik (lat, lng)."""
    R = 6371.0
    la1, lo1, la2, lo2 = map(math.radians, (*a, *b))
    d = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 2 * R * math.asin(math.sqrt(d))


def fallback_matrix(points):
    """Bangun matriks jarak tempuh estimasi (meter) memakai Haversine x 1.3."""
    n = len(points)
    return [
        [0.0 if i == j else hav(points[i], points[j]) * 1000.0 * 1.3 for j in range(n)]
        for i in range(n)
    ]


_matrix_cache = {}


async def road_matrix(client, points):
    """Ambil matriks jarak tempuh asimetris (meter) via OSRM Table API, fallback Haversine x 1.3."""
    n = len(points)
    if n == 0:
        return [], False
    if n == 1:
        return [[0.0]], False

    cache_key = tuple((round(p[0], 6), round(p[1], 6)) for p in points)
    if cache_key in _matrix_cache:
        return [row[:] for row in _matrix_cache[cache_key]], False

    try:
        dist = [[0.0] * n for _ in range(n)]
        if n <= 90:
            coords_str = ";".join(f"{p[1]:.6f},{p[0]:.6f}" for p in points)
            url = f"{OSRM_URL}/table/v1/driving/{coords_str}?annotations=distance"
            r = await client.get(url, timeout=15)
            r.raise_for_status()
            data = r.json()
            if data.get("code") != "Ok" or "distances" not in data:
                raise ValueError(f"OSRM invalid response: {data.get('code')}")
            raw_d = data["distances"]
            for i in range(n):
                for j in range(n):
                    if i == j:
                        dist[i][j] = 0.0
                    elif raw_d[i][j] is not None:
                        dist[i][j] = float(raw_d[i][j])
                    else:
                        dist[i][j] = hav(points[i], points[j]) * 1000.0 * 1.3
        else:
            chunk = 45
            blocks = [list(range(i, min(i + chunk, n))) for i in range(0, n, chunk)]
            for b_src in blocks:
                for b_dst in blocks:
                    if b_src == b_dst:
                        combined = b_src
                        src_idx = list(range(len(b_src)))
                        dst_idx = list(range(len(b_dst)))
                    else:
                        combined = b_src + b_dst
                        src_idx = list(range(len(b_src)))
                        dst_idx = list(range(len(b_src), len(combined)))
                    coords_str = ";".join(f"{points[k][1]:.6f},{points[k][0]:.6f}" for k in combined)
                    src_str = ";".join(str(x) for x in src_idx)
                    dst_str = ";".join(str(x) for x in dst_idx)
                    url = (
                        f"{OSRM_URL}/table/v1/driving/{coords_str}"
                        f"?annotations=distance&sources={src_str}&destinations={dst_str}"
                    )
                    r = await client.get(url, timeout=20)
                    r.raise_for_status()
                    data = r.json()
                    if data.get("code") != "Ok" or "distances" not in data:
                        raise ValueError(f"OSRM chunk invalid response: {data.get('code')}")
                    sub = data["distances"]
                    for ii, u in enumerate(b_src):
                        for jj, v in enumerate(b_dst):
                            if u == v:
                                dist[u][v] = 0.0
                            elif sub[ii][jj] is not None:
                                dist[u][v] = float(sub[ii][jj])
                            else:
                                dist[u][v] = hav(points[u], points[v]) * 1000.0 * 1.3

        _matrix_cache[cache_key] = [row[:] for row in dist]
        return dist, False
    except Exception as exc:
        log.warning("OSRM gagal/timeout (%s), memakai fallback Haversine x 1.3", exc)
        return fallback_matrix(points), True


def path_len(start, order):
    """Hitung panjang total jalur (km) dari start melewati urutan tiket."""
    if not order:
        return 0.0
    pts = [start] + [t["coord"] for t in order if t.get("coord") is not None]
    if len(pts) <= 1:
        return 0.0
    return sum(hav(pts[i], pts[i + 1]) for i in range(len(pts) - 1))


# ---- Mesin rute: jarak tempuh jalan (OSRM, satu arah dihormati) + cache sheet
ROUTE_PROFILE = env("ROUTE_PROFILE", "driving")
ROUTE_TIME_LIMIT_S = max(1, int(env("ROUTE_TIME_LIMIT_S", "3")))


class RoutingError(RuntimeError):
    """Dilempar saat layanan routing gagal, supaya tidak diam-diam memakai garis lurus."""


def _coord_key(p):
    return f"{p[0]:.6f},{p[1]:.6f}"


def okey(points):
    """Kunci arah (from, to) untuk setiap pasangan; simetris digabung agar hemat kuota."""
    keys = [_coord_key(p) for p in points]
    pairs = []
    for i in range(len(keys)):
        for j in range(len(keys)):
            if i == j:
                continue
            pairs.append((i, j, f"{keys[i]}>{keys[j]}"))
    return pairs


async def compute_travel_matrix(client, points, cache=None, persist=None):
    """Matriks jarak tempuh asimetris (meter) - jarak jalan, bukan garis lurus.

    Sumber: OSRM table (profil ROUTE_PROFILE, default driving) yang menghormati jalan
    satu arah. Hasil disimpan di tab `Jarak` agar pasangan yang sama tidak dihitung ulang.
    Bila routing gagal -> raise RoutingError (tidak memakai garis lurus).
    """
    n = len(points)
    if n == 0:
        return [], []
    if n == 1:
        return [[0.0]], [[0.0]]

    cache = cache or {}
    dist = [[None] * n for _ in range(n)]
    dur = [[None] * n for _ in range(n)]
    for i in range(n):
        dist[i][i] = 0.0
        dur[i][i] = 0.0

    keys = [_coord_key(p) for p in points]
    mem_key = tuple(keys) + (ROUTE_PROFILE,)
    if mem_key in _matrix_cache:
        d, t = _matrix_cache[mem_key]
        return [row[:] for row in d], [row[:] for row in t]

    # 1) Ambil dari cache sheet
    missing = []
    for i in range(n):
        for j in range(n):
            if i == j:
                continue
            hit = cache.get(f"{keys[i]}>{keys[j]}")
            if hit is None:
                missing.append((i, j))
            else:
                dist[i][j], dur[i][j] = hit
    fetched = []

    # 2) Hitung sisanya lewat OSRM table, dipecah agar tidak melewati batas server
    if missing:
        need = sorted({i for i, _ in missing} | {j for _, j in missing})
        chunk = 40
        for start in range(0, len(need), chunk):
            idx = need[start:start + chunk]
            coords = ";".join(f"{points[k][1]:.6f},{points[k][0]:.6f}" for k in idx)
            url = (
                f"{OSRM_URL}/table/v1/{ROUTE_PROFILE}/{coords}"
                "?annotations=distance,duration"
            )
            try:
                r = await client.get(url, timeout=30)
                r.raise_for_status()
                data = r.json()
            except Exception as exc:
                raise RoutingError(f"OSRM tidak dapat dihubungi: {exc}") from exc
            if data.get("code") != "Ok":
                raise RoutingError(f"OSRM menolak permintaan (code={data.get('code')})")
            raw_d = data.get("distances")
            raw_t = data.get("durations") or []
            if not raw_d:
                raise RoutingError("OSRM tidak mengembalikan matriks jarak")
            pos = {g: k for k, g in enumerate(idx)}
            for i in range(n):
                if i not in pos:
                    continue
                for j in range(n):
                    if j not in pos or i == j:
                        continue
                    gx, gy = pos[i], pos[j]
                    dval = raw_d[gx][gy] if gx < len(raw_d) and gy < len(raw_d[gx]) else None
                    if dval is None:
                        raise RoutingError(
                            f"Rute {keys[i]} -> {keys[j]} tidak ditemukan OSRM "
                            "(kemungkinan titik jatuh di luar jaringan jalan)"
                        )
                    dval = float(dval)
                    tval = 0.0
                    try:
                        tval = float(raw_t[gx][gy]) if raw_t else 0.0
                    except (TypeError, IndexError, ValueError):
                        tval = 0.0
                    dist[i][j], dur[i][j] = dval, tval
                    fetched.append((keys[i], keys[j], dval, tval))

    # 3) Simpan hasil baru ke cache sheet
    if fetched and persist:
        now = datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
        rows = [[now, a, b, f"{d:.1f}", f"{t:.1f}", ROUTE_PROFILE] for a, b, d, t in fetched]
        try:
            await asyncio.to_thread(persist, rows)
        except Exception:
            log.exception("Cache jarak gagal disimpan, rute tetap dipakai")

    _matrix_cache[mem_key] = ([row[:] for row in dist], [row[:] for row in dur])
    return dist, dur


def build_clusters(items, dist, max_m=None):
    """Complete-linkage: satu klaster hanya jika SEMUA anggotanya berjarak tempuh <= max_m.

    Berbeda dari single-linkage lama yang bisa 'berantai' (A~B, B~C, tapi A jauh dari C).
    Syarat dicek ke SELURUH anggota klaster, bukan hanya anggota terdekat, sehingga
    efek berantai tidak mungkin terjadi.

    `dist` adalah matriks jarak dengan titik awal di indeks 0, jadi item ke-i
    berada di indeks i+1.
    """
    max_m = CLUSTER_MAX_M if max_m is None else max_m
    n = len(items)
    if n == 0:
        return []
    if n == 1:
        return [[0]]

    def dmat(a, b):
        """Jarak tempuh item a -> item b (indeks item 0-based)."""
        return dist[a + 1][b + 1]

    remaining = set(range(n))
    clusters = []
    while remaining:
        seed = min(remaining)
        cluster = [seed]
        remaining.discard(seed)
        changed = True
        while changed:
            changed = False
            best_add, best_key = None, None
            for cand in sorted(remaining):
                ok = True
                worst = 0.0
                for c in cluster:
                    m = max(dmat(cand, c), dmat(c, cand))
                    if m > max_m:
                        ok = False
                        break
                    worst = max(worst, m)
                if ok and (best_key is None or worst < best_key):
                    best_add, best_key = cand, worst
            if best_add is not None:
                cluster.append(best_add)
                remaining.discard(best_add)
                changed = True
        clusters.append(sorted(cluster))
    return clusters



def _int_matrix(points, dist):
    """Matriks integer (meter x 100) dari matriks jarak; nilai tak hingga jadi mahal."""
    n = len(points)
    finite = [v for row in dist for v in row if v != float("inf") and v is not None]
    cap = int(max(finite) * 100) + 10**7 if finite else 10**9
    out = []
    for i in range(n):
        row = []
        for j in range(n):
            v = dist[i][j]
            row.append(cap if (v is None or v == float("inf")) else int(round(v * 100)))
        out.append(row)
    return out


def _or_tools_open_path(matrix, time_limit_s=None):
    """Jalur terbuka (tanpa balik ke awal) atas matriks jarak integer.

    matrix[i][j] = biaya node i -> node j; node 0 = titik awal.
    Mengembalikan urutan node 1..n sebagai indeks item 0..n-1.
    """
    try:
        from ortools.constraint_solver import pywrapcp, routing_enums_pb2
    except ImportError as exc:
        raise RoutingError(
            "OR-Tools belum terpasang. Jalankan: pip install ortools"
        ) from exc

    size = len(matrix)
    if size <= 1:
        return []
    if size == 2:
        return [0]

    # biaya kembali ke node 0 dibuat 0 -> hasilnya jalur terbuka, bukan loop tertutup
    m = []
    for i in range(size):
        row = []
        for j in range(size):
            if j == 0:
                row.append(0)
            else:
                row.append(int(matrix[i][j]))
        m.append(row)

    manager = pywrapcp.RoutingIndexManager(size, 1, 0)
    routing = pywrapcp.RoutingModel(manager)

    def cb(from_index, to_index):
        return m[manager.IndexToNode(from_index)][manager.IndexToNode(to_index)]

    cb_idx = routing.RegisterTransitCallback(cb)
    routing.SetArcCostEvaluatorOfAllVehicles(cb_idx)

    params = pywrapcp.DefaultRoutingSearchParameters()
    params.first_solution_strategy = routing_enums_pb2.FirstSolutionStrategy.PATH_CHEAPEST_ARC
    params.local_search_metaheuristic = (
        routing_enums_pb2.LocalSearchMetaheuristic.GUIDED_LOCAL_SEARCH
    )
    params.time_limit.FromSeconds(time_limit_s or ROUTE_TIME_LIMIT_S)

    solution = routing.SolveWithParameters(params)
    if solution is None:
        raise RoutingError("OR-Tools tidak menemukan rute yang layak")

    order = []
    idx = routing.Start(0)
    while not routing.IsEnd(idx):
        node = manager.IndexToNode(idx)
        if node != 0:
            order.append(node - 1)
        idx = solution.Value(routing.NextVar(idx))
    return order


def _heuristic_block_order(block, entry_node, dist):
    """Urutan kunjungan satu blok untuk blok besar (tanpa DP eksak).

    Nearest-neighbour lalu perbaikan 2-opt/insertion berorientasi. Dipakai agar
    klaster besar (mis. 20 tiket dalam satu perumahan) tidak memicu ledakan
    2^k pada Held-Karp yang membuat bot berhenti merespons.
    """
    nodes = list(block)
    if len(nodes) <= 1:
        return (dist[entry_node][nodes[0] + 1] if nodes else 0.0), nodes

    def path_cost(seq, start_node):
        total = dist[start_node][seq[0] + 1]
        for i in range(len(seq) - 1):
            total += dist[seq[i] + 1][seq[i + 1] + 1]
        return total

    seq, pool, cur = [], nodes[:], entry_node
    while pool:
        nxt = min(pool, key=lambda m: dist[cur][m + 1])
        seq.append(nxt)
        pool.remove(nxt)
        cur = nxt + 1

    best_cost = path_cost(seq, entry_node)
    improved = True
    rounds = 0
    while improved and rounds < 200:
        improved = False
        rounds += 1
        for i in range(len(seq) - 1):
            for j in range(i + 1, len(seq)):
                cand = seq[:i] + seq[i:j + 1][::-1] + seq[j + 1:]
                c = path_cost(cand, entry_node)
                if c + 1e-6 < best_cost:
                    seq, best_cost, improved = cand, c, True
        for seg_len in (1, 2, 3):
            if seg_len >= len(seq):
                continue
            for i in range(len(seq) - seg_len + 1):
                seg = seq[i:i + seg_len]
                rest = seq[:i] + seq[i + seg_len:]
                for ins in range(len(rest) + 1):
                    if ins == i:
                        continue
                    cand = rest[:ins] + seg + rest[ins:]
                    c = path_cost(cand, entry_node)
                    if c + 1e-6 < best_cost:
                        seq, best_cost, improved = cand, c, True
    return best_cost, seq


def _best_internal(block, entry_node, dist):
    """Urutan terbaik mengunjungi satu blok mulai dari entry_node (indeks matriks)."""
    BIG = float("inf")
    k = len(block)
    if k == 1:
        return dist[entry_node][block[0] + 1], [block[0]]
    if k > 10:
        return _heuristic_block_order(block, entry_node, dist)
    dp = {}
    for i, node in enumerate(block):
        dp[((1 << i), i)] = (dist[entry_node][node + 1], (node,))
    for mask in range(1, 1 << k):
        for last in range(k):
            cur = dp.get((mask, last))
            if cur is None or mask == (1 << k) - 1:
                continue
            for nxt in range(k):
                if mask & (1 << nxt):
                    continue
                nm = mask | (1 << nxt)
                cand = cur[0] + dist[block[last] + 1][block[nxt] + 1]
                if cand < dp.get((nm, nxt), (BIG, ()))[0]:
                    dp[nm, nxt] = (cand, cur[1] + (block[nxt],))
    full = (1 << k) - 1
    best = (BIG, [])
    for last in range(k):
        r = dp.get((full, last))
        if r and r[0] < best[0]:
            best = (r[0], list(r[1]))
    return best


def _block_dp_order(blocks, dist, time_limit_s=None):
    """Urutan kunjungan per BLOK klaster secara eksak (Held-Karp atas blok).

    Setiap blok (= satu klaster) dikunjungi sebagai satu kesatuan berurutan,
    sehingga kontiguitas klaster DIJAMIN. Biaya dari matriks asimetris, jadi
    jalan satu arah tetap dihormati. Indeks matriks = indeks item + 1.
    """
    BIG = float("inf")
    n_blocks = len(blocks)
    if n_blocks == 0:
        return []
    if n_blocks == 1:
        return _best_internal(blocks[0], 0, dist)[1]

    # Batas waktu: DP atas blok bersifat 2^n_blocks. Kalau melewati anggaran,
    # kembalikan None agar pemanggil memakai heuristik (jangan sampai bot hang).
    budget = time_limit_s or min(6.0, float(ROUTE_TIME_LIMIT_S) + 2.0)
    deadline = time.monotonic() + budget
    expand_cache = {}

    def expand(prev_node, bi):
        """Semua (cost, path) untuk mengunjungi blok bi mulai dari prev_node."""
        ck = (prev_node, bi)
        if ck in expand_cache:
            return expand_cache[ck]
        bl = blocks[bi]
        k = len(bl)
        if k == 1:
            res = [(dist[prev_node][bl[0] + 1], (bl[0],))]
            expand_cache[ck] = res
            return res
        if k > 10:
            # Blok besar: jangan 2^k, cukup satu jalur heuristik terbaik.
            cost, seq = _heuristic_block_order(bl, prev_node, dist)
            res = [(cost, tuple(seq))]
            expand_cache[ck] = res
            return res
        dp = {}
        for i, node in enumerate(bl):
            dp[((1 << i), i)] = (dist[prev_node][node + 1], (node,))
        for mask in range(1, 1 << k):
            for last in range(k):
                cur = dp.get((mask, last))
                if cur is None or mask == (1 << k) - 1:
                    continue
                for nxt in range(k):
                    if mask & (1 << nxt):
                        continue
                    nm = mask | (1 << nxt)
                    cand = cur[0] + dist[bl[last] + 1][bl[nxt] + 1]
                    if cand < dp.get((nm, nxt), (BIG, ()))[0]:
                        dp[nm, nxt] = (cand, cur[1] + (bl[nxt],))
        full = (1 << k) - 1
        res = [r for last in range(k) if (r := dp.get((full, last)))]
        expand_cache[ck] = res
        return res

    states = {}
    for bi in range(n_blocks):
        if time.monotonic() > deadline:
            return None
        for cost, path in expand(0, bi):
            key = (1 << bi, path[-1])
            if cost < states.get(key, (BIG, None))[0]:
                states[key] = (cost, path)

    for _ in range(n_blocks - 1):
        nxt_states = {}
        for (mask, last_node), (cost, npath) in states.items():
            if time.monotonic() > deadline:
                return None
            for bi in range(n_blocks):
                if mask & (1 << bi):
                    continue
                for c2, p2 in expand(last_node, bi):
                    nm = mask | (1 << bi)
                    key = (nm, p2[-1])
                    total = cost + c2
                    if total < nxt_states.get(key, (BIG, None))[0]:
                        nxt_states[key] = (total, npath + p2)
        states = nxt_states

    full_mask = (1 << n_blocks) - 1
    best, best_path = BIG, None
    for (mask, _last), (cost, path) in states.items():
        if mask == full_mask and cost < best:
            best, best_path = cost, path
    return list(best_path) if best_path else [n for bl in blocks for n in bl]


def _order_blocks_greedy(blocks, dist):
    """Urutan blok untuk jumlah blok besar: nearest-neighbour lalu 2-opt berorientasi."""
    def build(seq):
        out, prev = [], 0
        for b in seq:
            _c, path = _best_internal(blocks[b], prev, dist)
            out.extend(path)
            prev = path[-1] + 1
        cost, prev = 0.0, 0
        for m in out:
            cost += dist[prev][m + 1]
            prev = m + 1
        return cost, out

    remaining = list(range(len(blocks)))
    seq, cur = [], 0
    while remaining:
        bi = min(remaining, key=lambda b: min(dist[cur][m + 1] for m in blocks[b]))
        seq.append(bi)
        remaining.remove(bi)
        cur = _best_internal(blocks[bi], cur, dist)[1][-1] + 1

    best_cost, best_out = build(seq)
    improved = True
    while improved:
        improved = False
        for i in range(len(seq)):
            for j in range(i + 1, len(seq)):
                cand = seq[:i] + seq[i:j + 1][::-1] + seq[j + 1:]
                c, o = build(cand)
                if c + 1e-6 < best_cost:
                    seq, best_cost, best_out, improved = cand, c, o, True
    return best_out


def _group_consistent(order, clusters):
    """True jika setiap klaster muncul sebagai satu blok bersebelahan pada `order`."""
    pos = {m: i for i, m in enumerate(order)}
    for cl in clusters:
        if len(cl) < 2:
            continue
        if any(m not in pos for m in cl):
            return False
        ps = sorted(pos[m] for m in cl)
        if ps[-1] - ps[0] != len(ps) - 1:
            return False
    return True


def plan_route(items, dist, clusters, time_limit_s=None):
    """Susun urutan akhir: tiap klaster satu blok, urutan antar blok optimal.

    Kontiguitas klaster dijamin karena BLOK adalah unit dasar optimasi
    (Held-Karp atas blok), bukan hasil tempelan setelah solver.
    """
    if not items:
        return [], []
    if len(items) == 1:
        return list(items), [[items[0]]]

    blocks = [list(cl) for cl in clusters]
    covered = {m for bl in blocks for m in bl}
    for i in range(len(items)):
        if i not in covered:
            blocks.append([i])

    if len(blocks) <= 10:
        idx_order = _block_dp_order(blocks, dist, time_limit_s=time_limit_s)
        if not idx_order:
            # DP melewati anggaran waktu -> pakai heuristik blok (tetap jaga kontiguitas klaster)
            idx_order = _order_blocks_greedy(blocks, dist)
    else:
        idx_order = _order_blocks_greedy(blocks, dist)

    seen, final_idx = set(), []
    for i in idx_order:
        if i not in seen:
            seen.add(i)
            final_idx.append(i)
    for i in range(len(items)):
        if i not in final_idx:
            final_idx.append(i)

    ordered = [items[i] for i in final_idx]
    cluster_of = {}
    for ci, bl in enumerate(blocks):
        for m in bl:
            cluster_of[m] = ci
    groups, done = [], set()
    for i in final_idx:
        ci = cluster_of.get(i)
        if ci is None:
            groups.append([items[i]])
            continue
        if ci in done:
            continue
        groups.append([items[m] for m in final_idx if cluster_of.get(m) == ci])
        done.add(ci)
    return ordered, groups

def route_km(indices, dist):
    """Total jarak tempuh (km) untuk urutan indeks item pada matriks (0 = start)."""
    if not indices:
        return 0.0
    total = 0.0
    prev = 0
    for i in indices:
        total += dist[prev][i + 1]
        prev = i + 1
    return total / 1000.0



def _open_path_cost(entry_idx, seq, dist):
    """Hitung total jarak tempuh (meter) jalur terbuka dari entry_idx melewati seq."""
    if not seq:
        return 0.0
    total = dist[entry_idx][seq[0]]
    for i in range(len(seq) - 1):
        total += dist[seq[i]][seq[i + 1]]
    return total


def _group_colocated(indices, items, dist):
    """Gabungkan tiket berjarak < 30 m (satu ODP/gang) menjadi super-node berurutan."""
    if len(indices) <= 1:
        return [[u] for u in indices]
    sorted_idx = sorted(indices, key=lambda u: (items[u - 1].get("received_at", ""), items[u - 1].get("inc", "")))
    visited = set()
    groups = []
    for u in sorted_idx:
        if u in visited:
            continue
        comp = []
        stack = [u]
        visited.add(u)
        while stack:
            curr = stack.pop()
            comp.append(curr)
            for v in sorted_idx:
                if v not in visited:
                    d_m = min(dist[curr][v], dist[v][curr])
                    if d_m < 30.0:
                        visited.add(v)
                        stack.append(v)
        comp.sort(key=lambda idx: (items[idx - 1].get("received_at", ""), items[idx - 1].get("inc", "")))
        groups.append(comp)
    return groups


def _held_karp_open(entry_idx, groups, dist):
    """Cari urutan jalur terbuka optimal memakai DP Held-Karp untuk <= 9 super-node."""
    k = len(groups)
    if k == 0:
        return []
    if k == 1:
        return list(groups[0])

    first_g = min(range(k), key=lambda g: dist[entry_idx][groups[g][0]])
    rem = [g for g in range(k) if g != first_g]
    m = len(rem)

    def step_cost(g_from, g_to):
        return dist[groups[g_from][-1]][groups[g_to][0]]

    if m == 0:
        return list(groups[first_g])

    dp = {}
    parent = {}
    for pos, g in enumerate(rem):
        mask = 1 << pos
        dp[(mask, pos)] = step_cost(first_g, g)
        parent[(mask, pos)] = -1

    for mask in range(1, 1 << m):
        for last_pos in range(m):
            if not (mask & (1 << last_pos)):
                continue
            cur_cost = dp.get((mask, last_pos))
            if cur_cost is None:
                continue
            g_u = rem[last_pos]
            for nxt_pos in range(m):
                if mask & (1 << nxt_pos):
                    continue
                g_v = rem[nxt_pos]
                nxt_mask = mask | (1 << nxt_pos)
                cand = cur_cost + step_cost(g_u, g_v)
                if cand < dp.get((nxt_mask, nxt_pos), float("inf")):
                    dp[(nxt_mask, nxt_pos)] = cand
                    parent[(nxt_mask, nxt_pos)] = last_pos

    full_mask = (1 << m) - 1
    best_last = min(range(m), key=lambda pos: dp[(full_mask, pos)])
    seq_pos = []
    cur_mask, cur_pos = full_mask, best_last
    while cur_pos != -1:
        seq_pos.append(cur_pos)
        prev_pos = parent[(cur_mask, cur_pos)]
        cur_mask ^= (1 << cur_pos)
        cur_pos = prev_pos
    seq_pos.reverse()

    ordered_groups = [first_g] + [rem[pos] for pos in seq_pos]
    out = []
    for g in ordered_groups:
        out.extend(groups[g])
    return out


def _optimize_cluster_indices(entry_idx, indices, items, dist):
    """Urutkan tiket dalam satu klaster sebagai open path minimum tanpa memisah grup < 30 m."""
    if len(indices) <= 1:
        return list(indices)

    groups = _group_colocated(indices, items, dist)
    k = len(groups)
    if k <= 9:
        return _held_karp_open(entry_idx, groups, dist)

    def grp_cost(seq_g):
        total = dist[entry_idx][groups[seq_g[0]][0]]
        for i in range(len(seq_g) - 1):
            total += dist[groups[seq_g[i]][-1]][groups[seq_g[i + 1]][0]]
        return total

    first_g = min(range(k), key=lambda g: dist[entry_idx][groups[g][0]])
    pool = [g for g in range(k) if g != first_g]
    order_g = [first_g]
    cur_tail = groups[first_g][-1]
    while pool:
        nxt_g = min(pool, key=lambda g: dist[cur_tail][groups[g][0]])
        order_g.append(nxt_g)
        pool.remove(nxt_g)
        cur_tail = groups[nxt_g][-1]

    improved = True
    while improved:
        improved = False
        best_cost = grp_cost(order_g)
        for i in range(1, k - 1):
            for j in range(i + 1, k):
                cand = order_g[:i] + order_g[i:j + 1][::-1] + order_g[j + 1:]
                c = grp_cost(cand)
                if c + 1e-6 < best_cost:
                    order_g, best_cost, improved = cand, c, True
        for seg_len in (1, 2, 3):
            if seg_len >= k - 1:
                continue
            for i in range(1, k - seg_len + 1):
                seg = order_g[i:i + seg_len]
                rest = order_g[:i] + order_g[i + seg_len:]
                for ins in range(1, len(rest) + 1):
                    if ins == i:
                        continue
                    cand = rest[:ins] + seg + rest[ins:]
                    c = grp_cost(cand)
                    if c + 1e-6 < best_cost:
                        order_g, best_cost, improved = cand, c, True

    out = []
    for g in order_g:
        out.extend(groups[g])
    return out


def optimize_chain(start, items, dist_matrix=None):
    """Urutkan daftar tiket berkoordinat menjadi satu jalur terbuka terpendek dari start."""
    if len(items) <= 1:
        return items[:]
    pts = [start] + [t["coord"] for t in items]
    dist = dist_matrix if dist_matrix is not None else fallback_matrix(pts)
    indices = list(range(1, len(items) + 1))
    ordered_idx = _optimize_cluster_indices(0, indices, items, dist)
    return [items[i - 1] for i in ordered_idx]


def route_with_clusters(start, items, dist_matrix=None):
    """Kelompokkan tiket memakai single-linkage jarak tempuh lalu urutkan antar & dalam klaster."""
    if not items:
        return [], [], []
    pts = [start] + [t["coord"] for t in items]
    dist = dist_matrix if dist_matrix is not None else fallback_matrix(pts)
    m = len(items)

    if m == 1:
        return [items[0]], [], [[items[0]]]

    nn_dists = [
        min(min(dist[i][j], dist[j][i]) for j in range(1, m + 1) if j != i)
        for i in range(1, m + 1)
    ]
    med_nn = statistics.median(nn_dists)
    threshold = min(CLUSTER_MAX_M, max(800.0, 2.0 * med_nn))

    visited = [False] * (m + 1)
    raw_clusters = []
    for i in range(1, m + 1):
        if visited[i]:
            continue
        comp = []
        stack = [i]
        visited[i] = True
        while stack:
            u = stack.pop()
            comp.append(u)
            for v in range(1, m + 1):
                if not visited[v] and min(dist[u][v], dist[v][u]) <= threshold:
                    visited[v] = True
                    stack.append(v)
        raw_clusters.append(comp)

    med_start = statistics.median(dist[0][i] for i in range(1, m + 1))
    far_start_thresh = max(8000.0, 2.2 * med_start)

    normal_clusters = []
    far_clusters = []
    for comp in raw_clusters:
        if m >= 3 and len(comp) == 1 and dist[0][comp[0]] > far_start_thresh:
            far_clusters.append(comp)
        else:
            normal_clusters.append(comp)

    if not normal_clusters:
        normal_clusters = far_clusters
        far_clusters = []

    def order_cluster_list(c_list, cur_pos):
        rem = [list(c) for c in c_list]
        ordered_all = []
        grouped_items = []
        pos = cur_pos
        while rem:
            nxt_c = min(rem, key=lambda c: min(dist[pos][u] for u in c))
            rem.remove(nxt_c)
            seq_idx = _optimize_cluster_indices(pos, nxt_c, items, dist)
            ordered_all.extend(seq_idx)
            grouped_items.append([items[u - 1] for u in seq_idx])
            pos = seq_idx[-1]
        return ordered_all, grouped_items, pos

    main_idx, main_groups, tail_pos = order_cluster_list(normal_clusters, 0)
    far_idx, far_groups, _ = order_cluster_list(far_clusters, tail_pos)

    main_order = [items[u - 1] for u in main_idx]
    far_order = [items[u - 1] for u in far_idx]
    return main_order, far_order, main_groups + far_groups


def cluster_and_route_sync(start, items, dist_matrix=None):
    """Versi sinkron cluster_and_route untuk kebutuhan internal dan pengujian murni."""
    main_order, far_order, _ = route_with_clusters(start, items, dist_matrix=dist_matrix)
    return main_order, far_order


async def cluster_and_route(start, items, dist_matrix=None, client=None):
    """Kelompokkan dan urutkan tiket secara asinkron menggunakan matriks jarak OSRM/fallback."""
    if not items:
        return [], []
    if dist_matrix is None:
        pts = [start] + [t["coord"] for t in items]
        if client is not None:
            dist_matrix, _ = await road_matrix(client, pts)
        else:
            async with httpx.AsyncClient(headers=UA) as temp_client:
                dist_matrix, _ = await road_matrix(temp_client, pts)
    return cluster_and_route_sync(start, items, dist_matrix=dist_matrix)


def maps_url(c):
    return f"https://www.google.com/maps?q={c[0]:.6f},{c[1]:.6f}"


def gmaps_links(start, order, offset=0):
    """Bangun tautan Google Maps berantai (maks STOPS_PER_LINK per link) dengan offset nomor daftar."""
    links, origin, i = [], start, 0
    while i < len(order):
        chunk = order[i:i + STOPS_PER_LINK]
        dest = chunk[-1]["coord"]
        wps = "|".join(f"{t['coord'][0]:.6f},{t['coord'][1]:.6f}" for t in chunk[:-1])
        u = (
            f"https://www.google.com/maps/dir/?api=1&origin={origin[0]:.6f},{origin[1]:.6f}"
            f"&destination={dest[0]:.6f},{dest[1]:.6f}&travelmode=driving"
        )
        if wps:
            u += f"&waypoints={wps}"
        links.append((offset + i + 1, offset + i + len(chunk), u))
        origin, i = dest, i + len(chunk)
    return links


def mark_of(t):
    s = t.get("status")
    if s == "BARU":
        return "BARU "
    if s == "LAMA":
        return f"LAMA (sejak {t['since']}) "
    return ""


def date_key(x):
    try:
        return datetime.strptime(x, "%d-%m-%Y")
    except ValueError:
        return datetime.max


def _no_loc_sort_key(t):
    return (t.get("received_at") or "9999-99-99", t.get("row", 10**9), t.get("inc", ""))


def _route_km_from_matrix(start, order, pts_map, dist):
    if not order:
        return 0.0
    total_m = 0.0
    prev_idx = 0
    for t in order:
        idx = pts_map[id(t)]
        total_m += dist[prev_idx][idx]
        prev_idx = idx
    return total_m / 1000.0


def _format_ticket_entry(n, t, include_date=False, include_number=True, inc_tap=False,
                         extra_field="", with_note=False):
    """Format tiket: INC, nomor layanan, dan ODP dipisah dalam <code> agar bisa di-hold untuk disalin."""
    e = html.escape
    wa = wa_link(t)
    murl = (t.get("url") or "").strip()

    prefix = mark_of(t)
    num_part = f"{n}. " if include_number else ""
    date_part = f"({e(t['ticket_date'])}) " if include_date else ""
    inc_txt = f"/{e(t['inc'].strip())}" if inc_tap else f"<code>{e(t['inc'])}</code>"
    line1 = (
        f"{num_part}{e(prefix)}{date_part}🏠 {inc_txt} | "
        f"<code>{e(t.get('layanan') or '-')}</code> | <code>{e(t['odp'])}</code> |"
    )
    if extra_field:
        line1 += f" {e(extra_field)}"

    phone_txt = e(t["phone"])
    phone_part = f'<a href="{e(wa)}">{phone_txt}</a>' if wa else phone_txt
    line2 = f"CP : {e(t['name'])} ({phone_part})"

    lines = [line1, line2]
    if murl and murl != "-":
        lines.append(f"Lokasi : {e(murl)}")
    else:
        lines.append("Lokasi : -")
    if with_note:
        note = (t.get("note") or "").strip()
        if note:
            lines.append(f"Note : {e(note)}")
    return "\n".join(lines)


def build_report(items, start, dist_matrices=None, is_fallback=False):
    """Laporan per tanggal saat add_tiket (HTML Telegram), tiket tanpa lokasi selalu di atas."""
    e = html.escape
    dist_matrices = dist_matrices or {}
    groups = {}
    for t in items:
        groups.setdefault(t["ticket_date"], []).append(t)

    blocks = []
    for d in sorted(groups, key=date_key):
        g = groups[d]
        no_loc = sorted([t for t in g if t.get("coord") is None], key=_no_loc_sort_key)
        located = [t for t in g if t.get("coord") is not None]

        dist = dist_matrices.get(d)
        if located and dist is None:
            dist = fallback_matrix([start] + [t["coord"] for t in located])
        pts_map = {id(t): i + 1 for i, t in enumerate(located)}

        main_order, far_order, clusters_meta = route_with_clusters(start, located, dist_matrix=dist)
        far_incs = {t["inc"] for t in far_order}
        routed_all = main_order + far_order
        total_count = len(no_loc) + len(routed_all)
        total_km = _route_km_from_matrix(start, routed_all, pts_map, dist) if routed_all else 0.0
        dist_label = "(estimasi)" if is_fallback else "(jarak tempuh)"

        head_lines = [
            f"<b>{e(d)}</b> | {e(g[0]['jenis'])}",
            f"SA: {e(g[0]['sa'])} | PIC: {e(g[0]['pic'])}",
            f"Total {total_count} tiket | ±{total_km:.1f} km {dist_label}",
        ]
        if is_fallback and located:
            head_lines.append("jarak estimasi (OSRM gagal)")
        paras = ["\n".join(head_lines)]

        num = 1
        for t in no_loc:
            t["is_far"] = False
            paras.append(_format_ticket_entry(num, t, include_date=False))
            num += 1

        prev_idx = 0
        for c_idx, cl in enumerate(clusters_meta, 1):
            cl_m = 0.0
            for t in cl:
                cur_idx = pts_map[id(t)]
                cl_m += dist[prev_idx][cur_idx]
                prev_idx = cur_idx
            paras.append(f"<b>Klaster {c_idx} - {len(cl)} tiket - ±{cl_m / 1000.0:.1f} km</b>")
            for t in cl:
                t["is_far"] = t["inc"] in far_incs
                paras.append(_format_ticket_entry(num, t, include_date=False))
                num += 1

        if routed_all:
            route = ["<b>Rute sekali jalan</b>:"]
            for a_, b_, u in gmaps_links(start, routed_all, offset=len(no_loc)):
                route.append(f'• <a href="{e(u)}">Stop {a_}-{b_}</a>')
            paras.append("\n".join(route))

        blocks.append("\n\n".join(paras))
    return blocks


def ordered_tickets(items, start, dist_matrices=None, is_fallback=False):
    """Kembalikan list tiket dalam urutan tampilan: tanpa-lokasi dulu, lalu klaster terdekat."""
    dist_matrices = dist_matrices or {}
    groups = {}
    for t in items:
        groups.setdefault(t["ticket_date"], []).append(t)

    ordered = []
    for d in sorted(groups, key=date_key):
        g = groups[d]
        no_loc = sorted([t for t in g if t.get("coord") is None], key=_no_loc_sort_key)
        located = [t for t in g if t.get("coord") is not None]
        dist = dist_matrices.get(d)
        if located and dist is None:
            dist = fallback_matrix([start] + [t["coord"] for t in located])
        main_order, far_order, _ = route_with_clusters(start, located, dist_matrix=dist)
        far_incs = {t["inc"] for t in far_order}
        for t in no_loc:
            t["is_far"] = False
            ordered.append(t)
        for t in main_order + far_order:
            t["is_far"] = t["inc"] in far_incs
            ordered.append(t)
    return ordered


def format_inc_series(items):
    """Format INC dalam code block agar mudah di-hold lalu disalin di Telegram."""
    incs = [str(t.get("inc") or "").strip() for t in items]
    incs = [inc for inc in incs if inc and inc != "-"]
    return f"<code>{html.escape(chr(10).join(incs))}</code>" if incs else ""


def build_aktif_report(items, start, dist_matrix=None, is_fallback=False, order=None,
                       routing=False, total_km=None):
    """Daftar tiket aktif. Jika `order` diberikan, urutan itu yang dipakai apa adanya.

    `routing=True` menandakan urutan berasal dari jarak tempuh jalan (OSRM + OR-Tools),
    bukan garis lurus.
    """
    no_loc = sorted([t for t in items if t.get("coord") is None], key=_no_loc_sort_key)

    if order is not None:
        ordered = list(order)
    else:
        located = [t for t in items if t.get("coord") is not None]
        if located:
            if dist_matrix is None:
                dist_matrix = fallback_matrix([start] + [t["coord"] for t in located])
            located_indexed = list(enumerate(located))
            located_indexed.sort(
                key=lambda pair: (dist_matrix[0][pair[0] + 1], hav(start, pair[1]["coord"]))
            )
            ordered_located = [pair[1] for pair in located_indexed]
        else:
            ordered_located = []
        ordered = ordered_located + no_loc

    head = ""
    if total_km is not None and routing:
        head = f"<b>Rute Tiket Aktif</b> | {len(ordered)} tiket | ±{total_km:.1f} km (jarak tempuh)\n\n"

    body = "\n\n".join(
        _format_ticket_entry(i, t, include_date=False, include_number=False, with_note=True)
        for i, t in enumerate(ordered, 1)
    )
    return head + body


# ================================================================ konversi data sheet
def to_float(x):
    return float(str(x).strip().replace(",", "."))


def norm_date(s, fallback=""):
    """Terima dd-mm-yyyy, dd/mm/yyyy, yyyy-mm-dd (+jam) -> dd-mm-yyyy."""
    s = (s or "").strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        for cand in (s, s[:10]):
            try:
                return datetime.strptime(cand, fmt).strftime("%d-%m-%Y")
            except ValueError:
                pass
    return fallback


def row_to_item(a):
    """Konversi baris sheet Aktif menjadi dict item; kembalikan coord=None jika koordinat kosong."""
    coord = None
    try:
        if str(a.get("lat", "")).strip() and str(a.get("lng", "")).strip():
            coord = (to_float(a["lat"]), to_float(a["lng"]))
    except ValueError:
        coord = None
    if not coord:
        coord = extract_coord(a.get("link_maps", ""))
    since = norm_date(a.get("received_at", ""), "-")
    return {
        "inc": a["inc"], "layanan": a.get("layanan") or "-", "odp": a.get("odp") or "-",
        "name": a.get("nama") or "-", "phone": a.get("telepon") or "-",
        "ticket_date": norm_date(a.get("ticket_date", ""), since),
        "jenis": a.get("jenis") or "-", "sa": a.get("sa") or "-", "pic": a.get("pic") or "-",
        "address": a.get("alamat") or "-", "url": (a.get("link_maps") or "").strip(),
        "since": since, "coord": coord,
        "received_at": a.get("received_at") or "", "row": a.get("row", 10**9),
        "note": (a.get("note") or "").strip(),
    }


async def get_ordered_aktif_items(aktif_dict, start, client=None):
    """Kembalikan list item terurut (1..N): tiket tanpa lokasi di atas, lalu klaster terdekat."""
    items = []
    for a in aktif_dict.values():
        try:
            it = row_to_item(a)
            it["status"] = "AKTIF"
            items.append(it)
        except Exception:
            log.exception("Baris aktif gagal dibaca: %s", a.get("inc"))
    if not items:
        return []

    no_loc = sorted([t for t in items if t.get("coord") is None], key=_no_loc_sort_key)
    located = [t for t in items if t.get("coord") is not None]
    for t in no_loc:
        t["is_far"] = False

    if not located:
        return no_loc

    main_order, far_order = await cluster_and_route(start, located, client=client)
    far_incs = {t["inc"] for t in far_order}
    routed = main_order + far_order
    for t in routed:
        t["is_far"] = t["inc"] in far_incs
    return no_loc + routed


# ================================================================ pipeline
def _is_missing_contact(t):
    name = (t.get("name") or "").strip()
    phone = (t.get("phone") or "").strip()
    no_name = not name or name == "-"
    no_phone = not phone or phone == "-" or not norm_phone(phone)
    return no_name, no_phone


async def process(tickets):
    """Proses batch tiket: tangani duplikat, tiket tanpa lokasi, kendala, dan hitung rute."""
    now = datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
    today_str = datetime.now(TZ).strftime("%d-%m-%Y")
    aktif = await asyncio.to_thread(store.load_aktif)
    selesai = await asyncio.to_thread(store.load_selesai_inc)

    skipped, failed, items = [], [], []
    new_rows, updates, logs, kendala_rows = [], [], [], []
    resolve_ops = []
    seen_batch = {}
    new_row_idx_by_inc = {}
    c1, c2 = IDX["times_received"] + 1, IDX["last_seen_at"] + 1

    def make_kendala(t, jenis_kendala, detail, status="OPEN"):
        return {
            "logged_at": now,
            "ticket_date": t.get("ticket_date") or today_str,
            "inc": t.get("inc") or "-",
            "jenis_kendala": jenis_kendala,
            "detail": detail,
            "odp": t.get("odp") or "-",
            "nama": t.get("name") or "-",
            "telepon": t.get("phone") or "-",
            "layanan": t.get("layanan") or "-",
            "link_maps": t.get("url") or "-",
            "status": status,
            "resolved_at": "",
        }

    async with httpx.AsyncClient(headers=UA) as client:
        start = await get_start(client)

        for raw_t in tickets:
            t = dict(raw_t)
            try:
                if t.get("status") == "FORMAT_TIKET_RUSAK" or not t.get("inc") or t.get("inc") == "-":
                    t["inc"] = "-"
                    kendala_rows.append(
                        make_kendala(
                            t,
                            "FORMAT_TIKET_RUSAK",
                            t.get("raw_text") or "Blok tiket tanpa nomor INC",
                            status="OPEN",
                        )
                    )
                    continue

                if t["inc"] in selesai:
                    t["status"] = "SELESAI"
                    skipped.append(t)
                    logs.append([now, t["inc"], "DITOLAK_SUDAH_SELESAI", t["ticket_date"]])
                    kendala_rows.append(
                        make_kendala(
                            t,
                            "SUDAH_SELESAI",
                            "INC sudah ada di sheet Selesai, ditolak",
                            status="INFO",
                        )
                    )
                    continue

                no_name, no_phone = _is_missing_contact(t)
                if no_name or no_phone:
                    if no_name and no_phone:
                        ket_kontak = "Nama dan nomor telepon kosong"
                    elif no_name:
                        ket_kontak = "Nama pelanggan kosong"
                    else:
                        ket_kontak = "Nomor telepon kosong"
                    kendala_rows.append(make_kendala(t, "KONTAK_KOSONG", ket_kontak, status="OPEN"))

                # Duplikat di dalam satu batch input
                if t["inc"] in seen_batch:
                    prev_t = seen_batch[t["inc"]]
                    if prev_t.get("coord") is None and t.get("url"):
                        c_upg = await resolve_coord(client, t["url"])
                        if c_upg:
                            addr_upg = await reverse_geocode(client, *c_upg, t["url"])
                            prev_t["coord"] = c_upg
                            prev_t["url"] = t["url"]
                            prev_t["address"] = addr_upg or "-"
                            if not addr_upg or addr_upg == "(alamat tidak ditemukan)":
                                kendala_rows.append(
                                    make_kendala(
                                        prev_t,
                                        "ALAMAT_TIDAK_DITEMUKAN",
                                        f"Reverse geocode gagal untuk {c_upg[0]:.6f},{c_upg[1]:.6f}",
                                        status="OPEN",
                                    )
                                )
                            kendala_rows = [
                                k for k in kendala_rows
                                if not (
                                    k["inc"] == t["inc"]
                                    and k["jenis_kendala"] in ("LOKASI_KOSONG", "LOKASI_GAGAL_DIBACA")
                                )
                            ]
                            failed = [f for f in failed if f["inc"] != t["inc"]]
                            if t["inc"] in new_row_idx_by_inc:
                                r_pos = new_row_idx_by_inc[t["inc"]]
                                new_rows[r_pos][IDX["lat"]] = f"{c_upg[0]:.6f}"
                                new_rows[r_pos][IDX["lng"]] = f"{c_upg[1]:.6f}"
                                new_rows[r_pos][IDX["alamat"]] = prev_t["address"]
                                new_rows[r_pos][IDX["link_maps"]] = t["url"]

                    if t["inc"] in new_row_idx_by_inc:
                        r_pos = new_row_idx_by_inc[t["inc"]]
                        new_rows[r_pos][IDX["times_received"]] = int(new_rows[r_pos][IDX["times_received"]]) + 1
                        new_rows[r_pos][IDX["last_seen_at"]] = now
                    logs.append([now, t["inc"], "DUPLIKAT_DIABAIKAN", t["ticket_date"]])
                    continue

                # Tiket sudah ada di sheet Aktif
                if t["inc"] in aktif:
                    a = aktif[t["inc"]]
                    base = row_to_item(a)
                    upgraded_coord = None
                    if base["coord"] is None and t.get("url"):
                        upgraded_coord = await resolve_coord(client, t["url"])

                    if base["coord"] is None and upgraded_coord is not None:
                        new_addr = await reverse_geocode(client, *upgraded_coord, t["url"])
                        new_addr = new_addr or "-"
                        if new_addr == "(alamat tidak ditemukan)":
                            kendala_rows.append(
                                make_kendala(
                                    dict(base, url=t["url"]),
                                    "ALAMAT_TIDAK_DITEMUKAN",
                                    f"Reverse geocode gagal untuk {upgraded_coord[0]:.6f},{upgraded_coord[1]:.6f}",
                                    status="OPEN",
                                )
                            )
                        n_recv = int(a.get("times_received") or 1) + 1
                        updates.append({
                            "range": f"{rowcol_to_a1(a['row'], IDX['lat'] + 1)}:{rowcol_to_a1(a['row'], IDX['last_seen_at'] + 1)}",
                            "values": [[
                                f"{upgraded_coord[0]:.6f}",
                                f"{upgraded_coord[1]:.6f}",
                                new_addr,
                                t["url"],
                                n_recv,
                                now,
                            ]],
                        })
                        resolve_ops.append((t["inc"], {"LOKASI_KOSONG", "LOKASI_GAGAL_DIBACA"}))
                        logs.append([now, t["inc"], "LOKASI_DIPERBARUI", t["ticket_date"]])
                        disp = dict(
                            base,
                            coord=upgraded_coord,
                            address=new_addr,
                            url=t["url"],
                            status="LAMA",
                        )
                        items.append(disp)
                        seen_batch[t["inc"]] = disp
                    else:
                        n_recv = int(a.get("times_received") or 1) + 1
                        updates.append({
                            "range": f"{rowcol_to_a1(a['row'], c1)}:{rowcol_to_a1(a['row'], c2)}",
                            "values": [[n_recv, now]],
                        })
                        logs.append([now, t["inc"], "DUPLIKAT_DIABAIKAN", t["ticket_date"]])
                        disp = dict(base, status="LAMA")
                        if disp["coord"] is None:
                            jk = "LOKASI_GAGAL_DIBACA" if disp.get("url") else "LOKASI_KOSONG"
                            det = (
                                f"Koordinat tidak dapat dibaca dari link: {disp['url']}"
                                if disp.get("url")
                                else "Tiket tidak memiliki link lokasi"
                            )
                            kendala_rows.append(make_kendala(disp, jk, det, status="OPEN"))
                            failed.append(disp)
                        items.append(disp)
                        seen_batch[t["inc"]] = disp
                    continue

                # Tiket baru
                t["status"] = "BARU"
                t["since"] = today_str
                t["received_at"] = now
                if not t.get("url"):
                    t["coord"] = None
                    t["address"] = "-"
                    kendala_rows.append(
                        make_kendala(t, "LOKASI_KOSONG", "Tiket tidak memiliki link lokasi", status="OPEN")
                    )
                    failed.append(t)
                else:
                    c = await resolve_coord(client, t["url"])
                    t["coord"] = c
                    if not c:
                        t["address"] = "-"
                        kendala_rows.append(
                            make_kendala(
                                t,
                                "LOKASI_GAGAL_DIBACA",
                                f"Koordinat tidak dapat dibaca dari link: {t['url']}",
                                status="OPEN",
                            )
                        )
                        failed.append(t)
                    else:
                        addr = await reverse_geocode(client, *c, t["url"])
                        t["address"] = addr or "-"
                        if not addr or addr == "(alamat tidak ditemukan)":
                            kendala_rows.append(
                                make_kendala(
                                    t,
                                    "ALAMAT_TIDAK_DITEMUKAN",
                                    f"Reverse geocode gagal untuk {c[0]:.6f},{c[1]:.6f}",
                                    status="OPEN",
                                )
                            )

                lat_str = f"{t['coord'][0]:.6f}" if t["coord"] else ""
                lng_str = f"{t['coord'][1]:.6f}" if t["coord"] else ""
                new_row_idx_by_inc[t["inc"]] = len(new_rows)
                new_rows.append([
                    now, t["ticket_date"], t["inc"], t["jenis"], t["sa"], t["pic"], t["odp"],
                    t["name"], t["phone"], lat_str, lng_str,
                    t["address"] or "-", t["url"], 1, now, t["layanan"], t.get("note") or "",
                ])
                logs.append([now, t["inc"], "BARU", t["ticket_date"]])
                items.append(t)
                seen_batch[t["inc"]] = t

            except Exception as exc:
                log.exception("Exception saat memproses tiket %s", t.get("inc"))
                kendala_rows.append(
                    make_kendala(t, "ERROR_LAINNYA", f"{type(exc).__name__}: {exc}", status="OPEN")
                )
                inc_safe = t.get("inc") or "-"
                if inc_safe != "-" and inc_safe not in aktif and inc_safe not in selesai and inc_safe not in seen_batch:
                    t["status"] = "BARU"
                    t["since"] = t.get("since") or today_str
                    t["received_at"] = now
                    t["coord"] = t.get("coord")
                    t["address"] = t.get("address") or "-"
                    lat_str = f"{t['coord'][0]:.6f}" if t["coord"] else ""
                    lng_str = f"{t['coord'][1]:.6f}" if t["coord"] else ""
                    new_row_idx_by_inc[inc_safe] = len(new_rows)
                    new_rows.append([
                        now, t.get("ticket_date") or today_str, inc_safe, t.get("jenis") or "-",
                        t.get("sa") or "-", t.get("pic") or "-", t.get("odp") or "-",
                        t.get("name") or "-", t.get("phone") or "-", lat_str, lng_str,
                        t["address"], t.get("url") or "", 1, now, t.get("layanan") or "-",
                        t.get("note") or "",
                    ])
                    logs.append([now, inc_safe, "BARU", t.get("ticket_date") or today_str])
                    items.append(t)
                    seen_batch[inc_safe] = t

        groups = {}
        for t in items:
            groups.setdefault(t["ticket_date"], []).append(t)
        dist_matrices = {}
        any_fallback = False
        for d, g in groups.items():
            located_g = [t for t in g if t.get("coord") is not None]
            if located_g:
                pts = [start] + [t["coord"] for t in located_g]
                dm, fb = await road_matrix(client, pts)
                dist_matrices[d] = dm
                if fb:
                    any_fallback = True

    await asyncio.to_thread(store.save, new_rows, updates, logs)
    await asyncio.to_thread(store.add_kendala, kendala_rows)
    for r_inc, r_jenis in resolve_ops:
        await asyncio.to_thread(store.resolve_kendala, r_inc, r_jenis, now)

    open_kendala = [k for k in kendala_rows if k.get("status") == "OPEN"]
    ordered = ordered_tickets(items, start, dist_matrices=dist_matrices, is_fallback=any_fallback)
    return ordered, items, skipped, failed, open_kendala


# ================================================================ Telegram UI
MENU_ADD = "Add Tiket"
MENU_CLOSE = "Close Ticket"
MENU_AKTIF = "Tiket Aktif"
MENU_RE = "^(" + "|".join(re.escape(x) for x in (MENU_ADD, MENU_CLOSE, MENU_AKTIF)) + ")$"
MAIN_KB = ReplyKeyboardMarkup(
    [
        [MENU_ADD, MENU_CLOSE],
        [KeyboardButton(MENU_AKTIF, request_location=True)],
    ],
    resize_keyboard=True,
)
LOC_KB = ReplyKeyboardMarkup(
    [[KeyboardButton("Kirim Lokasi Saat Ini", request_location=True)], ["Batal"]],
    resize_keyboard=True,
    one_time_keyboard=True,
)
U = filters.User(user_id=ALLOWED)
ADD_CONFIRM, ADD_WAIT, CLOSE_WAIT = range(3)
INC_CMD_RE = r"(?i)^/INC\d+"


def _split_plain_segment(text, limit):
    """Potong teks biasa yang panjang tanpa mengirim bagian di atas batas Telegram."""
    while len(text) > limit:
        cut = max(text.rfind("\n", 0, limit), text.rfind(" ", 0, limit))
        if cut <= 0:
            cut = limit
        yield text[:cut].rstrip()
        text = text[cut:].lstrip()
    if text:
        yield text


def split_text(text, limit=3900, html_mode=False, max_entities=80):
    def size(x):
        # Hitung panjang RAW (termasuk URL di dalam <a href="...">). Sebelumnya tag
        # dihapus, sehingga href wa.me yang sangat panjang tidak terhitung dan pesan
        # melebihi 4096 karakter -> "message is too long / entities too long".
        return len(x)

    def ents(x):
        return len(re.findall(r"<(?:a|b|code)[ >]", x)) if html_mode else 0

    def fits(x):
        return size(x) <= limit and ents(x) <= max_entities

    # Laporan HTML dibangun per tiket/paragraf, jadi jangan memotong tag HTML di tengah.
    chunks, buf = [], ""
    for para in (p for p in text.split("\n\n") if p.strip()):
        cand = f"{buf}\n\n{para}" if buf else para
        if fits(cand):
            buf = cand
            continue
        if buf:
            chunks.append(buf)
        buf = ""
        if fits(para):
            buf = para
            continue
        for line in para.split("\n"):
            if not fits(line):
                if html_mode:
                    raise ValueError("Satu baris laporan HTML melebihi batas Telegram")
                chunks.extend(_split_plain_segment(line, limit))
                continue
            cand = f"{buf}\n{line}" if buf else line
            if not fits(cand) and buf:
                chunks.append(buf)
                buf = line
            else:
                buf = cand
    if buf.strip():
        chunks.append(buf)
    return chunks


async def send_long(msg, text, html_mode=False, **kw):
    pm = ParseMode.HTML if html_mode else None
    chunks = split_text(text, html_mode=html_mode)
    for i, c in enumerate(chunks):
        try:
            await msg.reply_text(
                c, parse_mode=pm, disable_web_page_preview=True,
                **(kw if i == len(chunks) - 1 else {}),
            )
        except RetryAfter as exc:
            # Telegram membatasi laju kirim (~20 pesan/menit per chat). Tunggu
            # sesuai anjuran server lalu kirim ulang potongan yang sama.
            wait = float(getattr(exc.retry_after, "total_seconds", lambda: 1)()) + 1.0
            log.warning("Flood control Telegram saat kirim daftar: tunggu %.0fs", wait)
            await asyncio.sleep(min(wait, 60.0))
            await msg.reply_text(
                c, parse_mode=pm, disable_web_page_preview=True,
                **(kw if i == len(chunks) - 1 else {}),
            )


async def cmd_moban_config(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Template laporan moban config (diganti ONT premium open all port)."""
    text = (
        "/moban#config#MJP\n"
        "tiket : \n"
        "no layanan : \n"
        "sn ont lama : \n"
        "sn ont baru : \n"
        "Keluhan : Moban config ganti ont premium open all port (inet, IPTV, VOIP jika ada)\n"
        f"teknisi & cp : Jatmiko 08212221350"
    )
    await update.effective_message.reply_text(text)


async def cmd_bon_ont(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Template permintaan material (bon) ONT premium."""
    bulan_id = (
        "Januari", "Februari", "Maret", "April", "Mei", "Juni",
        "Juli", "Agustus", "September", "Oktober", "November", "Desember",
    )
    now = datetime.now(TZ)
    tanggal = f"{now.day} {bulan_id[now.month - 1]} {now.year}"
    text = (
        "moban req material\n"
        "Nama Teknisi: JATMIKO\n"
        f"NIK : {PETUGAS_NIK}\n"
        f"Tanggal Ambil : {tanggal}\n\n"
        "5 pcs ont premium"
    )
    await update.effective_message.reply_text(text)


async def cmd_create_ba(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Placeholder: belum ada output (akan diisi kemudian)."""
    return


async def cmd_add_note(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/add_note <nomor_internet> <keterangan> - tambah/timpa note tiket aktif."""
    msg = update.effective_message
    args = ctx.args or []
    if len(args) < 2:
        await msg.reply_text(
            "Format: /add_note <nomor internet> <keterangan>\n\n"
            "Contoh:\n/add_note 142410352780 rumah cat biru, pagar hitam\n\n"
            "Nomor internet = angka 14xxx di antara INC dan ODP pada tiket.",
            reply_markup=MAIN_KB,
        )
        return

    ident = args[0].strip()
    note = " ".join(args[1:]).strip()

    if not re.fullmatch(r"\d{8,16}", ident):
        await msg.reply_text(
            f"Nomor internet '{ident}' tidak valid.\n"
            "Harus berupa 8-16 digit angka (contoh 142410352780).",
            reply_markup=MAIN_KB,
        )
        return
    if not ident.startswith("14"):
        await msg.reply_text(
            f"Nomor '{ident}' bukan nomor internet IndiHome (biasanya diawali 14).",
            reply_markup=MAIN_KB,
        )
        return
    if not note:
        await msg.reply_text("Keterangan note tidak boleh kosong.", reply_markup=MAIN_KB)
        return

    try:
        aktif = await asyncio.to_thread(store.load_aktif)
    except Exception as e:
        log.exception("load aktif gagal saat add_note")
        await msg.reply_text(f"Gagal membaca tiket aktif: {e}", reply_markup=MAIN_KB)
        return

    target = None
    for a in aktif.values():
        if str(a.get("layanan") or "").strip() == ident:
            target = a
            break

    if not target:
        await msg.reply_text(
            f"Nomor {ident} tidak ditemukan di tiket aktif.\n"
            f"Total tiket aktif yang diperiksa: {len(aktif)}.\n\n"
            "Pastikan nomor layanannya benar, atau tiket sudah ditutup.",
            reply_markup=MAIN_KB,
        )
        return

    try:
        await asyncio.to_thread(store.set_note, target["inc"], note)
    except Exception as e:
        log.exception("gagal menyimpan note")
        await msg.reply_text(f"Gagal menyimpan note: {e}", reply_markup=MAIN_KB)
        return

    item = row_to_item(dict(target, note=note))
    await msg.reply_text(
        "Note disimpan.\n\n" + _format_ticket_entry(
            1, item, include_date=False, include_number=False, with_note=True
        ),
        parse_mode=ParseMode.HTML,
        disable_web_page_preview=True,
        reply_markup=MAIN_KB,
    )


async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Bot Tiket Home Survey\n\n"
        "/add_tiket - input tiket baru\n"
        "/aktif - daftar tiket aktif + rute\n"
        "/close_ticket - tutup tiket (tap INC)\n"
        "/add_note - tambah catatan pada tiket aktif\n"
        "/moban_config - template moban config ganti ONT\n"
        "/bon_ont - template bon permintaan material ONT\n"
        "/create_ba - (kosong)",
        reply_markup=MAIN_KB,
    )


async def add_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["buf"] = []
    ctx.user_data["raw_input_parts"] = []
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("Ya, lanjut", callback_data="add_yes"),
        InlineKeyboardButton("Batal", callback_data="cancel"),
    ]])
    await update.message.reply_text(f"Input tiket baru (maks. {MAX_TICKETS} tiket). Lanjutkan?", reply_markup=kb)
    return ADD_CONFIRM


async def add_yes(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    await q.edit_message_text(
        f"Paste tiketnya sekarang (maks. {MAX_TICKETS} tiket).\n\n"
        "Telegram membatasi pesan teks sampai 4096 karakter. Untuk satu input yang lebih panjang, "
        "unggah sebagai dokumen .txt UTF-8 (maks. 1 MB), lalu tekan Proses."
    )
    return ADD_WAIT


async def send_input_txt_backup(message, ctx, ticket_count):
    """Kirim salinan .txt otomatis saat input berisi lebih dari 20 tiket."""
    raw_parts = ctx.user_data.get("raw_input_parts", [])
    if ticket_count <= 20 or not raw_parts or ctx.user_data.get("input_txt_ticket_count") == ticket_count:
        return
    content = "\n\n".join(raw_parts).encode("utf-8")
    document = io.BytesIO(content)
    document.name = "input_tiket_lebih_dari_20.txt"
    await message.reply_document(
        document=document,
        filename=document.name,
        caption=(
            f"Backup input {ticket_count} tiket. File .txt ini dibuat otomatis karena jumlah tiket "
            "lebih dari 20; simpan atau teruskan kembali bila diperlukan."
        ),
    )
    ctx.user_data["input_txt_ticket_count"] = ticket_count


async def _add_ticket_text(message, ctx, text):
    """Tambahkan tiket dari teks chat atau isi dokumen .txt ke buffer percakapan."""
    if len(text) > MAX_INPUT_CHARS:
        await message.reply_text(
            f"Input terlalu besar ({len(text):,} karakter). Batas dokumen adalah {MAX_INPUT_CHARS:,} karakter."
        )
        return ADD_WAIT

    today = datetime.now(TZ).strftime("%d-%m-%Y")
    tickets = parse_input(text, today)
    if not tickets:
        await message.reply_text("Tiket tidak terbaca. Pastikan ada blok tiket (INC...).")
        return ADD_WAIT

    buf = ctx.user_data.setdefault("buf", [])
    ctx.user_data.setdefault("raw_input_parts", []).append(text)
    seen = {t["inc"] for t in buf if t.get("inc") and t.get("inc") != "-"}
    added = 0
    for t in tickets:
        inc = t.get("inc") or "-"
        if inc != "-" and inc in seen:
            continue
        if len(buf) >= MAX_TICKETS:
            break
        buf.append(t)
        if inc != "-":
            seen.add(inc)
        added += 1

    await send_input_txt_backup(message, ctx, len(buf))
    full = " Batas maksimal tercapai." if len(buf) >= MAX_TICKETS else ""
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("Proses", callback_data="add_process"),
        InlineKeyboardButton("Batal", callback_data="cancel"),
    ]])
    await message.reply_text(
        f"Diterima {added} tiket (total {len(buf)}/{MAX_TICKETS}).{full}\n\n"
        "Kirim lagi, unggah file .txt untuk input di atas 4096 karakter, atau tekan Proses.",
        reply_markup=kb,
    )
    return ADD_WAIT


async def add_receive(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    return await _add_ticket_text(update.message, ctx, update.message.text or "")


async def add_receive_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Terima .txt agar satu input dapat melewati batas 4096 karakter pesan Telegram."""
    message = update.message
    document = message.document
    if not document:
        return ADD_WAIT
    if document.file_size and document.file_size > MAX_INPUT_CHARS:
        await message.reply_text(
            f"File terlalu besar ({document.file_size:,} byte). Batas file .txt adalah {MAX_INPUT_CHARS:,} byte."
        )
        return ADD_WAIT
    try:
        raw = await (await document.get_file()).download_as_bytearray()
        text = bytes(raw).decode("utf-8-sig")
    except UnicodeDecodeError:
        await message.reply_text("File harus berformat .txt UTF-8.")
        return ADD_WAIT
    except Exception:
        log.exception("Gagal membaca dokumen tiket")
        await message.reply_text("File tiket gagal dibaca. Coba unggah ulang sebagai .txt.")
        return ADD_WAIT
    return await _add_ticket_text(message, ctx, text)


async def add_process(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    buf = ctx.user_data.pop("buf", [])
    ctx.user_data.pop("raw_input_parts", None)
    ctx.user_data.pop("input_txt_ticket_count", None)
    if not buf:
        await q.edit_message_text("Belum ada tiket. Gunakan /add_tiket lagi.")
        return ConversationHandler.END
    await q.edit_message_text(f"Memproses {len(buf)} tiket (pencarian alamat & rute OSRM)...")
    try:
        ordered, items, skipped, failed, open_kendala = await process(buf)
    except Exception as e:
        log.exception("process gagal")
        await q.message.reply_text(f"Error: {e}", reply_markup=MAIN_KB)
        return ConversationHandler.END

    await asyncio.to_thread(append_antrian, items)

    n_baru = sum(t["status"] == "BARU" for t in items)
    n_lama = sum(t["status"] == "LAMA" for t in items)
    n_noloc = sum(t.get("coord") is None for t in items)
    await q.message.reply_text(
        "Selesai diproses\n\n"
        f"Baru: {n_baru} | Sudah aktif (duplikat diabaikan): {n_lama}\n"
        f"Tanpa lokasi (di urutan atas): {n_noloc}\n"
        f"Kendala dicatat: {len(open_kendala)}\n"
        f"Sudah selesai (dilewati): {len(skipped)}"
    )
    for n, t in enumerate(ordered, 1):
        await send_long(q.message, _format_ticket_entry(n, t), html_mode=True)

    extra = []
    if skipped:
        extra.append("\n".join(
            ["Sudah pernah selesai (tidak diproses):"] + [f"- {t['inc']}" for t in skipped]
        ))
    if failed:
        extra.append("\n".join(
            ["Tiket tanpa koordinat (sudah ditaruh paling atas & dicatat sebagai kendala):"]
            + [f"- {t['inc']} | {t['name']} ({t['phone']})" for t in failed]
        ))
    if open_kendala:
        extra.append("\n".join(
            ["Rincian kendala OPEN:"]
            + [f"- {k['inc']} [{k['jenis_kendala']}]: {k['detail']}" for k in open_kendala]
        ))
    if extra:
        await send_long(q.message, "\n\n".join(extra))
    await q.message.reply_text("Data tersimpan di spreadsheet.", reply_markup=MAIN_KB)
    return ConversationHandler.END


# ---- close ticket
def _format_close_list(order):
    parts = []
    for n, t in enumerate(order, 1):
        parts.append(_format_ticket_entry(n, t, include_date=False, inc_tap=True))
    return "\n\n".join(parts)


async def close_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        aktif = await asyncio.to_thread(store.load_aktif)
    except Exception as e:
        log.exception("load aktif gagal")
        await update.message.reply_text(f"Error: {e}", reply_markup=MAIN_KB)
        return ConversationHandler.END
    if not aktif:
        await update.message.reply_text("Tidak ada tiket aktif.", reply_markup=MAIN_KB)
        return ConversationHandler.END

    order = []
    try:
        async with httpx.AsyncClient(headers=UA) as client:
            start = await get_start(client)
            order = await get_ordered_aktif_items(aktif, start, client=client)
    except Exception:
        log.exception("gagal mengurutkan daftar close_ticket, fallback tanggal")

    await update.message.reply_text(
        f"{len(aktif)} tiket aktif (tanpa lokasi paling atas, dilanjut rute OSRM)\n\n"
        "Tap INC berwarna biru untuk menutup tiket, atau ketik nomor INC manual "
        "(boleh banyak).\n\nBatal: /cancel"
    )
    if order:
        await send_long(update.message, _format_close_list(order), html_mode=True)
    else:
        groups = {}
        for a in aktif.values():
            d = norm_date(a["ticket_date"], norm_date(a["received_at"], "-"))
            groups.setdefault(d, []).append(a)
        parts = []
        for d in sorted(groups, key=date_key):
            parts.append(f"{d}")
            for a in groups[d]:
                parts.append(f"/{a['inc'].strip()}\n{a['nama'] or '-'} | {a['odp'] or '-'}")
        await send_long(update.message, "\n\n".join(parts))
    return CLOSE_WAIT


async def close_receive(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    incs = list(dict.fromkeys(re.findall(r"INC\d+", update.message.text.upper())))
    if not incs:
        await update.message.reply_text("Format INC tidak dikenali. Contoh: INC53101831")
        return CLOSE_WAIT
    now = datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
    try:
        aktif_now = await asyncio.to_thread(store.load_aktif)
        addr_overrides = {}
        start = None
        next_order = []
        async with httpx.AsyncClient(headers=UA) as client:
            try:
                start = await get_start(client)
            except Exception:
                pass
            for inc in incs:
                if inc not in aktif_now:
                    continue
                row = aktif_now[inc]
                if needs_full_address(row.get("alamat", "")):
                    coord = None
                    try:
                        if str(row.get("lat", "")).strip() and str(row.get("lng", "")).strip():
                            coord = (to_float(row["lat"]), to_float(row["lng"]))
                    except ValueError:
                        coord = None
                    if not coord:
                        coord = await resolve_coord(client, row.get("link_maps", ""))
                    if coord:
                        full_addr = await reverse_geocode(client, *coord, row.get("link_maps", ""))
                        if full_addr and full_addr != "(alamat tidak ditemukan)":
                            addr_overrides[inc] = full_addr

            found, missing, sisa_aktif = await asyncio.to_thread(store.close, incs, now, addr_overrides)
            if found:
                await asyncio.to_thread(mark_antrian_status, [d["inc"] for d in found], "SELESAI")
            if sisa_aktif and start:
                next_order = await get_ordered_aktif_items(sisa_aktif, start, client=client)
    except Exception as e:
        log.exception("close gagal")
        await update.message.reply_text(f"Error: {e}", reply_markup=MAIN_KB)
        return ConversationHandler.END

    status = []
    if found:
        msg_done = f"{', '.join(d['inc'] for d in found)} dipindah ke tab Selesai.\nSisa tiket aktif: {len(sisa_aktif)}"
        if next_order:
            nxt = next_order[0]
            msg_done += f"\n\nLanjut #1 berikutnya: /{nxt['inc']} — {nxt['name']}"
        status.append(msg_done)
    if missing:
        status.append("Tidak ada di tiket aktif: " + ", ".join(missing))
    await update.message.reply_text("\n\n".join(status), reply_markup=MAIN_KB)

    for d in found:
        await update.message.reply_text(format_wilayah_address(d.get("alamat", "")))
        await update.message.reply_text(close_template(d))
    return ConversationHandler.END


# ---- batal
async def cancel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data.pop("buf", None)
    ctx.user_data.pop("raw_input_parts", None)
    ctx.user_data.pop("input_txt_ticket_count", None)
    await update.effective_message.reply_text("Dibatalkan.", reply_markup=MAIN_KB)
    return ConversationHandler.END


async def cancel_cb(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    ctx.user_data.pop("buf", None)
    ctx.user_data.pop("raw_input_parts", None)
    ctx.user_data.pop("input_txt_ticket_count", None)
    await q.edit_message_text("Dibatalkan.")
    return ConversationHandler.END


# ---- tiket aktif
async def show_aktif(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(
        "Aktifkan dan kirim lokasi saat ini:",
        reply_markup=LOC_KB,
    )


async def show_aktif_by_location(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    msg = update.effective_message
    loc = msg.location if msg else None
    if not loc:
        await msg.reply_text("Lokasi tidak terbaca. Aktifkan lokasi lalu coba lagi.", reply_markup=MAIN_KB)
        return
    start = (loc.latitude, loc.longitude)
    try:
        aktif = await asyncio.to_thread(store.load_aktif)
        if not aktif:
            await msg.reply_text("Tidak ada tiket aktif.", reply_markup=MAIN_KB)
            return
        items = []
        for a in aktif.values():
            it = row_to_item(a)
            it["status"] = "AKTIF"
            items.append(it)

        no_loc = sorted([t for t in items if t.get("coord") is None], key=_no_loc_sort_key)
        located = [t for t in items if t.get("coord") is not None]

        if not located:
            await send_long(
                msg,
                build_aktif_report(items, start, order=no_loc, is_fallback=False),
                html_mode=True,
                reply_markup=MAIN_KB,
            )
            return

        async with httpx.AsyncClient(headers=UA) as client:
            pts = [start] + [t["coord"] for t in located]
            cache = await asyncio.to_thread(store.load_jarak)
            try:
                dist, _dur = await compute_travel_matrix(
                    client, pts, cache=cache, persist=store.save_jarak_rows
                )
            except RoutingError as exc:
                log.error("Routing gagal: %s", exc)
                await msg.reply_text(
                    "Routing gagal, rute tidak bisa dihitung.\n"
                    f"Detail: {exc}\n\n"
                    "Perbaiki koneksi ke layanan routing lalu kirim lokasi lagi. "
                    "Bot tidak memakai jarak garis lurus sebagai pengganti.",
                    reply_markup=MAIN_KB,
                )
                return

            clusters = await asyncio.to_thread(build_clusters, located, dist)
            ordered_located, _groups = await asyncio.to_thread(plan_route, located, dist, clusters)
            total_km = route_km([located.index(t) for t in ordered_located], dist)

        await send_long(
            msg,
            build_aktif_report(
                items, start, order=ordered_located + no_loc,
                is_fallback=False, routing=True, total_km=total_km,
            ),
            html_mode=True,
            reply_markup=MAIN_KB,
        )
    except Exception as e:
        log.exception("aktif gagal")
        await msg.reply_text(f"Error /aktif: {e}", reply_markup=MAIN_KB)


# ---- kendala
async def on_error(update, ctx: ContextTypes.DEFAULT_TYPE):
    log.error("Unhandled error", exc_info=ctx.error)
    if isinstance(update, Update) and update.effective_message:
        try:
            await update.effective_message.reply_text(f"Error: {ctx.error}")
        except Exception:
            pass


async def post_init(app: Application):
    try:
        await app.bot.set_my_commands([
            BotCommand("start", "Menu utama bot"),
            BotCommand("add_tiket", "Input tiket baru"),
            BotCommand("aktif", "Daftar tiket aktif & rute OSRM"),
            BotCommand("close_ticket", "Tutup tiket (tap INC)"),
            BotCommand("add_note", "Tambah catatan pada tiket aktif"),
            BotCommand("moban_config", "Template moban config ganti ONT"),
            BotCommand("bon_ont", "Template bon permintaan material ONT"),
            BotCommand("create_ba", "(kosong)"),
            BotCommand("cancel", "Batalkan proses saat ini"),
        ])
    except Exception as exc:
        # Menu command hanya pelengkap tampilan. Kalau Telegram menolak,
        # bot tidak boleh ikut mati — cukup dicatat di log.
        log.warning("set_my_commands gagal (bot tetap jalan): %s", exc)


def _build_application():
    global store
    store = Store()
    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .connect_timeout(20)
        .read_timeout(30)
        .pool_timeout(20)
        .get_updates_connect_timeout(20)
        .get_updates_read_timeout(40)
        .post_init(post_init)
        .build()
    )

    non_menu_text = U & filters.TEXT & ~filters.COMMAND & ~filters.Regex(MENU_RE)
    conv = ConversationHandler(
        entry_points=[
            CommandHandler("add_tiket", add_start, filters=U),
            MessageHandler(U & filters.Regex(f"^{re.escape(MENU_ADD)}$"), add_start),
            CommandHandler("close_ticket", close_start, filters=U),
            MessageHandler(U & filters.Regex(f"^{re.escape(MENU_CLOSE)}$"), close_start),
        ],
        states={
            ADD_CONFIRM: [
                CallbackQueryHandler(add_yes, pattern="^add_yes$"),
                CallbackQueryHandler(cancel_cb, pattern="^cancel$"),
            ],
            ADD_WAIT: [
                MessageHandler(U & filters.Document.FileExtension("txt"), add_receive_document),
                MessageHandler(non_menu_text, add_receive),
                CallbackQueryHandler(add_process, pattern="^add_process$"),
                CallbackQueryHandler(cancel_cb, pattern="^cancel$"),
            ],
            CLOSE_WAIT: [
                MessageHandler(U & filters.Regex(INC_CMD_RE), close_receive),
                MessageHandler(non_menu_text, close_receive),
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel, filters=U)],
        allow_reentry=True,
    )
    app.add_handler(conv)
    app.add_handler(MessageHandler(U & filters.Regex(INC_CMD_RE), close_receive))
    app.add_handler(CommandHandler("start", cmd_start, filters=U))
    app.add_handler(CommandHandler("aktif", show_aktif, filters=U))
    app.add_handler(MessageHandler(U & filters.Regex(f"^{re.escape(MENU_AKTIF)}$"), show_aktif))
    app.add_handler(MessageHandler(U & filters.LOCATION, show_aktif_by_location))
    app.add_handler(MessageHandler(U & filters.Regex("^Batal$"), cancel))
    app.add_handler(CommandHandler("add_note", cmd_add_note, filters=U))
    app.add_handler(CommandHandler("moban_config", cmd_moban_config, filters=U))
    app.add_handler(CommandHandler("bon_ont", cmd_bon_ont, filters=U))
    app.add_handler(CommandHandler("create_ba", cmd_create_ba, filters=U))
    app.add_error_handler(on_error)
    return app


def main():
    """Jalankan bot dengan auto-restart yang tahan banting.

    Aman dipanggil dari thread Streamlit: event loop dibuat baru di setiap
    percobaan (run_polling menutup loop miliknya saat selesai, sehingga
    memakai ulang loop yang sama akan langsung gagal "Event loop is closed").
    """
    attempt = 0
    while True:
        started = time.monotonic()
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        try:
            app = _build_application()
            app.run_polling(stop_signals=None, bootstrap_retries=-1)
            log.warning("Polling berhenti tanpa exception — bot dijalankan ulang.")
        except (KeyboardInterrupt, SystemExit):
            log.info("Bot dihentikan manual.")
            return
        except Exception as exc:
            attempt += 1
            log.error("Bot crash (attempt %s): %s: %s", attempt, type(exc).__name__, exc)
        finally:
            try:
                if not loop.is_closed():
                    loop.close()
            except Exception:
                pass
            try:
                asyncio.set_event_loop(None)
            except Exception:
                pass

        # Kalau bot sempat jalan lama sebelum crash, mulai hitungan backoff dari awal.
        if time.monotonic() - started > 60:
            attempt = 0
        time.sleep(min(30, max(2, 2 ** min(attempt, 4))))


def _is_streamlit_runtime():
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False


if __name__ == "__main__":
    if _is_streamlit_runtime():
        import streamlit as st

        @st.cache_resource
        def _start_bot_daemon():
            t = threading.Thread(target=main, daemon=True, name="telegram-bot-polling")
            t.start()
            return t

        _start_bot_daemon()
        st.set_page_config(page_title="Homeconnect Bot")
        st.title("Homeconnect Telegram Bot")
        st.success("Status: Aktif & berjalan di latar belakang.")
    else:
        main()