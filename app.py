import hashlib
import hmac
import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import psycopg2
import requests
from flask import (
    Flask,
    jsonify,
    redirect,
    render_template_string,
    request,
    send_file,
    session,
    url_for,
)
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
WIB = timezone(timedelta(hours=7))

FONNTE_TOKEN = os.environ.get("FONNTE_TOKEN", "").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
PUBLIC_APP_URL = os.environ.get("PUBLIC_APP_URL", "https://kas-kelas-sife006.onrender.com").rstrip("/")
ADMIN_WEB_PIN = os.environ.get("ADMIN_WEB_PIN", "170202").strip()

app.secret_key = (
    os.environ.get("SECRET_KEY", "").strip()
    or hashlib.sha256(f"{ADMIN_WEB_PIN}:{DATABASE_URL}:kas01sife006".encode("utf-8")).hexdigest()
)
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
)

DEFAULT_ADMINS = [
    ("6285797350344", "Franda"),
    ("6285707350344", "Franda (Alt)"),
    ("6281399685194", "Airin"),
    ("6289503008446", "Viola"),
    ("6281297224294", "Tatag"),
    ("6285117130048", "Bot Kas Kelas"),
]
BOT_PREFIXES = (
    "📚 *BOT KAS", "📊 *REKAPITULASI", "📊 *Laporan Kas", "📊 *Ringkasan Kas",
    "✅ *Kas Masuk", "✅ *Checklist", "✅ Admin", "🗑️", "💸 *Pengeluaran",
    "📝 Catatan", "👤 *STATUS KAS", "📋 *BELUM LUNAS", "🧾 *DAFTAR",
    "🪪 *IDENTITAS", "👮 *DAFTAR ADMIN", "⏳ Menyusun", "📊 *Laporan Kas Kelas",
)
ENV_ADMINS = {
    ("62" + d[1:] if d.startswith("0") else d)
    for raw in os.environ.get("EXTRA_ADMIN_NUMBERS", "").split(",")
    if (d := re.sub(r"\D", "", raw))
}
SEMESTERS_META = [
    ("S1", "Jul–Des 2026", ["JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]),
    ("S2", "Jan–Jun 2027", ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI"]),
    ("S3", "Jul–Des 2027", ["JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]),
    ("S4", "Jan–Jun 2028", ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI"]),
    ("S5", "Jul–Des 2028", ["JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]),
    ("S6", "Jan–Jun 2029", ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI"]),
    ("S7", "Jul–Des 2029", ["JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]),
    ("S8", "Jan–Jun 2030", ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI"]),
]
SEMESTER_MAP = {c: (p, m) for c, p, m in SEMESTERS_META}
MONTH_NAMES = [
    "", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI",
    "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER",
]
MONTH_ALIASES = {
    "jan": "JANUARI", "januari": "JANUARI", "january": "JANUARI",
    "feb": "FEBRUARI", "februari": "FEBRUARI", "february": "FEBRUARI",
    "mar": "MARET", "maret": "MARET", "march": "MARET",
    "apr": "APRIL", "april": "APRIL", "mei": "MEI", "may": "MEI",
    "jun": "JUNI", "juni": "JUNI", "june": "JUNI",
    "jul": "JULI", "juli": "JULI", "july": "JULI",
    "agu": "AGUSTUS", "ags": "AGUSTUS", "agustus": "AGUSTUS", "august": "AGUSTUS",
    "sep": "SEPTEMBER", "sept": "SEPTEMBER", "september": "SEPTEMBER",
    "okt": "OKTOBER", "oct": "OKTOBER", "oktober": "OKTOBER", "october": "OKTOBER",
    "nov": "NOVEMBER", "november": "NOVEMBER",
    "des": "DESEMBER", "dec": "DESEMBER", "desember": "DESEMBER", "december": "DESEMBER",
}

STUDENTS_SEED = [
    (1, "AGIL ROSADI", ""), (2, "AHMAD RAFIDIN ALTAF", ""), (3, "AIRIN AULIA RACHMAN", ""),
    (4, "ARIF JAKSANA TELAUMBANUA", ""), (5, "DAFFA RIJA MULYANA", ""), (6, "FEYHAN ALEA AKBAR ZULFIKAR", ""),
    (7, "FITRI AMELIA", ""), (8, "FRANDA TEUNGKU MANDELLA", ""), (9, "GHATAN ARYA WINDANA", ""),
    (10, "JAELANI", ""), (11, "KEYSIA VRISILIA SIBURIAN", ""), (12, "M. RAYHAN REVOLI INDRATA", ""),
    (13, "MAURIC PAHLAN MAULANA", ""), (14, "MIKAIL AHZAMI PUTRA SYAHRUDIN", ""), (15, "MOHAMAD ILYAS ISKANDAR", ""),
    (16, "MUHAMMAD FAREL ARDIANTO", ""), (17, "MUHAMMAD REVALL DANIEL AKBAR", ""), (18, "MUHAMMAD RISQI MUCHTAR", ""),
    (19, "MUHAMMAD RUNFAI MAULANA", ""), (20, "MUTIARA DWI NURAZIZAH", ""), (21, "NABILA MALA HAPSARI", ""),
    (22, "NADIA CHARISMA LUTFI", ""), (23, "NADIA SALSABILA", ""), (24, "PANDYA NUGRAHA PRATAMA", ""),
    (25, "PARAS NURRFELIZIA", ""), (26, "RAINELDIS MOA", ""), (27, "RASYIFA ALFANDIO ARROSYID", ""),
    (28, "RENDI SAFTIAWAN", ""), (29, "RIZKI ARYA RACHMAN", ""), (30, "SAID SAEFUDIN", ""),
    (31, "TATAG WAHYUDI SHUTARTO", ""), (32, "VIOLA NUR KHOLIDAH", ""), (33, "WAFA IHDY FAUZAN", ""),
    (34, "YERIKHO CAESAR", ""), (35, "YUDHA APRIANSAH", ""),
]
INITIAL_IURAN = [
    (1,"S1","SEPTEMBER",30000),(1,"S1","OKTOBER",10000),(2,"S1","SEPTEMBER",30000),(2,"S1","OKTOBER",10000),(2,"S1","NOVEMBER",10000),
    (3,"S1","SEPTEMBER",30000),(3,"S1","OKTOBER",10000),(3,"S1","NOVEMBER",10000),(3,"S1","DESEMBER",10000),(4,"S1","SEPTEMBER",30000),
    (4,"S1","OKTOBER",10000),(5,"S1","SEPTEMBER",30000),(5,"S1","OKTOBER",10000),(5,"S1","NOVEMBER",10000),(6,"S1","SEPTEMBER",30000),
    (6,"S1","OKTOBER",10000),(6,"S1","NOVEMBER",10000),(6,"S1","DESEMBER",10000),(7,"S1","SEPTEMBER",30000),(7,"S1","OKTOBER",10000),
    (8,"S1","SEPTEMBER",30000),(8,"S1","OKTOBER",10000),(8,"S1","NOVEMBER",10000),(8,"S1","DESEMBER",10000),(9,"S1","SEPTEMBER",30000),
    (10,"S1","SEPTEMBER",30000),(10,"S1","OKTOBER",10000),(10,"S1","NOVEMBER",10000),(11,"S1","SEPTEMBER",30000),(11,"S1","OKTOBER",10000),
    (11,"S1","NOVEMBER",10000),(12,"S1","SEPTEMBER",30000),(12,"S1","OKTOBER",10000),(12,"S1","NOVEMBER",10000),(13,"S1","SEPTEMBER",30000),
    (13,"S1","OKTOBER",10000),(13,"S1","NOVEMBER",10000),(14,"S1","SEPTEMBER",30000),(14,"S1","OKTOBER",10000),(14,"S1","NOVEMBER",10000),
    (15,"S1","SEPTEMBER",30000),(15,"S1","OKTOBER",10000),(15,"S1","NOVEMBER",10000),(17,"S1","OKTOBER",10000),(18,"S1","SEPTEMBER",30000),
    (18,"S1","OKTOBER",10000),(18,"S1","NOVEMBER",10000),(19,"S1","SEPTEMBER",30000),(19,"S1","OKTOBER",10000),(19,"S1","NOVEMBER",10000),
    (20,"S1","SEPTEMBER",30000),(20,"S1","OKTOBER",10000),(21,"S1","SEPTEMBER",30000),(21,"S1","OKTOBER",10000),(21,"S1","NOVEMBER",10000),
    (22,"S1","SEPTEMBER",30000),(22,"S1","OKTOBER",10000),(23,"S1","SEPTEMBER",30000),(23,"S1","OKTOBER",10000),(24,"S1","SEPTEMBER",30000),
    (25,"S1","SEPTEMBER",30000),(25,"S1","OKTOBER",10000),(25,"S1","NOVEMBER",10000),(26,"S1","SEPTEMBER",30000),(26,"S1","OKTOBER",10000),
    (26,"S1","NOVEMBER",10000),(27,"S1","SEPTEMBER",30000),(27,"S1","OKTOBER",10000),(28,"S1","SEPTEMBER",30000),(28,"S1","OKTOBER",10000),
    (28,"S1","NOVEMBER",10000),(28,"S1","DESEMBER",10000),(29,"S1","SEPTEMBER",30000),(29,"S1","OKTOBER",10000),(29,"S1","NOVEMBER",10000),
    (30,"S1","SEPTEMBER",30000),(30,"S1","OKTOBER",10000),(30,"S1","NOVEMBER",10000),(31,"S1","SEPTEMBER",30000),(31,"S1","OKTOBER",10000),
    (31,"S1","NOVEMBER",10000),(32,"S1","SEPTEMBER",30000),(32,"S1","OKTOBER",10000),(33,"S1","SEPTEMBER",30000),(33,"S1","OKTOBER",10000),
    (33,"S1","NOVEMBER",10000),(34,"S1","SEPTEMBER",30000),(34,"S1","OKTOBER",10000),(34,"S1","NOVEMBER",10000),(35,"S1","SEPTEMBER",30000),
    (35,"S1","OKTOBER",10000),(22,"S2","JANUARI",10000),
]
INITIAL_EXPENSES = [
    ("S1","2026-10-01","Kabel Serat 7 Meter",2,70000,140000,""),
    ("S1","2026-10-01","Stop Kontak 4 Lubang (Non-Broco)",1,35000,35000,""),
    ("S1","2026-10-01","Stop Kontak 5 Lubang (Non-Broco)",1,35000,35000,""),
    ("S1","2026-10-01","Stop Kontak Broco 4 Lubang",5,70000,350000,""),
    ("S1","2026-10-01","Steker (Non-Broco)",2,15000,30000,""),
    ("S1","2026-10-01","Steker T",2,30000,60000,""),
    ("S1","2026-10-01","Steker Broco",5,20000,100000,""),
    ("S1","2026-10-01","Spidol (1 Dus)",1,90000,90000,""),
    ("S1","2026-10-01","Isi Spidol",4,20000,80000,""),
    ("S1","2026-10-01","Penghapus",1,13000,13000,""),
    ("S1","2026-10-01","Ongkos Jalan",1,62000,62000,""),
]


def get_conn():
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL belum diatur.")
    url = DATABASE_URL.replace("postgres://", "postgresql://", 1) if DATABASE_URL.startswith("postgres://") else DATABASE_URL
    return psycopg2.connect(url)

def current_sem_month() -> Tuple[str, str]:
    dt = datetime.now(WIB)
    idx = max(1, min(8, (dt.year - 2026) * 2 + (1 if dt.month >= 7 else 0)))
    return f"S{idx}", MONTH_NAMES[dt.month]

def verify_pin(pin: str) -> bool:
    return bool(pin) and hmac.compare_digest(pin.strip(), ADMIN_WEB_PIN)

def is_admin_auth() -> bool:
    return session.get("is_bendahara") is True or verify_pin(request.form.get("pin", ""))

def norm_phone(raw: Any) -> str:
    d = re.sub(r"\D", "", str(raw or "").split("@", 1)[0])
    return ("62" + d[1:]) if d.startswith("0") else d

def safe_int(val: Any, default: int = 0) -> int:
    try:
        c = re.sub(r"[^\d\-]", "", str(val).strip())
        return int(c) if c else default
    except (TypeError, ValueError):
        return default

def fmt_rp(amt: int) -> str:
    return f"Rp {int(amt):,}".replace(",", ".")

def fmt_num(amt: int) -> str:
    return f"{int(amt):,}".replace(",", ".")

def fmt_wib(ts: Any, pattern: str = "%d/%m %H:%M") -> str:
    if not ts:
        return ""
    dt = ts.replace(tzinfo=timezone.utc).astimezone(WIB) if ts.tzinfo is None else ts.astimezone(WIB)
    return dt.strftime(pattern)

def parse_nominal(token: str) -> Optional[int]:
    m = re.match(r"^([\d.,]+)\s*(k|rb|ribu|jt|juta)?$", token.strip().lower().replace("rp", "").strip())
    if not m:
        return None
    s, u = m.group(1), m.group(2) or ""
    if u:
        if s.count(",") == 1 and s.count(".") == 0:
            s = s.replace(",", ".")
        elif s.count(".") > 1:
            s = s.replace(".", "")
        elif s.count(",") >= 1 and s.count(".") >= 1:
            s = s.replace(".", "").replace(",", ".")
        try:
            return int(round(float(s) * (1000 if u in ("k", "rb", "ribu") else 1_000_000)))
        except ValueError:
            return None
    d = re.sub(r"[.,]", "", s)
    return int(d) if d.isdigit() else None

def parse_date(tgl_str: str):
    if tgl_str:
        try:
            return datetime.strptime(tgl_str.strip(), "%Y-%m-%d").date()
        except ValueError:
            pass
    return datetime.now(WIB).date()

app.jinja_env.filters["rp"] = fmt_rp
app.jinja_env.filters["num"] = fmt_num

def get_all_admins() -> Dict[str, str]:
    admins = {p: n for p, n in DEFAULT_ADMINS}
    for p in ENV_ADMINS:
        admins.setdefault(p, "Admin")
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT phone, label FROM kas_kelas_admins ORDER BY created_at ASC;")
                for p, lbl in cur.fetchall():
                    if (np := norm_phone(p)):
                        admins[np] = lbl or "Admin"
        finally:
            conn.close()
    except Exception:
        pass
    return admins

def match_admin(cands: List[str]) -> Tuple[bool, str]:
    admins = get_all_admins()
    for c in cands:
        if (p := norm_phone(c)) in admins:
            return True, admins[p]
    return False, (norm_phone(cands[0]) if cands else "Unknown")

def add_admin(phone: str, label: str) -> Tuple[bool, str]:
    np = norm_phone(phone)
    if len(np) < 8:
        return False, "Nomor / ID WhatsApp tidak valid (minimal 8 digit)."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("INSERT INTO kas_kelas_admins (phone, label) VALUES (%s,%s) ON CONFLICT (phone) DO UPDATE SET label=EXCLUDED.label;", (np, (label or "Bendahara").strip()[:40]))
        conn.commit()
        return True, np
    finally:
        conn.close()

def del_admin(phone: str) -> Tuple[bool, str]:
    np = norm_phone(phone)
    if np in {p for p, _ in DEFAULT_ADMINS}:
        return False, "Nomor admin bawaan utama tidak dapat dihapus."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_admins WHERE phone=%s;", (np,))
            ok = cur.rowcount > 0
        conn.commit()
        return (True, np) if ok else (False, "Nomor tidak ditemukan.")
    finally:
        conn.close()

def log_webhook(ev: Dict[str, Any], is_adm: bool) -> None:
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "INSERT INTO kas_kelas_webhook_log (is_group,group_id,member_phone,member_lid,fallback_phone,text_preview,is_admin) VALUES (%s,%s,%s,%s,%s,%s,%s);",
                    (ev["is_group"], ev["group_id"][:80], ev["member_phone"][:40], ev["member_lid"][:40], ev["fallback_phone"][:40], ev["text"][:120], is_adm),
                )
                cur.execute("DELETE FROM kas_kelas_webhook_log WHERE id NOT IN (SELECT id FROM kas_kelas_webhook_log ORDER BY id DESC LIMIT 20);")
            conn.commit()
        finally:
            conn.close()
    except Exception as exc:
        print(f"[WH LOG ERR] {exc}", flush=True)

def init_kas_db(force_seed: bool = False) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT column_name FROM information_schema.columns WHERE table_name='kas_kelas_mahasiswa';")
            cols = {r[0] for r in cur.fetchall()}
            if cols and "nama" not in cols:
                cur.execute("DROP TABLE IF EXISTS kas_kelas_iuran, kas_kelas_pengeluaran, kas_kelas_mahasiswa CASCADE;")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_mahasiswa (no_urut INTEGER PRIMARY KEY, nama TEXT NOT NULL, catatan TEXT DEFAULT '');")
            cur.execute("ALTER TABLE kas_kelas_mahasiswa DROP COLUMN IF EXISTS nim;")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_admins (phone TEXT PRIMARY KEY, label TEXT NOT NULL DEFAULT 'Bendahara', created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_iuran (id SERIAL PRIMARY KEY, no_urut INTEGER NOT NULL REFERENCES kas_kelas_mahasiswa(no_urut) ON DELETE CASCADE, semester TEXT NOT NULL, bulan TEXT NOT NULL, nominal INTEGER NOT NULL DEFAULT 0, updated_by TEXT DEFAULT '', updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE (no_urut, semester, bulan));")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_pengeluaran (id SERIAL PRIMARY KEY, semester TEXT NOT NULL DEFAULT 'S1', tanggal DATE NOT NULL DEFAULT CURRENT_DATE, nama_barang TEXT NOT NULL, jumlah INTEGER NOT NULL DEFAULT 1, harga_satuan INTEGER NOT NULL DEFAULT 0, total_harga INTEGER NOT NULL DEFAULT 0, keterangan TEXT DEFAULT '', created_by TEXT DEFAULT '', created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_webhook_log (id SERIAL PRIMARY KEY, created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP, is_group BOOLEAN DEFAULT FALSE, group_id TEXT DEFAULT '', member_phone TEXT DEFAULT '', member_lid TEXT DEFAULT '', fallback_phone TEXT DEFAULT '', text_preview TEXT DEFAULT '', is_admin BOOLEAN DEFAULT FALSE);")
            for p, lbl in DEFAULT_ADMINS:
                cur.execute("INSERT INTO kas_kelas_admins (phone, label) VALUES (%s,%s) ON CONFLICT (phone) DO UPDATE SET label=EXCLUDED.label;", (p, lbl))
            if force_seed:
                cur.execute("DELETE FROM kas_kelas_iuran;")
                cur.execute("DELETE FROM kas_kelas_pengeluaran;")
                cur.execute("DELETE FROM kas_kelas_mahasiswa;")
                for no_u, nm, cat in STUDENTS_SEED:
                    cur.execute("INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan) VALUES (%s,%s,%s);", (no_u, nm, cat))
            else:
                cur.execute("SELECT COUNT(*) FROM kas_kelas_mahasiswa;")
                if cur.fetchone()[0] == 0:
                    for no_u, nm, cat in STUDENTS_SEED:
                        cur.execute("INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan) VALUES (%s,%s,%s) ON CONFLICT (no_urut) DO NOTHING;", (no_u, nm, cat))
            cur.execute("SELECT COUNT(*) FROM kas_kelas_iuran;")
            if force_seed or cur.fetchone()[0] == 0:
                for no_u, sem, bln, nom in INITIAL_IURAN:
                    cur.execute("INSERT INTO kas_kelas_iuran (no_urut,semester,bulan,nominal,updated_by) VALUES (%s,%s,%s,%s,'Import Excel') ON CONFLICT (no_urut,semester,bulan) DO NOTHING;", (no_u, sem, bln, nom))
            cur.execute("SELECT COUNT(*) FROM kas_kelas_pengeluaran;")
            if force_seed or cur.fetchone()[0] == 0:
                for sem, tgl, brg, qty, hrg, tot, ket in INITIAL_EXPENSES:
                    cur.execute("INSERT INTO kas_kelas_pengeluaran (semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,keterangan,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,'Import Excel');", (sem, tgl, brg, qty, hrg, tot, ket))
        conn.commit()
    finally:
        conn.close()

def find_student(query: str) -> Optional[Tuple[int, str]]:
    q = query.strip().upper()
    if not q:
        return None
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut, nama FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            rows = cur.fetchall()
        if q.isdigit():
            for r in rows:
                if r[0] == int(q):
                    return r
        for fn in (lambda r: r[1] == q, lambda r: q in r[1].split(), lambda r: q in r[1]):
            for r in rows:
                if fn(r):
                    return r
        return None
    finally:
        conn.close()

def infer_sem(bulan: str, explicit: Optional[str] = None) -> str:
    if explicit and explicit.upper() in SEMESTER_MAP:
        return explicit.upper()
    cur_s, _ = current_sem_month()
    odd = bulan.upper() in ("JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER")
    if odd:
        return cur_s if cur_s in ("S1", "S3", "S5", "S7") else "S1"
    return cur_s if cur_s in ("S2", "S4", "S6", "S8") else "S2"

def get_existing_iuran(no_u: int, sem: str, bln: str) -> int:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT nominal FROM kas_kelas_iuran WHERE no_urut=%s AND semester=%s AND bulan=%s;", (no_u, sem, bln))
            row = cur.fetchone()
            return int(row[0]) if row else 0
    finally:
        conn.close()

def upsert_iuran(no_u: int, sem: str, bln: str, nom: int, actor: str, cat: Optional[str] = None) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if nom <= 0:
                cur.execute("DELETE FROM kas_kelas_iuran WHERE no_urut=%s AND semester=%s AND bulan=%s;", (no_u, sem, bln))
            else:
                cur.execute(
                    "INSERT INTO kas_kelas_iuran (no_urut,semester,bulan,nominal,updated_by,updated_at) "
                    "VALUES (%s,%s,%s,%s,%s,CURRENT_TIMESTAMP) "
                    "ON CONFLICT (no_urut,semester,bulan) DO UPDATE SET "
                    "nominal=EXCLUDED.nominal,updated_by=EXCLUDED.updated_by,updated_at=CURRENT_TIMESTAMP;",
                    (no_u, sem, bln, nom, actor),
                )
            if cat is not None:
                cur.execute("UPDATE kas_kelas_mahasiswa SET catatan=%s WHERE no_urut=%s;", (cat.strip(), no_u))
        conn.commit()
    finally:
        conn.close()

def add_expense(sem: str, brg: str, qty: int, hrg: int, ket: str, actor: str, tgl_str: str = "") -> None:
    tgl = parse_date(tgl_str)
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("INSERT INTO kas_kelas_pengeluaran (semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,keterangan,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s);", (sem, tgl, brg, qty, hrg, qty * hrg, ket, actor))
        conn.commit()
    finally:
        conn.close()

def update_expense(exp_id: int, sem: str, tgl_str: str, brg: str, qty: int, hrg: int, ket: str, actor: str) -> bool:
    tgl = parse_date(tgl_str)
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("UPDATE kas_kelas_pengeluaran SET semester=%s, tanggal=%s, nama_barang=%s, jumlah=%s, harga_satuan=%s, total_harga=%s, keterangan=%s, created_by=%s WHERE id=%s;", (sem, tgl, brg, qty, hrg, qty * hrg, ket, actor, exp_id))
            ok = cur.rowcount > 0
        conn.commit()
        return ok
    finally:
        conn.close()

def del_expense(exp_id: int) -> bool:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id=%s;", (exp_id,))
            ok = cur.rowcount > 0
        conn.commit()
        return ok
    finally:
        conn.close()

def del_last_expense() -> Optional[Dict[str, Any]]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT id,semester,nama_barang,total_harga FROM kas_kelas_pengeluaran ORDER BY id DESC LIMIT 1;")
            row = cur.fetchone()
            if not row:
                return None
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id=%s;", (row[0],))
        conn.commit()
        return {"id": row[0], "semester": row[1], "nama_barang": row[2], "total_harga": row[3]}
    finally:
        conn.close()

def add_student_db(nama: str, catatan: str = "", no_urut: Optional[int] = None) -> Tuple[bool, str]:
    clean_nama = nama.strip().upper()
    if not clean_nama:
        return False, "Nama mahasiswa wajib diisi."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if not no_urut or no_urut <= 0:
                cur.execute("SELECT COALESCE(MAX(no_urut), 0) + 1 FROM kas_kelas_mahasiswa;")
                no_urut = int(cur.fetchone()[0])
            else:
                cur.execute("SELECT 1 FROM kas_kelas_mahasiswa WHERE no_urut=%s;", (no_urut,))
                if cur.fetchone():
                    return False, f"No urut {no_urut} sudah digunakan."
            cur.execute("INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan) VALUES (%s,%s,%s);", (no_urut, clean_nama, catatan.strip()))
        conn.commit()
        return True, f"{no_urut}. {clean_nama}"
    finally:
        conn.close()

def update_student_db(no_urut: int, nama: str, catatan: str = "") -> bool:
    clean_nama = nama.strip().upper()
    if no_urut <= 0 or not clean_nama:
        return False
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("UPDATE kas_kelas_mahasiswa SET nama=%s, catatan=%s WHERE no_urut=%s;", (clean_nama, catatan.strip(), no_urut))
            ok = cur.rowcount > 0
        conn.commit()
        return ok
    finally:
        conn.close()

def del_student_db(no_urut: int) -> bool:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_mahasiswa WHERE no_urut=%s;", (no_urut,))
            ok = cur.rowcount > 0
        conn.commit()
        return ok
    finally:
        conn.close()

def get_summary(include_private: bool = False) -> Dict[str, Any]:
    cur_sem, cur_month = current_sem_month()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut,nama,COALESCE(catatan,'') FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            students = cur.fetchall()
            cur.execute("SELECT no_urut,semester,bulan,nominal FROM kas_kelas_iuran;")
            iuran_rows = cur.fetchall()
            cur.execute("SELECT id,semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,COALESCE(keterangan,''),COALESCE(created_by,''),created_at FROM kas_kelas_pengeluaran ORDER BY tanggal DESC, id DESC;")
            exp_rows = cur.fetchall()
            cur.execute("SELECT m.nama, i.semester, i.bulan, i.nominal, COALESCE(i.updated_by,''), i.updated_at FROM kas_kelas_iuran i JOIN kas_kelas_mahasiswa m ON m.no_urut=i.no_urut ORDER BY i.updated_at DESC, i.id DESC LIMIT 10;")
            recent_iuran = cur.fetchall()
            wh_rows = []
            if include_private:
                cur.execute("SELECT created_at,is_group,group_id,member_phone,member_lid,fallback_phone,text_preview,is_admin FROM kas_kelas_webhook_log ORDER BY id DESC LIMIT 20;")
                wh_rows = cur.fetchall()
    finally:
        conn.close()

    paid = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
    semesters, tables, gin, gout = {}, {}, 0, 0
    for code, period, months in SEMESTERS_META:
        s_in = sum(r[3] for r in iuran_rows if r[1] == code)
        s_out = sum(r[6] for r in exp_rows if r[1] == code)
        gin += s_in
        gout += s_out
        semesters[code] = {
            "period": period, "months": months,
            "kas_masuk": int(s_in), "pengeluaran": int(s_out), "selisih": int(s_in - s_out),
            "month_totals": {m: sum(paid.get((u, code, m), 0) for u, _, _ in students) for m in months},
            "month_counts": {m: sum(1 for u, _, _ in students if paid.get((u, code, m), 0) > 0) for m in months},
        }
        tables[code] = [
            {"no_urut": u, "nama": n, "months_map": {m: paid.get((u, code, m), 0) for m in months}, "total": sum(paid.get((u, code, m), 0) for m in months), "catatan": c}
            for u, n, c in students
        ]

    total_st = len(students)
    paid_cnt = sum(1 for u, _, _ in students if paid.get((u, cur_sem, cur_month), 0) > 0)
    recent_feed = (
        [{"kind": "in", "judul": r[0], "sub": f"{r[1]} {r[2]}", "nominal": int(r[3]), "waktu": fmt_wib(r[5]), "_ts": r[5].isoformat() if r[5] else ""} for r in recent_iuran]
        + [{"kind": "out", "judul": r[3], "sub": f"{r[1]} • {r[4]}x @ {fmt_rp(r[5])}", "nominal": int(r[6]), "waktu": fmt_wib(r[9]), "_ts": r[9].isoformat() if r[9] else ""} for r in exp_rows[:6]]
    )
    recent_feed.sort(key=lambda x: x["_ts"], reverse=True)

    data: Dict[str, Any] = {
        "active_semester": cur_sem, "active_month": cur_month,
        "paid_active_count": paid_cnt, "paid_active_pct": round((paid_cnt / total_st) * 100) if total_st else 0,
        "student_count": total_st,
        "students": [{"no_urut": s[0], "nama": s[1], "catatan": s[2]} for s in students],
        "grand_in": int(gin), "grand_out": int(gout), "grand_balance": int(gin - gout),
        "expense_count": len(exp_rows), "expense_qty_total": sum(int(r[4]) for r in exp_rows),
        "updated_label": datetime.now(WIB).strftime("%d %b %Y, %H:%M WIB"),
        "semesters": semesters, "semester_tables": tables,
        "expenses": [{"id": r[0], "semester": r[1], "tanggal": str(r[2]), "nama_barang": r[3], "jumlah": int(r[4]), "harga_satuan": int(r[5]), "total_harga": int(r[6]), "keterangan": r[7]} for r in exp_rows],
        "recent_logs": recent_feed[:10],
    }
    if include_private:
        prot = {p for p, _ in DEFAULT_ADMINS}
        data["admins"] = [{"phone": p, "label": lbl, "protected": p in prot} for p, lbl in get_all_admins().items()]
        data["webhooks"] = [{"time": fmt_wib(r[0], "%d/%m %H:%M:%S"), "is_group": bool(r[1]), "group_id": r[2], "member_phone": r[3], "member_lid": r[4], "fallback_phone": r[5], "text": r[6], "is_admin": bool(r[7])} for r in wh_rows]
    return data


def generate_excel_bytes() -> io.BytesIO:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut,nama,COALESCE(catatan,'') FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            students = cur.fetchall()
            cur.execute("SELECT no_urut,semester,bulan,nominal FROM kas_kelas_iuran;")
            iuran_rows = cur.fetchall()
            cur.execute("SELECT semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,COALESCE(keterangan,'') FROM kas_kelas_pengeluaran ORDER BY tanggal ASC, id ASC;")
            exp_rows = cur.fetchall()
    finally:
        conn.close()

    paid = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    h_fill, s_fill, t_fill = PatternFill("solid", fgColor="1E3A8A"), PatternFill("solid", fgColor="DBEAFE"), PatternFill("solid", fgColor="FEF3C7")
    b_white, b_dark = Font(bold=True, color="FFFFFF"), Font(bold=True, color="0F172A")
    s_thin = Side(style="thin", color="CBD5E1")
    brd = Border(left=s_thin, right=s_thin, top=s_thin, bottom=s_thin)

    for code, period, months in SEMESTERS_META:
        ws = wb.create_sheet(title=code)
        ws.merge_cells("A1:J1")
        ws["A1"] = f"LAPORAN KAS KELAS 01SIFE006 — SEMESTER {code} ({period})"
        ws["A1"].font, ws["A1"].alignment = Font(bold=True, size=13, color="1E3A8A"), Alignment(horizontal="center")
        ws.append([])
        ws.append(["NO", "NAMA MAHASISWA/I"] + months + ["TOTAL DIBAYAR", "KETERANGAN"])
        for ci in range(1, 11):
            c = ws.cell(3, ci)
            c.fill, c.font, c.alignment, c.border = h_fill, b_white, Alignment(horizontal="center", vertical="center"), brd
        for idx, (u, nm, cat) in enumerate(students, start=4):
            ws.append([u, nm] + [paid.get((u, code, m), 0) for m in months] + [f"=SUM(C{idx}:H{idx})", cat])
            for ci in range(1, 11):
                c = ws.cell(idx, ci)
                c.border = brd
                if 3 <= ci <= 9:
                    c.number_format = "#,##0"
        tr = len(students) + 4
        ws.cell(tr, 2, f"TOTAL KAS {code} ({period})").font = b_dark
        for ci in range(3, 10):
            ltr = get_column_letter(ci)
            c = ws.cell(tr, ci, f"=SUM({ltr}4:{ltr}{tr-1})" if students else 0)
            c.font, c.fill, c.number_format, c.border = b_dark, t_fill, "#,##0", brd
        for i, w in enumerate([5, 32, 13, 13, 13, 13, 13, 13, 16, 24], start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    ws_e = wb.create_sheet(title="Pengeluaran KAS")
    ws_e.merge_cells("A1:H1")
    ws_e["A1"] = "RINCIAN PENGELUARAN & REKAPITULASI KAS KELAS 01SIFE006"
    ws_e["A1"].font, ws_e["A1"].alignment = Font(bold=True, size=13, color="1E3A8A"), Alignment(horizontal="center")
    ws_e.append([])
    ws_e.append(["NO", "SEMESTER", "TANGGAL", "NAMA BARANG / KEPERLUAN", "QTY", "HARGA SATUAN", "TOTAL HARGA", "KETERANGAN"])
    for ci in range(1, 9):
        c = ws_e.cell(3, ci)
        c.fill, c.font, c.alignment, c.border = h_fill, b_white, Alignment(horizontal="center"), brd
    for idx, (sem, tgl, brg, qty, hrg, tot, ket) in enumerate(exp_rows, start=4):
        ws_e.append([idx - 3, sem, str(tgl), brg, qty, hrg, f"=E{idx}*F{idx}", ket])
        for ci in range(1, 9):
            c = ws_e.cell(idx, ci)
            c.border = brd
            if ci in (6, 7):
                c.number_format = "#,##0"
    last_r = max(4, len(exp_rows) + 3)
    tot_r = last_r + 1
    ws_e.cell(tot_r, 4, "TOTAL PENGELUARAN").font = b_dark
    tc = ws_e.cell(tot_r, 7, f"=SUM(G4:G{last_r})" if exp_rows else 0)
    tc.font, tc.fill, tc.number_format = b_dark, t_fill, "#,##0"
    rs = tot_r + 3
    ws_e.cell(rs, 2, "REKAPITULASI PER SEMESTER").font = b_dark
    for off, title in enumerate(["SEMESTER", "KAS MASUK", "PENGELUARAN", "SALDO"], start=2):
        c = ws_e.cell(rs + 1, off, title)
        c.fill, c.font, c.border = s_fill, b_dark, brd
    for idx_s, (code, _, _) in enumerate(SEMESTERS_META, start=rs + 2):
        ws_e.cell(idx_s, 2, code).border = brd
        for ci, fml in ((3, f"={code}!I{len(students)+4}"), (4, f'=SUMIF(B4:B{last_r},"{code}",G4:G{last_r})' if exp_rows else 0), (5, f"=C{idx_s}-D{idx_s}")):
            c = ws_e.cell(idx_s, ci, fml)
            c.number_format, c.border = "#,##0", brd
    ch = BarChart()
    ch.title, ch.y_axis.title, ch.x_axis.title = "Kas Masuk vs Pengeluaran (S1-S8)", "Rupiah", "Semester"
    ch.add_data(Reference(ws_e, min_col=3, min_row=rs + 1, max_col=4, max_row=rs + 9), titles_from_data=True)
    ch.set_categories(Reference(ws_e, min_col=2, min_row=rs + 2, max_row=rs + 9))
    ch.width, ch.height = 18, 10
    ws_e.add_chart(ch, f"G{rs}")
    for i, w in enumerate([5, 11, 13, 32, 8, 15, 16, 24], start=1):
        ws_e.column_dimensions[get_column_letter(i)].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def fonnte_rejected(txt: str) -> bool:
    low = txt.lower()
    if "invalid group id" in low or '"status":false' in low or '"status": false' in low:
        return True
    try:
        return json.loads(txt).get("status") is False
    except Exception:
        return False

def send_wa(target: str, message: str, fallback: str = "") -> str:
    if not FONNTE_TOKEN or not target:
        return "SKIP: token/target kosong"
    try:
        r = requests.post("https://api.fonnte.com/send", headers={"Authorization": FONNTE_TOKEN}, data={"target": target, "message": message}, timeout=20)
        print(f"[FONNTE SEND] target={target} status={r.status_code} body={r.text[:180]}", flush=True)
        if fallback and fallback != target and (r.status_code != 200 or fonnte_rejected(r.text)):
            fb = f"_(Dialihkan ke japri karena pengiriman grup ditolak Fonnte)_\n{message}"
            rf = requests.post("https://api.fonnte.com/send", headers={"Authorization": FONNTE_TOKEN}, data={"target": fallback, "message": fb}, timeout=20)
            print(f"[FONNTE FALLBACK] target={fallback} status={rf.status_code} body={rf.text[:180]}", flush=True)
            return f"Fallback japri ({fallback}): {rf.text[:120]}"
        return r.text[:140]
    except Exception as exc:
        print(f"[FONNTE ERR] {exc}", flush=True)
        return f"ERR: {exc}"

def send_wa_excel(target: str, buf: io.BytesIO, caption: str, fallback: str = "") -> None:
    if not FONNTE_TOKEN or not target:
        return
    fname = f"Laporan_Kas_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx"
    dl_url = f"{PUBLIC_APP_URL}/download-excel"
    msg_with_link = f"{caption}\n📥 Link download file Excel (.xlsx) 9 sheet:\n{dl_url}"
    sent_ok = False
    try:
        buf.seek(0)
        r_url = requests.post(
            "https://api.fonnte.com/send",
            headers={"Authorization": FONNTE_TOKEN},
            data={"target": target, "message": msg_with_link, "url": dl_url, "filename": fname},
            timeout=25,
        )
        print(f"[FONNTE FILE URL] target={target} status={r_url.status_code} body={r_url.text[:180]}", flush=True)
        if r_url.status_code == 200 and not fonnte_rejected(r_url.text):
            sent_ok = True
        else:
            buf.seek(0)
            r_up = requests.post(
                "https://api.fonnte.com/send",
                headers={"Authorization": FONNTE_TOKEN},
                data={"target": target, "message": msg_with_link},
                files={"file": (fname, buf, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                timeout=30,
            )
            print(f"[FONNTE FILE UP] target={target} status={r_up.status_code} body={r_up.text[:180]}", flush=True)
            if r_up.status_code == 200 and not fonnte_rejected(r_up.text):
                sent_ok = True
    except Exception as exc:
        print(f"[FONNTE FILE ERR] {exc}", flush=True)

    if not sent_ok:
        dest = fallback if ("@g.us" in target and fallback) else target
        prefix = "_(Dialihkan ke japri karena pengiriman grup ditolak Fonnte)_\n" if ("@g.us" in target and fallback) else ""
        send_wa(dest, f"{prefix}{msg_with_link}")

def analyze_gemini(s: Dict[str, Any]) -> str:
    if not GEMINI_API_KEY:
        return f"📊 *Ringkasan Kas 01SIFE006*\n• Masuk: {fmt_rp(s['grand_in'])}\n• Keluar: {fmt_rp(s['grand_out'])}\n• Saldo: {fmt_rp(s['grand_balance'])}\n• Lunas {s['active_semester']} {s['active_month']}: {s['paid_active_count']}/{s['student_count']} ({s['paid_active_pct']}%)"
    light = {k: s[k] for k in ("active_semester", "active_month", "paid_active_count", "paid_active_pct", "student_count", "grand_in", "grand_out", "grand_balance", "semesters", "expenses")}
    try:
        r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}", json={"contents": [{"parts": [{"text": f"Kamu asisten bendahara kelas 01SIFE006. Buat analisis singkat format WA (maks 160 kata, bahasa Indonesia santai & rapi) dari JSON: {json.dumps(light)}"}]}]}, timeout=20)
        return r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as exc:
        return f"⚠️ Gagal memuat analisis AI: {exc}"

def menu_text() -> str:
    return (
        "📚 *BOT KAS KELAS 01SIFE006 (S1–S8)*\n\n*1. Perintah Semua Anggota:*\n"
        "• `rekap` — Saldo & pemasukan S1–S8\n• `cek <nama>` — Riwayat bayar (cth: `cek franda`)\n"
        "• `tunggakan [bulan]` — Belum lunas (cth: `tunggakan des`)\n• `pengeluaran` — Daftar pengeluaran kas\n"
        "• `analisa kas` — Analisis AI Gemini\n• `excel` — Kirim file Excel `.xlsx` 9 sheet\n• `id saya` — Cek nomor/LID WA\n\n"
        "*2. Perintah Bendahara (Franda, Airin, Viola, Tatag):*\n"
        "• `[bayar] <nama> <bulan> [nominal]` — Catat / update iuran\n• `hapus <nama> <bulan>` — Tandai belum bayar\n"
        "• `keluar [S1-S8] <barang> [qty] <harga>` — Catat pengeluaran\n• `hapus keluar terakhir` — Hapus pengeluaran terakhir\n"
        "• `catatan <nama> | <isi>` — Update catatan\n• `daftar admin` / `tambah admin <nama> <nomor>` / `hapus admin <nomor>`\n\n"
        f"🌐 *Dashboard Transparansi:* {PUBLIC_APP_URL}"
    )

def handle_checklist(text: str, actor: str) -> Optional[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines or ("KAS BULAN" not in lines[0].upper() and "✅" not in text):
        return None
    months = list(dict.fromkeys(MONTH_ALIASES[w.lower()] for w in re.findall(r"[A-Za-z]+", lines[0]) if w.lower() in MONTH_ALIASES))
    if not months:
        return None
    sm = re.search(r"\b(S[1-8])\b", lines[0].upper())
    exp_sem = sm.group(1) if sm else None
    updated = []
    for ln in lines[1:]:
        if "✅" not in ln:
            continue
        clean = re.sub(r"^\d+[\.\)\-\s]+", "", ln).replace("✅", "").strip()
        nom = 10000
        nm = re.search(r"(\d+(?:[\.,]\d+)?\s*(?:k|rb|ribu|jt|juta)?)\s*$", clean, re.I)
        if nm and (pn := parse_nominal(nm.group(1))) and pn >= 1000:
            nom, clean = pn, clean[:nm.start()].strip()
        if (st := find_student(clean)):
            for m in months:
                upsert_iuran(st[0], infer_sem(m, exp_sem), m, nom, actor)
            if st[1] not in updated:
                updated.append(st[1])
    return f"✅ *Checklist Diproses ({', '.join(months)})*\n• Diperbarui: *{len(updated)} mahasiswa*\n• Oleh: {actor}" if updated else None

def handle_webhook(ev: Dict[str, Any]) -> bool:
    cands, fb, target, text = ev["candidates"], ev["fallback_phone"], ev["reply_target"], ev["text"]
    if not text or not target or text.startswith(BOT_PREFIXES):
        return False
    low = text.lower().strip()
    is_adm, actor = match_admin(cands)
    reply = lambda m: send_wa(target, m, fb)

    if low in ("id", "id saya", "cek id", "whoami"):
        reply(f"🪪 *IDENTITAS WA*\n• Member HP: `{ev['member_phone'] or '-'}`\n• Member LID: `{ev['member_lid'] or '-'}`\n• Fallback HP: `{fb or '-'}`\n• Group ID: `{ev['group_id'] or '-'}`\n• Status Admin: *{'YA ('+actor+')' if is_adm else 'BUKAN ADMIN'}*")
        return True
    if low in ("menu", "help", "bantuan", "panduan"):
        reply(menu_text())
        return True
    if low in ("rekap", "saldo", "ringkasan", "kas"):
        s = get_summary()
        lines = ["📊 *REKAPITULASI KAS KELAS 01SIFE006*", f"• Total Masuk: *{fmt_rp(s['grand_in'])}*", f"• Total Keluar: *{fmt_rp(s['grand_out'])}*", f"• Sisa Saldo: *{fmt_rp(s['grand_balance'])}*", f"• Lunas {s['active_semester']} {s['active_month']}: *{s['paid_active_count']}/{s['student_count']} ({s['paid_active_pct']}%)*\n"]
        for c, p, _ in SEMESTERS_META:
            d = s["semesters"][c]
            if d["kas_masuk"] > 0 or d["pengeluaran"] > 0 or c in ("S1", "S2"):
                lines.append(f"• *{c}* ({p}): Masuk {fmt_rp(d['kas_masuk'])} | Keluar {fmt_rp(d['pengeluaran'])}")
        reply("\n".join(lines) + f"\n\n🌐 Web: {PUBLIC_APP_URL}")
        return True
    if low in ("excel", "export", "laporan excel", "download excel"):
        reply("⏳ Menyusun file Excel Laporan Kas 01SIFE006 (S1–S8)...")
        send_wa_excel(target, generate_excel_bytes(), "📊 *Laporan Kas Kelas 01SIFE006 (S1–S8)*", fb)
        return True
    if low in ("analisa kas", "analisis kas", "analisa", "analisis"):
        reply(analyze_gemini(get_summary()))
        return True
    if low in ("pengeluaran", "list pengeluaran", "riwayat pengeluaran"):
        s = get_summary()
        if not s["expenses"]:
            reply("📭 Belum ada catatan pengeluaran.")
            return True
        reply("🧾 *DAFTAR PENGELUARAN KAS*\n" + "\n".join(f"{i}. [{e['semester']}] {e['nama_barang']} ({e['jumlah']}x) — *{fmt_rp(e['total_harga'])}*" for i, e in enumerate(s["expenses"][:15], 1)) + f"\n\nTotal: *{fmt_rp(s['grand_out'])}*")
        return True
    if low.startswith("cek "):
        st = find_student(text[4:].strip())
        if not st:
            reply(f"❌ Mahasiswa *{text[4:].strip()}* tidak ditemukan.")
            return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT semester,bulan,nominal FROM kas_kelas_iuran WHERE no_urut=%s ORDER BY semester,id;", (st[0],))
                rows = cur.fetchall()
                cur.execute("SELECT COALESCE(catatan,'') FROM kas_kelas_mahasiswa WHERE no_urut=%s;", (st[0],))
                cat = cur.fetchone()[0]
        finally:
            conn.close()
        det = ", ".join(f"{r[0]} {r[1]} ({fmt_rp(r[2])})" for r in rows) if rows else "_Belum ada pembayaran_"
        reply(f"👤 *STATUS KAS*\n• *{st[0]}. {st[1]}*\n• Total: *{fmt_rp(sum(r[2] for r in rows))}*\n• Lunas: {det}" + (f"\n• Catatan: _{cat}_" if cat else ""))
        return True
    if low.startswith("tunggakan"):
        _, cur_m = current_sem_month()
        toks = low.split()[1:]
        exp_s = next((t.upper() for t in toks if t.upper() in SEMESTER_MAP), None)
        bln = next((MONTH_ALIASES[t] for t in toks if t in MONTH_ALIASES), cur_m)
        sem = exp_s or infer_sem(bln)
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT m.no_urut,m.nama FROM kas_kelas_mahasiswa m LEFT JOIN kas_kelas_iuran i ON i.no_urut=m.no_urut AND i.semester=%s AND i.bulan=%s AND i.nominal>0 WHERE i.id IS NULL ORDER BY m.no_urut;", (sem, bln))
                unpaid = cur.fetchall()
        finally:
            conn.close()
        reply(f"🎉 Semua mahasiswa sudah lunas *{sem} — {bln}*!" if not unpaid else f"📋 *BELUM LUNAS ({sem} — {bln})* ({len(unpaid)} org):\n" + "\n".join(f"{u[0]}. {u[1]}" for u in unpaid))
        return True
    if not is_adm:
        return False

    if low in ("daftar admin", "list admin", "admin"):
        reply("👮 *DAFTAR ADMIN BENDAHARA*\n" + "\n".join(f"• *{l}*: `{p}`" for p, l in get_all_admins().items()))
        return True
    if low.startswith("tambah admin "):
        toks = text[13:].strip().split()
        raw_p, lbl = (toks[-1], " ".join(toks[:-1])) if len(toks) >= 2 else (toks[0] if toks else "", "Bendahara")
        ok, res = add_admin(raw_p, lbl)
        reply(f"✅ Admin ditambahkan: *{lbl}* (`{res}`) oleh {actor}" if ok else f"❌ {res}")
        return True
    if low.startswith("hapus admin "):
        ok, res = del_admin(text[12:].strip())
        reply(f"🗑️ Admin `{res}` dihapus oleh {actor}." if ok else f"❌ {res}")
        return True
    if (chk := handle_checklist(text, actor)):
        reply(chk)
        return True
    if low.startswith("catatan ") and "|" in text[8:]:
        m_name, note = [x.strip() for x in text[8:].split("|", 1)]
        st = find_student(m_name)
        if not st:
            reply(f"❌ Mahasiswa *{m_name}* tidak ditemukan.")
            return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("UPDATE kas_kelas_mahasiswa SET catatan=%s WHERE no_urut=%s;", (note, st[0]))
            conn.commit()
        finally:
            conn.close()
        reply(f"📝 Catatan *{st[1]}* diperbarui: _{note}_")
        return True
    if low in ("hapus keluar terakhir", "hapus pengeluaran terakhir"):
        d = del_last_expense()
        reply(f"🗑️ Dihapus: *[{d['semester']}] {d['nama_barang']}* ({fmt_rp(d['total_harga'])})" if d else "⚠️ Tidak ada pengeluaran.")
        return True
    if low.startswith("keluar "):
        body = text[7:].strip()
        if "|" in body:
            p = [x.strip() for x in body.split("|")]
            sem = p[0].upper() if p[0].upper() in SEMESTER_MAP else current_sem_month()[0]
            brg, qty, hrg, ket = (p[1] if len(p) > 1 else "Keperluan"), max(1, safe_int(p[2], 1) if len(p) > 2 else 1), (parse_nominal(p[3]) if len(p) > 3 else 0), (p[4] if len(p) > 4 else "")
            if hrg and hrg > 0:
                add_expense(sem, brg, qty, hrg, ket, actor)
                reply(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {fmt_rp(hrg)}) = *{fmt_rp(qty*hrg)}*\n• Oleh: {actor}")
                return True
        toks = body.split()
        if len(toks) >= 2:
            sem = toks.pop(0).upper() if toks[0].upper() in SEMESTER_MAP else current_sem_month()[0]
            hrg = parse_nominal(toks[-1]) if toks else 0
            if hrg and hrg > 0:
                qty, brg = (max(1, int(toks[-2])), " ".join(toks[:-2])) if len(toks) >= 3 and toks[-2].isdigit() else (1, " ".join(toks[:-1]))
                if brg:
                    add_expense(sem, brg, qty, hrg, "", actor)
                    reply(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {fmt_rp(hrg)}) = *{fmt_rp(qty*hrg)}*\n• Oleh: {actor}")
                    return True
    if low.startswith("hapus ") or low.startswith("belum "):
        months, names, exp_s = [], [], None
        for t in text.split()[1:]:
            if t.upper() in SEMESTER_MAP:
                exp_s = t.upper()
            elif t.lower() in MONTH_ALIASES:
                if (ms := MONTH_ALIASES[t.lower()]) not in months:
                    months.append(ms)
            else:
                names.append(t)
        if (st := find_student(" ".join(names))) and months:
            for m in months:
                upsert_iuran(st[0], infer_sem(m, exp_s), m, 0, actor)
            reply(f"🗑️ Iuran *{st[1]}* ({', '.join(months)}) diubah jadi *BELUM BAYAR* oleh {actor}.")
            return True
    toks = text.split()
    if toks and toks[0].lower() in ("bayar", "catat", "lunas"):
        toks = toks[1:]
    if len(toks) >= 2:
        months, names, exp_s, nom = [], [], None, 10000
        for t in toks:
            if t.upper() in SEMESTER_MAP:
                exp_s = t.upper()
            elif t.lower() in MONTH_ALIASES:
                if (ms := MONTH_ALIASES[t.lower()]) not in months:
                    months.append(ms)
            elif (pn := parse_nominal(t)) and pn >= 1000 and months:
                nom = pn
            else:
                names.append(t)
        if months and names and (st := find_student(" ".join(names))):
            for m in months:
                upsert_iuran(st[0], infer_sem(m, exp_s), m, nom, actor)
            reply(f"✅ *Kas Masuk Tercatat*\n• *{st[0]}. {st[1]}*\n• Bulan: *{', '.join(months)}*\n• Nominal: *{fmt_rp(nom)}*/bln (Total *{fmt_rp(nom*len(months))}*)\n• Oleh: {actor}")
            return True
    return False


try:
    init_kas_db()
    print("[KAS KELAS] Database siap.", flush=True)
except Exception as exc:
    print(f"[KAS KELAS] Init DB warning: {exc}", flush=True)


PUBLIC_HTML = r"""<!DOCTYPE html>
<html lang="id"><head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Laporan Kas Kelas 01SIFE006 (S1–S8)</title>
<script src="https://cdn.tailwindcss.com"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>.tabular{font-variant-numeric:tabular-nums}.sticky-col{position:sticky;left:0;z-index:10}</style>
</head><body class="bg-slate-950 text-slate-100 min-h-screen font-sans antialiased">
<div class="max-w-7xl mx-auto px-4 sm:px-6 py-6 sm:py-8 space-y-6">
  <header class="bg-slate-900/90 border border-slate-800 rounded-2xl p-5 sm:p-6 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
    <div class="space-y-1">
      <div class="flex flex-wrap items-center gap-2">
        <span class="text-[11px] uppercase tracking-wider px-2.5 py-0.5 rounded-full bg-indigo-500/15 text-indigo-300 border border-indigo-500/30 font-semibold">01SIFE006 • Angkatan 2026</span>
        <span class="text-[11px] px-2.5 py-0.5 rounded-full bg-emerald-500/10 text-emerald-300 border border-emerald-500/20">{{ summary.updated_label }}</span>
      </div>
      <h1 class="text-2xl sm:text-3xl font-bold text-white">Transparansi Kas Kelas</h1>
      <p class="text-slate-400 text-xs sm:text-sm">Rekap iuran {{ summary.student_count }} mahasiswa & pengeluaran kas Semester S1 – S8</p>
    </div>
    <a href="/download-excel" class="inline-flex items-center justify-center bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm transition shrink-0">📥 Download Excel (.xlsx)</a>
  </header>

  <section class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase tracking-wider">Total Kas Masuk</p><p class="text-2xl font-bold text-sky-400 tabular mt-2">{{ summary.grand_in | rp }}</p><p class="text-[11px] text-slate-500 mt-1">Akumulasi S1 – S8</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase tracking-wider">Total Pengeluaran</p><p class="text-2xl font-bold text-amber-400 tabular mt-2">{{ summary.grand_out | rp }}</p><p class="text-[11px] text-slate-500 mt-1">{{ summary.expense_count }} item ({{ summary.expense_qty_total }} qty)</p></div>
    <div class="bg-slate-900 border border-emerald-500/25 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase tracking-wider">Sisa Saldo Kas</p><p class="text-2xl font-bold text-emerald-400 tabular mt-2">{{ summary.grand_balance | rp }}</p><p class="text-[11px] text-emerald-300/70 mt-1">Saldo bersih saat ini</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <p class="text-slate-400 text-xs uppercase tracking-wider">Lunas {{ summary.active_semester }} • {{ summary.active_month }}</p>
      <div class="flex items-baseline justify-between mt-2"><p class="text-2xl font-bold text-indigo-300 tabular">{{ summary.paid_active_count }}<span class="text-slate-500 text-base">/{{ summary.student_count }}</span></p><span class="text-xs font-semibold px-2 py-0.5 rounded-full bg-indigo-500/15 text-indigo-200 tabular">{{ summary.paid_active_pct }}%</span></div>
      <div class="w-full h-2 bg-slate-800 rounded-full mt-2 overflow-hidden"><div class="h-full bg-indigo-500 rounded-full" style="width:{{ summary.paid_active_pct }}%"></div></div>
    </div>
  </section>

  <section class="grid grid-cols-1 lg:grid-cols-3 gap-6">
    <div class="lg:col-span-2 bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <h2 class="text-base font-semibold text-white">Grafik Kas Masuk vs Pengeluaran (S1 – S8)</h2>
      <p class="text-xs text-slate-400 mb-3">Ringkasan per semester</p>
      <div class="h-64"><canvas id="kasChart"></canvas></div>
    </div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col">
      <h2 class="text-base font-semibold text-white">Cek Belum Lunas</h2>
      <p class="text-xs text-slate-400 mb-3">Filter berdasarkan semester & bulan</p>
      <div class="grid grid-cols-2 gap-2 mb-2.5">
        <select id="unpaid-sem" onchange="renderUnpaidMonths();renderUnpaidList();" class="bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == summary.active_semester else '' }}>{{ c }}</option>{% endfor %}</select>
        <select id="unpaid-month" onchange="renderUnpaidList()" class="bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs"></select>
      </div>
      <p id="unpaid-count" class="text-[11px] text-slate-400 mb-2"></p>
      <div id="unpaid-list" class="flex-1 max-h-48 overflow-y-auto space-y-1.5 text-xs pr-1"></div>
    </div>
  </section>

  <section class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
    <div class="p-5 border-b border-slate-800 space-y-4">
      <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
        <div>
          <h2 class="text-lg font-semibold text-white">Status Iuran {{ summary.student_count }} Mahasiswa</h2>
          <p class="text-xs text-slate-400 mt-0.5" id="sem-period-label">Periode: {{ summary.active_semester }} ({{ summary.semesters[summary.active_semester].period }})</p>
        </div>
        <div class="inline-flex flex-wrap gap-1 p-1 bg-slate-950 border border-slate-800 rounded-xl">
          {% for c,p,_ in semesters_meta %}
          <button type="button" onclick="showSem('{{ c }}','{{ p }}')" id="btn-{{ c }}" class="sem-btn px-3 py-1.5 rounded-lg text-xs font-semibold transition {{ 'bg-indigo-600 text-white shadow' if c == summary.active_semester else 'text-slate-400 hover:text-white hover:bg-slate-800' }}">{{ c }}</button>
          {% endfor %}
        </div>
      </div>
      <div class="flex flex-col sm:flex-row sm:items-center gap-3">
        <input type="text" id="search-student" oninput="filterStudents()" placeholder="🔍 Cari nama mahasiswa..." class="flex-1 bg-slate-950 border border-slate-700/80 rounded-xl px-3.5 py-2 text-xs text-slate-100 placeholder-slate-500"/>
        <select id="filter-status" onchange="filterStudents()" class="sm:w-52 bg-slate-950 border border-slate-700/80 rounded-xl px-3 py-2 text-xs text-slate-200">
          <option value="all">Semua Mahasiswa</option>
          <option value="paid">Lunas {{ summary.active_semester }} {{ summary.active_month[:3] }}</option>
          <option value="unpaid">Belum {{ summary.active_semester }} {{ summary.active_month[:3] }}</option>
        </select>
        <span id="visible-count" class="text-[11px] text-slate-400 whitespace-nowrap sm:text-right">Menampilkan {{ summary.student_count }} mahasiswa</span>
      </div>
    </div>

    {% for code, period, months in semesters_meta %}
    {% set sinfo = summary.semesters[code] %}
    <div id="tab-{{ code }}" class="sem-tab overflow-x-auto {{ '' if code == summary.active_semester else 'hidden' }}">
      <table class="w-full text-xs text-left border-collapse">
        <thead class="uppercase bg-slate-800/60 text-slate-300 border-b border-slate-700/80">
          <tr>
            <th class="px-2 py-3 w-12 min-w-[48px] max-w-[48px] text-center sticky-col bg-slate-800">No</th>
            <th class="px-3.5 py-3 min-w-[210px] sticky left-12 bg-slate-800 z-10 border-r border-slate-700/60">Nama Mahasiswa/i</th>
            {% for m in months %}<th class="px-3 py-3 text-right min-w-[82px]">{{ m[:3] }}</th>{% endfor %}
            <th class="px-3.5 py-3 text-right min-w-[106px] border-l border-slate-700/60">Total</th>
            <th class="px-3.5 py-3 min-w-[140px]">Catatan</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-800/70">
          {% for row in summary.semester_tables[code] %}
          {% set act_row = summary.semester_tables[summary.active_semester][loop.index0] if loop.index0 < summary.semester_tables[summary.active_semester]|length else row %}
          {% set active_paid = act_row.months_map.get(summary.active_month, 0) > 0 %}
          <tr class="student-row hover:bg-slate-800/35 {{ 'bg-slate-900' if loop.index is odd else 'bg-slate-950/35' }}" data-name="{{ row.nama.lower() }}" data-paid="{{ '1' if active_paid else '0' }}">
            <td class="px-2 py-2.5 w-12 min-w-[48px] max-w-[48px] text-center text-slate-500 tabular sticky-col {{ 'bg-slate-900' if loop.index is odd else 'bg-slate-950' }}">{{ row.no_urut }}</td>
            <td class="px-3.5 py-2.5 font-medium text-slate-100 whitespace-nowrap sticky left-12 z-10 border-r border-slate-800/80 {{ 'bg-slate-900' if loop.index is odd else 'bg-slate-950' }}">{{ row.nama }}</td>
            {% for m in months %}{% set val = row.months_map[m] %}
            <td class="px-3 py-2.5 text-right tabular">{% if val > 0 %}<span class="inline-block px-2 py-0.5 rounded-md bg-emerald-500/10 text-emerald-400 font-semibold border border-emerald-500/15">{{ val | num }}</span>{% else %}<span class="text-slate-600">—</span>{% endif %}</td>
            {% endfor %}
            <td class="px-3.5 py-2.5 text-right font-bold tabular whitespace-nowrap border-l border-slate-800/80 {{ 'text-sky-300' if row.total > 0 else 'text-slate-500' }}">{{ row.total | rp }}</td>
            <td class="px-3.5 py-2.5 text-slate-400 text-[11px]">{{ row.catatan or '—' }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot class="bg-slate-800/70 border-t-2 border-slate-700 font-semibold">
          <tr>
            <td class="px-2 py-3 w-12 min-w-[48px] max-w-[48px] text-center sticky-col bg-slate-800"></td>
            <td class="px-3.5 py-3 text-slate-200 uppercase sticky left-12 bg-slate-800 z-10 border-r border-slate-700/60">Total Kas {{ code }}</td>
            {% for m in months %}<td class="px-3 py-3 text-right tabular text-sky-300">{{ sinfo.month_totals[m] | num if sinfo.month_totals[m] > 0 else '—' }}</td>{% endfor %}
            <td class="px-3.5 py-3 text-right tabular text-emerald-300 border-l border-slate-700/60">{{ sinfo.kas_masuk | rp }}</td>
            <td class="px-3.5 py-3"></td>
          </tr>
          <tr class="text-[10px] text-slate-400 font-normal bg-slate-900/90 border-t border-slate-800">
            <td class="px-2 py-2 w-12 min-w-[48px] max-w-[48px] sticky-col bg-slate-900"></td>
            <td class="px-3.5 py-2 sticky left-12 bg-slate-900 z-10 border-r border-slate-800">Jumlah Mahasiswa Lunas</td>
            {% for m in months %}<td class="px-3 py-2 text-right tabular">{{ sinfo.month_counts[m] }}/{{ summary.student_count }}</td>{% endfor %}
            <td class="px-3.5 py-2 text-right border-l border-slate-800"></td>
            <td class="px-3.5 py-2"></td>
          </tr>
        </tfoot>
      </table>
    </div>
    {% endfor %}
  </section>

  <section class="grid grid-cols-1 lg:grid-cols-3 gap-6">
    <div class="lg:col-span-2 bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden flex flex-col">
      <div class="p-5 border-b border-slate-800 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div><h2 class="text-base font-semibold text-white">Rincian Pengeluaran Kas</h2><p class="text-xs text-slate-400">Daftar barang, qty, harga satuan & total</p></div>
        <select id="exp-sem-filter" onchange="filterExpenses()" class="bg-slate-950 border border-slate-700/80 rounded-xl px-3 py-1.5 text-xs text-slate-200"><option value="ALL">Semua Semester</option>{% for c,_,_ in semesters_meta %}<option value="{{ c }}">{{ c }}</option>{% endfor %}</select>
      </div>
      <div class="overflow-x-auto flex-1">
        <table class="w-full text-xs text-left border-collapse">
          <thead class="uppercase bg-slate-800/60 text-slate-300 border-b border-slate-700/80">
            <tr><th class="px-3.5 py-3 text-center w-10">No</th><th class="px-3 py-3 w-14">Sem</th><th class="px-3 py-3 w-24">Tanggal</th><th class="px-3.5 py-3 min-w-[180px]">Keperluan / Barang</th><th class="px-3 py-3 text-center w-12">Qty</th><th class="px-3 py-3 text-right min-w-[96px]">Harga Satuan</th><th class="px-3.5 py-3 text-right min-w-[100px]">Total</th></tr>
          </thead>
          <tbody class="divide-y divide-slate-800/70">
            {% for e in summary.expenses %}
            <tr class="exp-row hover:bg-slate-800/35 {{ 'bg-slate-900' if loop.index is odd else 'bg-slate-950/35' }}" data-sem="{{ e.semester }}" data-qty="{{ e.jumlah }}" data-total="{{ e.total_harga }}">
              <td class="px-3.5 py-2.5 text-center text-slate-500 tabular exp-no">{{ loop.index }}</td>
              <td class="px-3 py-2.5"><span class="px-2 py-0.5 rounded bg-indigo-500/15 text-indigo-300 font-semibold text-[11px]">{{ e.semester }}</span></td>
              <td class="px-3 py-2.5 text-slate-400 tabular whitespace-nowrap">{{ e.tanggal }}</td>
              <td class="px-3.5 py-2.5 text-slate-100"><div class="font-medium">{{ e.nama_barang }}</div>{% if e.keterangan %}<div class="text-[11px] text-slate-400 mt-0.5">{{ e.keterangan }}</div>{% endif %}</td>
              <td class="px-3 py-2.5 text-center tabular text-slate-200">{{ e.jumlah }}</td>
              <td class="px-3 py-2.5 text-right tabular text-slate-300 whitespace-nowrap">{{ e.harga_satuan | rp }}</td>
              <td class="px-3 py-2.5 text-right tabular font-semibold text-amber-300 whitespace-nowrap">{{ e.total_harga | rp }}</td>
            </tr>
            {% else %}<tr><td colspan="7" class="px-4 py-6 text-center text-slate-500">Belum ada pengeluaran tercatat.</td></tr>{% endfor %}
          </tbody>
          <tfoot class="bg-slate-800/70 border-t-2 border-slate-700 font-semibold">
            <tr><td colspan="4" class="px-3.5 py-3 text-slate-200 uppercase text-right">Total Pengeluaran</td><td class="px-3 py-3 text-center tabular text-slate-200" id="exp-sum-qty">{{ summary.expense_qty_total }}</td><td></td><td class="px-3.5 py-3 text-right tabular text-amber-300 whitespace-nowrap" id="exp-sum-total">{{ summary.grand_out | rp }}</td></tr>
          </tfoot>
        </table>
      </div>
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col">
      <h2 class="text-base font-semibold text-white">Aktivitas Terbaru</h2>
      <p class="text-xs text-slate-400 mb-3">Riwayat kas masuk & pengeluaran</p>
      <div class="space-y-2 max-h-[420px] overflow-y-auto pr-1 text-xs">
        {% for lg in summary.recent_logs %}
        <div class="p-3 rounded-xl bg-slate-950/60 border border-slate-800/90 flex items-start justify-between gap-2">
          <div class="min-w-0">
            <div class="flex items-center gap-1.5"><span class="px-1.5 py-0.5 rounded text-[9px] font-bold uppercase {{ 'bg-emerald-500/15 text-emerald-300' if lg.kind == 'in' else 'bg-amber-500/15 text-amber-300' }}">{{ 'Masuk' if lg.kind == 'in' else 'Keluar' }}</span><span class="font-semibold text-slate-100 truncate">{{ lg.judul }}</span></div>
            <div class="text-slate-400 text-[11px] mt-1">{{ lg.sub }}{% if lg.waktu %} • {{ lg.waktu }}{% endif %}</div>
          </div>
          <div class="font-bold tabular whitespace-nowrap {{ 'text-emerald-400' if lg.kind == 'in' else 'text-amber-300' }}">{{ '+' if lg.kind == 'in' else '-' }}{{ lg.nominal | num }}</div>
        </div>
        {% else %}<p class="text-slate-500">Belum ada aktivitas tercatat.</p>{% endfor %}
      </div>
    </div>
  </section>

  <section class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
    <div class="p-5 border-b border-slate-800"><h2 class="text-base font-semibold text-white">Rekapitulasi Keuangan Per Semester (S1 – S8)</h2></div>
    <div class="overflow-x-auto">
      <table class="w-full text-xs text-left border-collapse">
        <thead class="uppercase bg-slate-800/60 text-slate-300 border-b border-slate-700/80"><tr><th class="px-5 py-3">Semester</th><th class="px-5 py-3">Periode</th><th class="px-5 py-3 text-right">Kas Masuk</th><th class="px-5 py-3 text-right">Pengeluaran</th><th class="px-5 py-3 text-right">Selisih / Saldo</th></tr></thead>
        <tbody class="divide-y divide-slate-800/70">
          {% for c, p, _ in semesters_meta %}{% set s = summary.semesters[c] %}
          <tr class="hover:bg-slate-800/35 {{ 'bg-indigo-950/20' if c == summary.active_semester else '' }}">
            <td class="px-5 py-2.5 font-bold text-indigo-300">{{ c }}{% if c == summary.active_semester %} <span class="ml-1 text-[9px] uppercase px-1.5 py-0.5 rounded bg-indigo-500/20 text-indigo-200">Aktif</span>{% endif %}</td>
            <td class="px-5 py-2.5 text-slate-300">{{ p }}</td>
            <td class="px-5 py-2.5 text-right tabular text-sky-300">{{ s.kas_masuk | rp }}</td>
            <td class="px-5 py-2.5 text-right tabular text-amber-300">{{ s.pengeluaran | rp }}</td>
            <td class="px-5 py-2.5 text-right tabular font-semibold {{ 'text-emerald-300' if s.selisih >= 0 else 'text-rose-400' }}">{{ s.selisih | rp }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot class="bg-slate-800/70 border-t-2 border-slate-700 font-bold">
          <tr><td colspan="2" class="px-5 py-3 uppercase text-slate-200">Total Keseluruhan (S1 – S8)</td><td class="px-5 py-3 text-right tabular text-sky-300">{{ summary.grand_in | rp }}</td><td class="px-5 py-3 text-right tabular text-amber-300">{{ summary.grand_out | rp }}</td><td class="px-5 py-3 text-right tabular text-emerald-300">{{ summary.grand_balance | rp }}</td></tr>
        </tfoot>
      </table>
    </div>
  </section>

  <footer class="text-center text-[11px] text-slate-500 py-2 flex flex-col sm:flex-row items-center justify-center gap-2">
    <span>Laporan Transparansi Kas Kelas 01SIFE006</span><span class="hidden sm:inline">•</span><a href="/admin" class="text-slate-600 hover:text-indigo-400">Portal Bendahara</a>
  </footer>
</div>

<script>
const SEM_MONTHS={{ sem_months_json|tojson }},SEM_DATA={{ sem_chart_json|tojson }},TABLES_DATA={{ tables_json|tojson }},ACTIVE_SEM={{ summary.active_semester|tojson }},ACTIVE_MONTH={{ summary.active_month|tojson }};
function fmtRp(n){return 'Rp '+Number(n||0).toLocaleString('id-ID');}
function showSem(c,period){document.querySelectorAll('.sem-tab').forEach(e=>e.classList.add('hidden'));document.getElementById('tab-'+c).classList.remove('hidden');document.querySelectorAll('.sem-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white','shadow');b.classList.add('text-slate-400','hover:text-white','hover:bg-slate-800');});const a=document.getElementById('btn-'+c);if(a){a.classList.remove('text-slate-400','hover:text-white','hover:bg-slate-800');a.classList.add('bg-indigo-600','text-white','shadow');}const lbl=document.getElementById('sem-period-label');if(lbl)lbl.textContent=`Periode: ${c} (${period})`;filterStudents();}
function filterStudents(){const q=document.getElementById('search-student').value.toLowerCase().trim(),st=document.getElementById('filter-status').value,act=document.querySelector('.sem-tab:not(.hidden)');let vis=0;document.querySelectorAll('.student-row').forEach(r=>{const mn=(r.dataset.name||'').includes(q),pd=r.dataset.paid==='1',sh=mn&&(st==='all'||(st==='paid'&&pd)||(st==='unpaid'&&!pd));r.style.display=sh?'':'none';if(sh&&act&&act.contains(r))vis++;});const vc=document.getElementById('visible-count');if(vc)vc.textContent=`Menampilkan ${vis} mahasiswa`;}
function filterExpenses(){const sem=document.getElementById('exp-sem-filter').value;let idx=1,qty=0,tot=0;document.querySelectorAll('.exp-row').forEach(r=>{const sh=(sem==='ALL'||r.dataset.sem===sem);r.style.display=sh?'':'none';if(sh){r.querySelector('.exp-no').textContent=idx++;qty+=Number(r.dataset.qty||0);tot+=Number(r.dataset.total||0);}});document.getElementById('exp-sum-qty').textContent=qty;document.getElementById('exp-sum-total').textContent=fmtRp(tot);}
function renderUnpaidMonths(){const s=document.getElementById('unpaid-sem').value;document.getElementById('unpaid-month').innerHTML=(SEM_MONTHS[s]||[]).map(m=>`<option value="${m}" ${s===ACTIVE_SEM&&m===ACTIVE_MONTH?'selected':''}>${m}</option>`).join('');}
function renderUnpaidList(){const s=document.getElementById('unpaid-sem').value,m=document.getElementById('unpaid-month').value,u=(TABLES_DATA[s]||[]).filter(r=>!(r.months_map[m]>0));document.getElementById('unpaid-count').textContent=`${u.length} mahasiswa belum lunas (${s} — ${m})`;document.getElementById('unpaid-list').innerHTML=u.length?u.map(x=>`<div class="px-3 py-1.5 rounded-lg bg-slate-950/70 border border-slate-800/80 flex items-center gap-2"><span class="text-slate-500 tabular w-5">${x.no_urut}.</span><span class="text-slate-200 truncate">${x.nama}</span></div>`).join(''):'<div class="text-emerald-400 font-semibold py-3 text-center bg-emerald-500/10 rounded-xl border border-emerald-500/20">🎉 Semua mahasiswa sudah lunas!</div>';}
renderUnpaidMonths();renderUnpaidList();
const ctx=document.getElementById('kasChart');
if(ctx&&window.Chart){new Chart(ctx,{type:'bar',data:{labels:SEM_DATA.labels,datasets:[{label:'Kas Masuk',data:SEM_DATA.in_vals,backgroundColor:'rgba(56,189,248,0.85)',borderRadius:6},{label:'Pengeluaran',data:SEM_DATA.out_vals,backgroundColor:'rgba(251,191,36,0.85)',borderRadius:6}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:'#cbd5e1',font:{size:11}}},tooltip:{callbacks:{label:(c)=>`${c.dataset.label}: ${fmtRp(c.parsed.y)}`}}},scales:{x:{ticks:{color:'#94a3b8'},grid:{display:false}},y:{ticks:{color:'#94a3b8',callback:(v)=>v>=1000000?(v/1000000)+'jt':(v>=1000?(v/1000)+'rb':v)},grid:{color:'rgba(148,163,184,0.12)'}}}}});}
</script></body></html>"""


ADMIN_LOGIN_HTML = r"""<!DOCTYPE html>
<html lang="id"><head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Login Bendahara — Kas Kelas 01SIFE006</title>
<script src="https://cdn.tailwindcss.com"></script>
</head><body class="bg-slate-950 text-slate-100 min-h-screen flex items-center justify-center p-4 font-sans antialiased">
<div class="w-full max-w-sm bg-slate-900 border border-slate-800 rounded-2xl p-6 space-y-5 shadow-2xl">
  <div class="text-center space-y-1"><div class="text-3xl">🔐</div><h1 class="text-xl font-bold text-white">Portal Bendahara</h1><p class="text-xs text-slate-400">Kelola kas, nominal iuran & pengeluaran 01SIFE006</p></div>
  {% if msg %}<div class="px-3.5 py-2.5 rounded-xl border text-xs text-center {{ 'bg-emerald-950/70 border-emerald-700 text-emerald-200' if status == 'ok' else 'bg-rose-950/70 border-rose-700 text-rose-200' }}">{{ msg }}</div>{% endif %}
  <form method="POST" action="/admin/login" class="space-y-4">
    <div><label class="block text-xs font-medium text-slate-300 mb-1.5">PIN Bendahara</label><input type="password" name="pin" inputmode="numeric" autofocus required placeholder="Masukkan PIN" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-4 py-2.5 text-sm text-center tracking-[0.35em]"/></div>
    <button type="submit" class="w-full bg-indigo-600 hover:bg-indigo-500 text-white font-semibold py-2.5 rounded-xl text-sm">Masuk Panel Bendahara</button>
  </form>
  <div class="text-center pt-2 border-t border-slate-800"><a href="/" class="text-xs text-slate-400 hover:text-indigo-300">← Kembali ke Dashboard Kelas</a></div>
</div></body></html>"""


ADMIN_HTML = r"""<!DOCTYPE html>
<html lang="id"><head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Panel Bendahara — Kas Kelas 01SIFE006</title>
<script src="https://cdn.tailwindcss.com"></script>
<style>.tabular{font-variant-numeric:tabular-nums}.sticky-col{position:sticky;left:0;z-index:10}</style>
</head><body class="bg-slate-950 text-slate-100 min-h-screen font-sans antialiased">
<div class="max-w-7xl mx-auto px-4 sm:px-6 py-6 space-y-6">
  <header class="bg-slate-900 border border-indigo-500/30 rounded-2xl p-5 flex flex-col md:flex-row md:items-center md:justify-between gap-4">
    <div>
      <span class="text-[11px] uppercase tracking-wider px-2.5 py-0.5 rounded-full bg-indigo-500/20 text-indigo-300 font-semibold">Mode Bendahara • Sesi Aktif</span>
      <h1 class="text-xl sm:text-2xl font-bold text-white mt-1.5">Kelola Kas Kelas 01SIFE006</h1>
      <p class="text-xs text-slate-400">Edit nominal iuran, tambah/edit/hapus pengeluaran, data mahasiswa & admin WA.</p>
    </div>
    <div class="flex flex-wrap gap-2">
      <a href="/" target="_blank" class="bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 font-semibold px-3.5 py-2 rounded-xl text-xs">🌐 Dashboard Publik</a>
      <a href="/download-excel" class="bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-3.5 py-2 rounded-xl text-xs">📥 Download Excel</a>
      <form method="POST" action="/admin/logout"><button type="submit" class="bg-rose-600/20 hover:bg-rose-600/35 text-rose-300 border border-rose-500/40 font-semibold px-3.5 py-2 rounded-xl text-xs">🔒 Kunci</button></form>
    </div>
  </header>

  {% if msg %}
  <div class="px-4 py-3 rounded-xl border text-sm flex items-center justify-between {{ 'bg-emerald-950/70 border-emerald-700 text-emerald-200' if status == 'ok' else 'bg-rose-950/70 border-rose-700 text-rose-200' }}">
    <span>{{ msg }}</span><a href="/admin?tab={{ active_tab }}&sem={{ active_sem }}" class="text-xs opacity-70 hover:opacity-100 ml-4">✕</a>
  </div>
  {% endif %}

  <section class="grid grid-cols-2 lg:grid-cols-4 gap-3">
    <div class="bg-slate-900 border border-slate-800 rounded-xl p-4"><p class="text-[11px] text-slate-400 uppercase">Kas Masuk</p><p class="text-lg sm:text-xl font-bold text-sky-400 tabular mt-1">{{ summary.grand_in | rp }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-xl p-4"><p class="text-[11px] text-slate-400 uppercase">Pengeluaran</p><p class="text-lg sm:text-xl font-bold text-amber-400 tabular mt-1">{{ summary.grand_out | rp }}</p></div>
    <div class="bg-slate-900 border border-emerald-500/25 rounded-xl p-4"><p class="text-[11px] text-slate-400 uppercase">Saldo Kas</p><p class="text-lg sm:text-xl font-bold text-emerald-400 tabular mt-1">{{ summary.grand_balance | rp }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-xl p-4"><p class="text-[11px] text-slate-400 uppercase">Lunas {{ summary.active_semester }} {{ summary.active_month[:3] }}</p><p class="text-lg sm:text-xl font-bold text-indigo-300 tabular mt-1">{{ summary.paid_active_count }}/{{ summary.student_count }} ({{ summary.paid_active_pct }}%)</p></div>
  </section>

  <nav class="flex flex-wrap gap-1.5 bg-slate-900 p-1.5 border border-slate-800 rounded-2xl">
    {% for tid, tlbl in [('iuran','💰 Iuran Mahasiswa'),('keluar','💸 Pengeluaran Kas'),('mahasiswa','👥 Data Mahasiswa'),('wa','👮 Admin WA'),('sistem','🛠️ Sistem & Log')] %}
    <button type="button" onclick="showTab('{{ tid }}')" id="tab-btn-{{ tid }}" class="atab-btn px-4 py-2 rounded-xl text-xs font-semibold transition {{ 'bg-indigo-600 text-white shadow' if active_tab == tid else 'text-slate-400 hover:text-white hover:bg-slate-800' }}">{{ tlbl }}</button>
    {% endfor %}
  </nav>

  <!-- TAB 1: IURAN -->
  <section id="tab-pane-iuran" class="atab-pane space-y-5 {{ '' if active_tab == 'iuran' else 'hidden' }}">
    <div class="grid grid-cols-1 lg:grid-cols-3 gap-5">
      <form method="POST" action="/admin/iuran-bulk" class="lg:col-span-2 bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-4">
        <div><h2 class="text-base font-semibold text-sky-300">Input / Edit Iuran Cepat (Multi-Bulan)</h2><p class="text-xs text-slate-400">Centang bulan lalu atur nominal baru (misal 10000 menjadi 15000, atau 0 untuk hapus).</p></div>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div class="sm:col-span-2"><label class="block text-[11px] text-slate-400 mb-1">Mahasiswa</label><select name="no_urut" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs">{% for st in summary.students %}<option value="{{ st.no_urut }}">{{ st.no_urut }}. {{ st.nama }}</option>{% endfor %}</select></div>
          <div><label class="block text-[11px] text-slate-400 mb-1">Semester</label><select name="semester" id="bulk-sem" onchange="renderBulkMonths()" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == active_sem else '' }}>{{ c }}</option>{% endfor %}</select></div>
        </div>
        <div><label class="block text-[11px] text-slate-400 mb-1.5">Pilih Bulan</label><div id="bulk-months-box" class="grid grid-cols-3 sm:grid-cols-6 gap-2"></div></div>
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
          <div>
            <label class="block text-[11px] text-slate-400 mb-1">Nominal Baru (Rp)</label>
            <input type="number" name="nominal" id="bulk-nom" value="10000" min="0" step="1000" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs tabular"/>
            <div class="flex gap-1 mt-1.5">
              <button type="button" onclick="document.getElementById('bulk-nom').value=10000" class="text-[10px] px-2 py-0.5 rounded bg-slate-800 text-slate-300">10rb</button>
              <button type="button" onclick="document.getElementById('bulk-nom').value=15000" class="text-[10px] px-2 py-0.5 rounded bg-slate-800 text-slate-300">15rb</button>
              <button type="button" onclick="document.getElementById('bulk-nom').value=30000" class="text-[10px] px-2 py-0.5 rounded bg-slate-800 text-slate-300">30rb</button>
              <button type="button" onclick="document.getElementById('bulk-nom').value=0" class="text-[10px] px-2 py-0.5 rounded bg-rose-950 text-rose-300">0</button>
            </div>
          </div>
          <div><label class="block text-[11px] text-slate-400 mb-1">Catatan (opsional)</label><input type="text" name="catatan" placeholder="Kosongkan jika tetap" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
          <button type="submit" class="bg-sky-600 hover:bg-sky-500 text-white font-semibold py-2.5 rounded-xl text-xs">💾 Simpan Iuran</button>
        </div>
      </form>

      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col">
        <div class="flex items-center justify-between gap-2 mb-2"><h2 class="text-sm font-semibold text-white">Salin Pengingat WA</h2><button type="button" onclick="copyUnpaidWA()" class="text-[11px] bg-emerald-600 hover:bg-emerald-500 text-white px-2.5 py-1 rounded-lg font-semibold">📋 Salin</button></div>
        <div class="grid grid-cols-2 gap-2 mb-2">
          <select id="wa-sem" onchange="renderWaMonths();renderWaList();" class="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == active_sem else '' }}>{{ c }}</option>{% endfor %}</select>
          <select id="wa-month" onchange="renderWaList()" class="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs"></select>
        </div>
        <p id="wa-count" class="text-[11px] text-slate-400 mb-2"></p>
        <div id="wa-list" class="max-h-40 overflow-y-auto space-y-1 text-[11px]"></div>
      </div>
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
      <div class="p-4 sm:p-5 border-b border-slate-800 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
        <div><h2 class="text-base font-semibold text-white">Edit Nominal Iuran Per Sel</h2><p class="text-xs text-slate-400">Klik angka atau "—" pada bulan mana saja (misal ubah 10.000 ke 15.000).</p></div>
        <div class="flex flex-wrap items-center gap-2">
          <input type="text" id="adm-search-st" oninput="filterAdmStudents()" placeholder="🔍 Cari nama..." class="bg-slate-950 border border-slate-700 rounded-xl px-3 py-1.5 text-xs"/>
          <div class="inline-flex flex-wrap gap-1 p-1 bg-slate-950 border border-slate-800 rounded-xl">
            {% for c,_,_ in semesters_meta %}<button type="button" onclick="showAdmSem('{{ c }}')" id="asem-btn-{{ c }}" class="asem-btn px-2.5 py-1 rounded-lg text-xs font-semibold {{ 'bg-indigo-600 text-white' if c == active_sem else 'text-slate-400 hover:text-white' }}">{{ c }}</button>{% endfor %}
          </div>
        </div>
      </div>

      {% for code, period, months in semesters_meta %}
      {% set sinfo = summary.semesters[code] %}
      <div id="asem-tab-{{ code }}" class="asem-tab overflow-x-auto {{ '' if code == active_sem else 'hidden' }}">
        <table class="w-full text-xs text-left border-collapse">
          <thead class="uppercase bg-slate-800/70 text-slate-300 border-b border-slate-700">
            <tr>
              <th class="px-2 py-2.5 w-10 min-w-[40px] max-w-[40px] text-center sticky-col bg-slate-800">No</th>
              <th class="px-3 py-2.5 min-w-[200px] sticky left-10 bg-slate-800 z-10 border-r border-slate-700/60">Nama Mahasiswa/i</th>
              {% for m in months %}<th class="px-2 py-2.5 text-right min-w-[78px]">{{ m[:3] }}</th>{% endfor %}
              <th class="px-3 py-2.5 text-right min-w-[96px] border-l border-slate-700/60">Total</th>
              <th class="px-3 py-2.5 min-w-[120px]">Catatan</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-slate-800/70">
            {% for row in summary.semester_tables[code] %}
            <tr class="adm-st-row hover:bg-slate-800/35" data-name="{{ row.nama.lower() }}">
              <td class="px-2 py-2 w-10 min-w-[40px] max-w-[40px] text-center text-slate-500 tabular sticky-col bg-slate-900">{{ row.no_urut }}</td>
              <td class="px-3 py-2 font-medium text-slate-100 whitespace-nowrap sticky left-10 bg-slate-900 z-10 border-r border-slate-800">{{ row.nama }}</td>
              {% for m in months %}{% set val = row.months_map[m] %}
              <td class="px-2 py-2 text-right tabular">
                <button type="button" onclick="openIuranModal(this)" data-no="{{ row.no_urut }}" data-nama="{{ row.nama }}" data-sem="{{ code }}" data-bulan="{{ m }}" data-val="{{ val }}" data-catatan="{{ row.catatan }}"
                  class="px-2 py-0.5 rounded-md transition border {{ 'bg-emerald-500/10 border-emerald-500/20 text-emerald-400 font-semibold hover:bg-emerald-500/25' if val > 0 else 'border-transparent text-slate-500 hover:bg-indigo-500/20 hover:text-indigo-200' }}">{{ val | num if val > 0 else '—' }}</button>
              </td>
              {% endfor %}
              <td class="px-3 py-2 text-right font-bold tabular text-sky-300 border-l border-slate-800 whitespace-nowrap">{{ row.total | rp }}</td>
              <td class="px-3 py-2 text-slate-400 text-[11px]">{{ row.catatan or '—' }}</td>
            </tr>
            {% endfor %}
          </tbody>
          <tfoot class="bg-slate-800/70 border-t-2 border-slate-700 font-semibold">
            <tr>
              <td class="px-2 py-2.5 w-10 min-w-[40px] max-w-[40px] sticky-col bg-slate-800"></td>
              <td class="px-3 py-2.5 uppercase sticky left-10 bg-slate-800 z-10 border-r border-slate-700/60">Total {{ code }}</td>
              {% for m in months %}<td class="px-2 py-2.5 text-right tabular text-sky-300">{{ sinfo.month_totals[m] | num if sinfo.month_totals[m] > 0 else '—' }}</td>{% endfor %}
              <td class="px-3 py-2.5 text-right tabular text-emerald-300 border-l border-slate-700/60">{{ sinfo.kas_masuk | rp }}</td>
              <td></td>
            </tr>
          </tfoot>
        </table>
      </div>
      {% endfor %}
    </div>
  </section>

  <!-- TAB 2: PENGELUARAN -->
  <section id="tab-pane-keluar" class="atab-pane space-y-5 {{ '' if active_tab == 'keluar' else 'hidden' }}">
    <form method="POST" action="/admin/pengeluaran/add" class="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-4">
      <div><h2 class="text-base font-semibold text-amber-300">Tambah Pengeluaran Baru</h2><p class="text-xs text-slate-400">Total otomatis = Qty × Harga Satuan.</p></div>
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-3 items-end">
        <div class="lg:col-span-1"><label class="block text-[11px] text-slate-400 mb-1">Sem</label><select name="semester" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-2 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == summary.active_semester else '' }}>{{ c }}</option>{% endfor %}</select></div>
        <div class="lg:col-span-2"><label class="block text-[11px] text-slate-400 mb-1">Tanggal</label><input type="date" name="tanggal" value="{{ today_str }}" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs"/></div>
        <div class="lg:col-span-3"><label class="block text-[11px] text-slate-400 mb-1">Nama Barang / Keperluan</label><input type="text" name="nama_barang" placeholder="Contoh: Spidol Boardmarker" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
        <div class="lg:col-span-1"><label class="block text-[11px] text-slate-400 mb-1">Qty</label><input type="number" name="jumlah" id="add-exp-qty" value="1" min="1" oninput="calcAddExp()" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs tabular"/></div>
        <div class="lg:col-span-2"><label class="block text-[11px] text-slate-400 mb-1">Harga Satuan (Rp)</label><input type="number" name="harga_satuan" id="add-exp-hrg" min="1" placeholder="15000" oninput="calcAddExp()" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs tabular"/></div>
        <div class="lg:col-span-2"><label class="block text-[11px] text-slate-400 mb-1">Keterangan</label><input type="text" name="keterangan" placeholder="Toko / nota" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
        <div class="lg:col-span-1"><button type="submit" class="w-full bg-amber-600 hover:bg-amber-500 text-white font-semibold py-2 rounded-xl text-xs">+ Catat</button></div>
      </div>
      <div class="text-xs text-slate-400">Estimasi Total: <b class="text-amber-300 tabular" id="add-exp-preview">Rp 0</b></div>
    </form>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
      <div class="p-5 border-b border-slate-800"><h2 class="text-base font-semibold text-white">Daftar Pengeluaran (Edit Nominal / Hapus)</h2></div>
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left border-collapse">
          <thead class="uppercase bg-slate-800/70 text-slate-300 border-b border-slate-700">
            <tr><th class="px-3.5 py-3 text-center w-10">No</th><th class="px-3 py-3 w-14">Sem</th><th class="px-3 py-3 w-24">Tanggal</th><th class="px-3.5 py-3 min-w-[180px]">Keperluan</th><th class="px-3 py-3 text-center w-12">Qty</th><th class="px-3 py-3 text-right min-w-[100px]">Harga Satuan</th><th class="px-3.5 py-3 text-right min-w-[100px]">Total</th><th class="px-3.5 py-3 text-center w-36">Aksi</th></tr>
          </thead>
          <tbody class="divide-y divide-slate-800/70">
            {% for e in summary.expenses %}
            <tr class="hover:bg-slate-800/35">
              <td class="px-3.5 py-2.5 text-center text-slate-500 tabular">{{ loop.index }}</td>
              <td class="px-3 py-2.5"><span class="px-2 py-0.5 rounded bg-indigo-500/15 text-indigo-300 font-semibold text-[11px]">{{ e.semester }}</span></td>
              <td class="px-3 py-2.5 text-slate-400 tabular whitespace-nowrap">{{ e.tanggal }}</td>
              <td class="px-3.5 py-2.5"><div class="font-medium text-slate-100">{{ e.nama_barang }}</div>{% if e.keterangan %}<div class="text-[11px] text-slate-400">{{ e.keterangan }}</div>{% endif %}</td>
              <td class="px-3 py-2.5 text-center tabular">{{ e.jumlah }}</td>
              <td class="px-3 py-2.5 text-right tabular text-slate-300 whitespace-nowrap">{{ e.harga_satuan | rp }}</td>
              <td class="px-3 py-2.5 text-right tabular font-semibold text-amber-300 whitespace-nowrap">{{ e.total_harga | rp }}</td>
              <td class="px-3.5 py-2.5">
                <div class="flex items-center justify-center gap-1.5">
                  <button type="button" onclick="openExpModal(this)" data-id="{{ e.id }}" data-sem="{{ e.semester }}" data-tgl="{{ e.tanggal }}" data-brg="{{ e.nama_barang }}" data-qty="{{ e.jumlah }}" data-hrg="{{ e.harga_satuan }}" data-ket="{{ e.keterangan }}" class="px-2.5 py-1 rounded-lg bg-sky-500/15 hover:bg-sky-500/30 text-sky-300 border border-sky-500/30 font-semibold text-[11px]">Edit</button>
                  <form method="POST" action="/admin/pengeluaran/delete" data-confirm="Hapus pengeluaran {{ e.nama_barang }} ({{ e.total_harga | rp }})?" onsubmit="return confirm(this.dataset.confirm)"><input type="hidden" name="exp_id" value="{{ e.id }}"/><button type="submit" class="px-2.5 py-1 rounded-lg bg-rose-500/15 hover:bg-rose-500/30 text-rose-300 border border-rose-500/30 font-semibold text-[11px]">Hapus</button></form>
                </div>
              </td>
            </tr>
            {% else %}<tr><td colspan="8" class="px-4 py-6 text-center text-slate-500">Belum ada pengeluaran tercatat.</td></tr>{% endfor %}
          </tbody>
          <tfoot class="bg-slate-800/70 border-t-2 border-slate-700 font-semibold">
            <tr><td colspan="4" class="px-3.5 py-3 text-right uppercase text-slate-200">Total Pengeluaran</td><td class="px-3 py-3 text-center tabular">{{ summary.expense_qty_total }}</td><td></td><td class="px-3.5 py-3 text-right tabular text-amber-300 whitespace-nowrap">{{ summary.grand_out | rp }}</td><td></td></tr>
          </tfoot>
        </table>
      </div>
    </div>
  </section>

  <!-- TAB 3: MAHASISWA -->
  <section id="tab-pane-mahasiswa" class="atab-pane space-y-5 {{ '' if active_tab == 'mahasiswa' else 'hidden' }}">
    <form method="POST" action="/admin/mahasiswa/add" class="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3">
      <h2 class="text-base font-semibold text-emerald-300">Tambah Mahasiswa Baru</h2>
      <div class="grid grid-cols-1 sm:grid-cols-12 gap-3 items-end">
        <div class="sm:col-span-2"><label class="block text-[11px] text-slate-400 mb-1">No Urut</label><input type="number" name="no_urut" min="1" placeholder="Otomatis" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs tabular"/></div>
        <div class="sm:col-span-5"><label class="block text-[11px] text-slate-400 mb-1">Nama Lengkap</label><input type="text" name="nama" required placeholder="Nama mahasiswa" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
        <div class="sm:col-span-3"><label class="block text-[11px] text-slate-400 mb-1">Catatan</label><input type="text" name="catatan" placeholder="Opsional" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
        <div class="sm:col-span-2"><button type="submit" class="w-full bg-emerald-600 hover:bg-emerald-500 text-white font-semibold py-2 rounded-xl text-xs">+ Tambah</button></div>
      </div>
    </form>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
      <div class="p-4 border-b border-slate-800"><h2 class="text-base font-semibold text-white">Daftar Mahasiswa ({{ summary.student_count }})</h2></div>
      <div class="overflow-x-auto max-h-[480px] overflow-y-auto">
        <table class="w-full text-xs text-left border-collapse">
          <thead class="uppercase bg-slate-800/70 text-slate-300 sticky top-0"><tr><th class="px-4 py-2.5 w-14 text-center">No</th><th class="px-4 py-2.5">Nama Lengkap</th><th class="px-4 py-2.5">Catatan</th><th class="px-4 py-2.5 w-36 text-center">Aksi</th></tr></thead>
          <tbody class="divide-y divide-slate-800/70">
            {% for st in summary.students %}
            <tr class="hover:bg-slate-800/35">
              <td class="px-4 py-2 text-center text-slate-500 tabular">{{ st.no_urut }}</td><td class="px-4 py-2 font-medium text-slate-100">{{ st.nama }}</td><td class="px-4 py-2 text-slate-400">{{ st.catatan or '—' }}</td>
              <td class="px-4 py-2"><div class="flex items-center justify-center gap-1.5">
                <button type="button" onclick="openStModal(this)" data-no="{{ st.no_urut }}" data-nama="{{ st.nama }}" data-cat="{{ st.catatan }}" class="px-2.5 py-1 rounded-lg bg-sky-500/15 text-sky-300 border border-sky-500/30 font-semibold text-[11px]">Edit</button>
                <form method="POST" action="/admin/mahasiswa/delete" data-confirm="Hapus {{ st.nama }}? Riwayat iurannya juga terhapus!" onsubmit="return confirm(this.dataset.confirm)"><input type="hidden" name="no_urut" value="{{ st.no_urut }}"/><button type="submit" class="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-300 border border-rose-500/30 font-semibold text-[11px]">Hapus</button></form>
              </div></td>
            </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
    </div>
  </section>

  <!-- TAB 4: ADMIN WA -->
  <section id="tab-pane-wa" class="atab-pane {{ '' if active_tab == 'wa' else 'hidden' }}">
    <div class="grid grid-cols-1 lg:grid-cols-2 gap-5 bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <form method="POST" action="/admin/wa-admin/add" class="space-y-3">
        <h2 class="text-base font-semibold text-emerald-300">Tambah Nomor / LID Admin WA</h2>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <input type="text" name="label" placeholder="Nama (cth: Tatag)" required class="bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/>
          <input type="text" name="phone" placeholder="0812xxxxxxxx / LID" required class="bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/>
        </div>
        <button type="submit" class="bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-4 py-2 rounded-xl text-xs">+ Tambah Admin</button>
      </form>
      <div class="divide-y divide-slate-800 text-xs max-h-72 overflow-y-auto">
        {% for adm in summary.admins %}
        <div class="py-2.5 flex items-center justify-between gap-2">
          <div><b class="text-slate-100">{{ adm.label }}</b> <span class="text-slate-400 tabular">({{ adm.phone }})</span></div>
          {% if adm.protected %}<span class="text-[10px] px-2 py-0.5 rounded-full bg-slate-800 text-slate-400">Utama</span>
          {% else %}<form method="POST" action="/admin/wa-admin/delete" data-confirm="Hapus admin {{ adm.label }}?" onsubmit="return confirm(this.dataset.confirm)"><input type="hidden" name="phone" value="{{ adm.phone }}"/><button type="submit" class="px-2.5 py-1 rounded-lg bg-rose-500/15 text-rose-300 border border-rose-500/30 font-semibold text-[11px]">Hapus</button></form>{% endif %}
        </div>
        {% endfor %}
      </div>
    </div>
  </section>

  <!-- TAB 5: SISTEM & LOG -->
  <section id="tab-pane-sistem" class="atab-pane {{ '' if active_tab == 'sistem' else 'hidden' }}">
    <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3">
        <h2 class="text-base font-semibold text-purple-300">Log Webhook Masuk (20 Terakhir)</h2>
        <div class="max-h-72 overflow-y-auto space-y-2 text-xs">
          {% for wh in summary.webhooks %}
          <div class="p-2.5 rounded-xl bg-slate-950/70 border border-slate-800 flex items-center justify-between gap-2">
            <div class="min-w-0">
              <div class="truncate"><span class="text-slate-400">[{{ wh.time }}]</span> <b class="{{ 'text-emerald-400' if wh.is_admin else 'text-amber-300' }}">{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}</b> → "{{ wh.text[:32] }}"</div>
              <div class="text-[10px] text-slate-500">HP: {{ wh.member_phone or '-' }} | LID: {{ wh.member_lid or '-' }} | Grup: {{ 'Ya' if wh.is_group else 'Japri' }}</div>
            </div>
            {% if not wh.is_admin and (wh.fallback_phone or wh.member_phone or wh.member_lid) %}
            <form method="POST" action="/admin/wa-admin/add" class="shrink-0"><input type="hidden" name="phone" value="{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}"/><input type="hidden" name="label" value="Admin Grup"/><button type="submit" class="bg-emerald-600 text-white px-2.5 py-1 rounded-lg text-[10px] font-semibold">+ Admin</button></form>
            {% endif %}
          </div>
          {% else %}<p class="text-slate-500">Belum ada webhook masuk tercatat.</p>{% endfor %}
        </div>
      </div>
      <div class="space-y-4">
        <form method="POST" action="/admin/test-wa" class="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3">
          <h2 class="text-base font-semibold text-cyan-300">Tes Kirim Pesan WA (Fonnte)</h2>
          <input type="text" name="target" placeholder="6285797350344 atau 120363...@g.us" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/>
          <input type="text" name="message" value="Tes koneksi Bot Kas Kelas 01SIFE006." required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/>
          <button type="submit" class="w-full bg-cyan-600 hover:bg-cyan-500 text-white font-semibold py-2 rounded-xl text-xs">Kirim Tes WA</button>
        </form>
        <div class="bg-slate-900 border border-rose-900/60 rounded-2xl p-5 flex items-center justify-between gap-3">
          <div class="text-xs"><b class="text-amber-300">Reset Master Excel</b><p class="text-[11px] text-slate-400">Kembalikan semua data ke master awal Excel.</p></div>
          <form method="POST" action="/admin/reset-excel" onsubmit="return confirm('Timpa semua perubahan manual ke master awal Excel?')"><button type="submit" class="bg-amber-600/20 text-amber-300 border border-amber-500/40 font-semibold px-3.5 py-2 rounded-xl text-xs">🔄 Sync Excel</button></form>
        </div>
      </div>
    </div>
  </section>
</div>

<div id="iuran-modal" class="hidden fixed inset-0 bg-black/75 backdrop-blur-sm z-50 flex items-center justify-center p-4">
  <div class="bg-slate-900 border border-slate-700 rounded-2xl p-5 w-full max-w-sm space-y-4">
    <div class="flex items-center justify-between"><h3 class="font-bold text-sky-300 text-sm">Edit Nominal Iuran</h3><button type="button" onclick="closeModal('iuran-modal')" class="text-slate-400">✕</button></div>
    <p id="im-title" class="text-xs text-slate-300 bg-slate-950/60 p-2.5 rounded-xl border border-slate-800"></p>
    <form method="POST" action="/admin/iuran" class="space-y-3">
      <input type="hidden" name="no_urut" id="im-no"/><input type="hidden" name="semester" id="im-sem"/><input type="hidden" name="bulan" id="im-bulan"/>
      <div>
        <label class="block text-[11px] text-slate-400 mb-1">Nominal Baru (Rp)</label>
        <input type="number" name="nominal" id="im-nominal" min="0" step="1000" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-sm tabular"/>
        <div class="flex gap-1.5 mt-2">
          <button type="button" onclick="document.getElementById('im-nominal').value=10000" class="flex-1 text-[11px] py-1 rounded-lg bg-slate-800 text-slate-200">10.000</button>
          <button type="button" onclick="document.getElementById('im-nominal').value=15000" class="flex-1 text-[11px] py-1 rounded-lg bg-slate-800 text-slate-200">15.000</button>
          <button type="button" onclick="document.getElementById('im-nominal').value=30000" class="flex-1 text-[11px] py-1 rounded-lg bg-slate-800 text-slate-200">30.000</button>
        </div>
      </div>
      <div><label class="block text-[11px] text-slate-400 mb-1">Catatan</label><input type="text" name="catatan" id="im-catatan" placeholder="Opsional" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
      <div class="flex gap-2 pt-1"><button type="submit" class="flex-1 bg-sky-600 hover:bg-sky-500 text-white font-semibold py-2 rounded-xl text-xs">Simpan</button><button type="button" onclick="document.getElementById('im-nominal').value=0;this.form.submit();" class="bg-rose-600/20 text-rose-300 border border-rose-500/40 font-semibold px-3 py-2 rounded-xl text-xs">Hapus (0)</button></div>
    </form>
  </div>
</div>

<div id="exp-modal" class="hidden fixed inset-0 bg-black/75 backdrop-blur-sm z-50 flex items-center justify-center p-4">
  <div class="bg-slate-900 border border-slate-700 rounded-2xl p-5 w-full max-w-md space-y-4">
    <div class="flex items-center justify-between"><h3 class="font-bold text-amber-300 text-sm">Edit Pengeluaran Kas</h3><button type="button" onclick="closeModal('exp-modal')" class="text-slate-400">✕</button></div>
    <form method="POST" action="/admin/pengeluaran/edit" class="space-y-3">
      <input type="hidden" name="exp_id" id="em-id"/>
      <div class="grid grid-cols-2 gap-3">
        <div><label class="block text-[11px] text-slate-400 mb-1">Semester</label><select name="semester" id="em-sem" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}">{{ c }}</option>{% endfor %}</select></div>
        <div><label class="block text-[11px] text-slate-400 mb-1">Tanggal</label><input type="date" name="tanggal" id="em-tgl" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-xs"/></div>
      </div>
      <div><label class="block text-[11px] text-slate-400 mb-1">Nama Barang / Keperluan</label><input type="text" name="nama_barang" id="em-brg" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
      <div class="grid grid-cols-2 gap-3">
        <div><label class="block text-[11px] text-slate-400 mb-1">Qty</label><input type="number" name="jumlah" id="em-qty" min="1" oninput="calcEditExp()" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs tabular"/></div>
        <div><label class="block text-[11px] text-slate-400 mb-1">Harga Satuan (Rp)</label><input type="number" name="harga_satuan" id="em-hrg" min="1" oninput="calcEditExp()" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs tabular"/></div>
      </div>
      <div class="px-3 py-2 rounded-xl bg-slate-950/70 border border-slate-800 text-xs flex justify-between"><span class="text-slate-400">Total Otomatis</span><b class="text-amber-300 tabular" id="em-total-preview">Rp 0</b></div>
      <div><label class="block text-[11px] text-slate-400 mb-1">Keterangan</label><input type="text" name="keterangan" id="em-ket" placeholder="Opsional" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
      <div class="flex gap-2 pt-1"><button type="submit" class="flex-1 bg-amber-600 hover:bg-amber-500 text-white font-semibold py-2 rounded-xl text-xs">Simpan Perubahan</button><button type="button" onclick="closeModal('exp-modal')" class="bg-slate-800 text-slate-300 px-4 py-2 rounded-xl text-xs">Batal</button></div>
    </form>
  </div>
</div>

<div id="st-modal" class="hidden fixed inset-0 bg-black/75 backdrop-blur-sm z-50 flex items-center justify-center p-4">
  <div class="bg-slate-900 border border-slate-700 rounded-2xl p-5 w-full max-w-sm space-y-4">
    <div class="flex items-center justify-between"><h3 class="font-bold text-emerald-300 text-sm">Edit Data Mahasiswa</h3><button type="button" onclick="closeModal('st-modal')" class="text-slate-400">✕</button></div>
    <form method="POST" action="/admin/mahasiswa/edit" class="space-y-3">
      <input type="hidden" name="no_urut" id="sm-no"/>
      <div><label class="block text-[11px] text-slate-400 mb-1">Nama Lengkap</label><input type="text" name="nama" id="sm-nama" required class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
      <div><label class="block text-[11px] text-slate-400 mb-1">Catatan</label><input type="text" name="catatan" id="sm-cat" placeholder="Opsional" class="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs"/></div>
      <div class="flex gap-2"><button type="submit" class="flex-1 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold py-2 rounded-xl text-xs">Simpan</button><button type="button" onclick="closeModal('st-modal')" class="bg-slate-800 text-slate-300 px-4 py-2 rounded-xl text-xs">Batal</button></div>
    </form>
  </div>
</div>

<script>
const SEM_MONTHS={{ sem_months_json|tojson }},TABLES_DATA={{ tables_json|tojson }},ACTIVE_SEM={{ summary.active_semester|tojson }},ACTIVE_MONTH={{ summary.active_month|tojson }},APP_URL={{ public_url|tojson }};
function fmtRp(n){return 'Rp '+Number(n||0).toLocaleString('id-ID');}
function closeModal(id){document.getElementById(id).classList.add('hidden');}
function showTab(id){document.querySelectorAll('.atab-pane').forEach(e=>e.classList.add('hidden'));document.getElementById('tab-pane-'+id).classList.remove('hidden');document.querySelectorAll('.atab-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white','shadow');b.classList.add('text-slate-400','hover:text-white','hover:bg-slate-800');});const a=document.getElementById('tab-btn-'+id);if(a){a.classList.remove('text-slate-400','hover:text-white','hover:bg-slate-800');a.classList.add('bg-indigo-600','text-white','shadow');}}
function showAdmSem(c){document.querySelectorAll('.asem-tab').forEach(e=>e.classList.add('hidden'));document.getElementById('asem-tab-'+c).classList.remove('hidden');document.querySelectorAll('.asem-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white');b.classList.add('text-slate-400','hover:text-white');});const a=document.getElementById('asem-btn-'+c);if(a){a.classList.remove('text-slate-400','hover:text-white');a.classList.add('bg-indigo-600','text-white');}}
function filterAdmStudents(){const q=document.getElementById('adm-search-st').value.toLowerCase().trim();document.querySelectorAll('.adm-st-row').forEach(r=>{r.style.display=(r.dataset.name||'').includes(q)?'':'none';});}
function renderBulkMonths(){const s=document.getElementById('bulk-sem').value;document.getElementById('bulk-months-box').innerHTML=(SEM_MONTHS[s]||[]).map(m=>`<label class="flex items-center gap-1.5 bg-slate-950 border border-slate-700 rounded-xl px-2.5 py-2 text-[11px] cursor-pointer"><input type="checkbox" name="bulan" value="${m}" ${s===ACTIVE_SEM&&m===ACTIVE_MONTH?'checked':''} class="accent-sky-500"/><span>${m.slice(0,3)}</span></label>`).join('');}
function renderWaMonths(){const s=document.getElementById('wa-sem').value;document.getElementById('wa-month').innerHTML=(SEM_MONTHS[s]||[]).map(m=>`<option value="${m}" ${s===ACTIVE_SEM&&m===ACTIVE_MONTH?'selected':''}>${m}</option>`).join('');}
function getWaUnpaid(){const s=document.getElementById('wa-sem').value,m=document.getElementById('wa-month').value;return(TABLES_DATA[s]||[]).filter(r=>!(r.months_map[m]>0));}
function renderWaList(){const s=document.getElementById('wa-sem').value,m=document.getElementById('wa-month').value,u=getWaUnpaid();document.getElementById('wa-count').textContent=`${u.length} belum bayar (${s} — ${m})`;document.getElementById('wa-list').innerHTML=u.length?u.map(x=>`<div class="px-2 py-1 rounded bg-slate-950/60 border border-slate-800/80">${x.no_urut}. ${x.nama}</div>`).join(''):'<div class="text-emerald-400 font-semibold py-2">🎉 Semua lunas!</div>';}
function copyUnpaidWA(){const s=document.getElementById('wa-sem').value,m=document.getElementById('wa-month').value,u=getWaUnpaid();const t=u.length?`📋 *Pengingat Kas Kelas 01SIFE006 (${s} — ${m})*\nBelum lunas (${u.length} org):\n`+u.map(x=>`${x.no_urut}. ${x.nama}`).join('\\n')+`\\n\\nCek transparansi: ${APP_URL}`:`🎉 Semua mahasiswa sudah lunas kas *${s} — ${m}*!`;navigator.clipboard.writeText(t).then(()=>alert('Daftar pengingat WA berhasil disalin!'));}
function openIuranModal(b){document.getElementById('im-no').value=b.dataset.no;document.getElementById('im-sem').value=b.dataset.sem;document.getElementById('im-bulan').value=b.dataset.bulan;document.getElementById('im-title').textContent=`${b.dataset.no}. ${b.dataset.nama} — ${b.dataset.sem} ${b.dataset.bulan}`;document.getElementById('im-nominal').value=Number(b.dataset.val)>0?b.dataset.val:10000;document.getElementById('im-catatan').value=b.dataset.catatan||'';document.getElementById('iuran-modal').classList.remove('hidden');}
function calcAddExp(){document.getElementById('add-exp-preview').textContent=fmtRp(Number(document.getElementById('add-exp-qty').value||0)*Number(document.getElementById('add-exp-hrg').value||0));}
function calcEditExp(){document.getElementById('em-total-preview').textContent=fmtRp(Number(document.getElementById('em-qty').value||0)*Number(document.getElementById('em-hrg').value||0));}
function openExpModal(b){document.getElementById('em-id').value=b.dataset.id;document.getElementById('em-sem').value=b.dataset.sem;document.getElementById('em-tgl').value=b.dataset.tgl;document.getElementById('em-brg').value=b.dataset.brg;document.getElementById('em-qty').value=b.dataset.qty;document.getElementById('em-hrg').value=b.dataset.hrg;document.getElementById('em-ket').value=b.dataset.ket||'';calcEditExp();document.getElementById('exp-modal').classList.remove('hidden');}
function openStModal(b){document.getElementById('sm-no').value=b.dataset.no;document.getElementById('sm-nama').value=b.dataset.nama;document.getElementById('sm-cat').value=b.dataset.cat||'';document.getElementById('st-modal').classList.remove('hidden');}
renderBulkMonths();renderWaMonths();renderWaList();calcAddExp();
document.querySelectorAll('#iuran-modal,#exp-modal,#st-modal').forEach(m=>m.addEventListener('click',e=>{if(e.target===m)m.classList.add('hidden');}));
document.addEventListener('keydown',e=>{if(e.key==='Escape')document.querySelectorAll('#iuran-modal,#exp-modal,#st-modal').forEach(m=>m.classList.add('hidden'));});
</script></body></html>"""


@app.route("/", methods=["GET"])
def index():
    s = get_summary(include_private=False)
    return render_template_string(PUBLIC_HTML, summary=s, semesters_meta=SEMESTERS_META, sem_months_json={c: m for c, _, m in SEMESTERS_META}, sem_chart_json={"labels": [c for c, _, _ in SEMESTERS_META], "in_vals": [s["semesters"][c]["kas_masuk"] for c, _, _ in SEMESTERS_META], "out_vals": [s["semesters"][c]["pengeluaran"] for c, _, _ in SEMESTERS_META]}, tables_json=s["semester_tables"])

@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "Kas Kelas 01SIFE006", "timestamp": datetime.now(WIB).isoformat()}), 200

@app.route("/api/summary", methods=["GET"])
def api_summary():
    return jsonify(get_summary(include_private=False)), 200

@app.route("/download-excel", methods=["GET"])
def download_excel():
    return send_file(generate_excel_bytes(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=f"Laporan_Keuangan_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx")

@app.route("/admin", methods=["GET"])
def admin_dashboard():
    if session.get("is_bendahara") is not True:
        return render_template_string(ADMIN_LOGIN_HTML, msg=request.args.get("msg", ""), status=request.args.get("status", "ok"))
    s = get_summary(include_private=True)
    active_sem = request.args.get("sem", s["active_semester"]).upper()
    if active_sem not in SEMESTER_MAP:
        active_sem = s["active_semester"]
    active_tab = request.args.get("tab", "iuran")
    if active_tab not in ("iuran", "keluar", "mahasiswa", "wa", "sistem"):
        active_tab = "iuran"
    return render_template_string(ADMIN_HTML, summary=s, semesters_meta=SEMESTERS_META, sem_months_json={c: m for c, _, m in SEMESTERS_META}, tables_json=s["semester_tables"], public_url=PUBLIC_APP_URL, msg=request.args.get("msg", ""), status=request.args.get("status", "ok"), active_tab=active_tab, active_sem=active_sem, today_str=datetime.now(WIB).strftime("%Y-%m-%d"))

@app.route("/admin/login", methods=["POST"])
@app.route("/web/login", methods=["POST"])
def admin_login():
    if verify_pin(request.form.get("pin", "")):
        session.permanent = True
        session["is_bendahara"] = True
        return redirect(url_for("admin_dashboard", msg="Berhasil masuk Panel Bendahara.", status="ok"))
    return redirect(url_for("admin_dashboard", msg="PIN Bendahara salah!", status="err"))

@app.route("/admin/logout", methods=["POST"])
@app.route("/web/logout", methods=["POST"])
def admin_logout():
    session.pop("is_bendahara", None)
    return redirect(url_for("admin_dashboard", msg="Sesi Bendahara telah dikunci.", status="ok"))

@app.route("/admin/iuran", methods=["POST"])
def admin_iuran():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    u, sem, bln, nom = safe_int(request.form.get("no_urut")), request.form.get("semester", current_sem_month()[0]).upper(), request.form.get("bulan", current_sem_month()[1]).upper(), max(0, safe_int(request.form.get("nominal")))
    if u > 0 and sem in SEMESTER_MAP and bln in SEMESTER_MAP[sem][1]:
        prev_nom = get_existing_iuran(u, sem, bln)
        upsert_iuran(u, sem, bln, nom, "Web Bendahara", request.form.get("catatan"))
        ket = f"diubah {fmt_rp(prev_nom)} → {fmt_rp(nom)}" if (prev_nom > 0 and nom > 0) else (f"ditetapkan {fmt_rp(nom)}" if nom > 0 else "ditandai BELUM BAYAR")
        return redirect(url_for("admin_dashboard", msg=f"Iuran {sem} {bln} {ket}.", status="ok", tab="iuran", sem=sem))
    return redirect(url_for("admin_dashboard", msg="Input iuran tidak valid.", status="err", tab="iuran"))

@app.route("/admin/iuran-bulk", methods=["POST"])
def admin_iuran_bulk():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    u, sem, nom, cat = safe_int(request.form.get("no_urut")), request.form.get("semester", current_sem_month()[0]).upper(), max(0, safe_int(request.form.get("nominal"))), request.form.get("catatan", "")
    ms = [m.upper() for m in request.form.getlist("bulan") if sem in SEMESTER_MAP and m.upper() in SEMESTER_MAP[sem][1]]
    if u > 0 and ms:
        for i, m in enumerate(ms):
            upsert_iuran(u, sem, m, nom, "Web Bendahara", cat if (i == 0 and cat.strip()) else None)
        return redirect(url_for("admin_dashboard", msg=f"Berhasil update {len(ms)} bulan ({', '.join(ms)}) ke {fmt_rp(nom)}.", status="ok", tab="iuran", sem=sem))
    return redirect(url_for("admin_dashboard", msg="Pilih minimal satu bulan.", status="err", tab="iuran", sem=sem))

@app.route("/admin/pengeluaran/add", methods=["POST"])
def admin_exp_add():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    sem = request.form.get("semester", current_sem_month()[0]).upper()
    sem = sem if sem in SEMESTER_MAP else current_sem_month()[0]
    brg, qty, hrg = request.form.get("nama_barang", "").strip(), max(1, safe_int(request.form.get("jumlah"), 1)), max(0, safe_int(request.form.get("harga_satuan")))
    if brg and hrg > 0:
        add_expense(sem, brg, qty, hrg, request.form.get("keterangan", "").strip(), "Web Bendahara", request.form.get("tanggal", ""))
        return redirect(url_for("admin_dashboard", msg=f"Pengeluaran '{brg}' ({fmt_rp(qty*hrg)}) ditambahkan.", status="ok", tab="keluar"))
    return redirect(url_for("admin_dashboard", msg="Nama barang dan harga satuan wajib diisi.", status="err", tab="keluar"))

@app.route("/admin/pengeluaran/edit", methods=["POST"])
def admin_exp_edit():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    exp_id = safe_int(request.form.get("exp_id"))
    sem = request.form.get("semester", current_sem_month()[0]).upper()
    sem = sem if sem in SEMESTER_MAP else current_sem_month()[0]
    tgl, brg = request.form.get("tanggal", "").strip(), request.form.get("nama_barang", "").strip()
    qty, hrg = max(1, safe_int(request.form.get("jumlah"), 1)), max(0, safe_int(request.form.get("harga_satuan")))
    ket = request.form.get("keterangan", "").strip()
    if exp_id > 0 and brg and hrg > 0:
        ok = update_expense(exp_id, sem, tgl, brg, qty, hrg, ket, "Web Bendahara")
        return redirect(url_for("admin_dashboard", msg=f"Pengeluaran '{brg}' diperbarui ({qty}x @ {fmt_rp(hrg)} = {fmt_rp(qty*hrg)})." if ok else "Data tidak ditemukan.", status="ok" if ok else "err", tab="keluar"))
    return redirect(url_for("admin_dashboard", msg="Input edit pengeluaran tidak valid.", status="err", tab="keluar"))

@app.route("/admin/pengeluaran/delete", methods=["POST"])
def admin_exp_del():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    ok = del_expense(safe_int(request.form.get("exp_id")))
    return redirect(url_for("admin_dashboard", msg="Pengeluaran dihapus." if ok else "Item tidak ditemukan.", status="ok" if ok else "err", tab="keluar"))

@app.route("/admin/mahasiswa/add", methods=["POST"])
def admin_st_add():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    raw_no = request.form.get("no_urut", "").strip()
    ok, res = add_student_db(request.form.get("nama", ""), request.form.get("catatan", ""), safe_int(raw_no) if raw_no else None)
    return redirect(url_for("admin_dashboard", msg=f"Mahasiswa ditambahkan: {res}" if ok else res, status="ok" if ok else "err", tab="mahasiswa"))

@app.route("/admin/mahasiswa/edit", methods=["POST"])
def admin_st_edit():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    ok = update_student_db(safe_int(request.form.get("no_urut")), request.form.get("nama", ""), request.form.get("catatan", ""))
    return redirect(url_for("admin_dashboard", msg="Data mahasiswa diperbarui." if ok else "Gagal memperbarui.", status="ok" if ok else "err", tab="mahasiswa"))

@app.route("/admin/mahasiswa/delete", methods=["POST"])
def admin_st_del():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    ok = del_student_db(safe_int(request.form.get("no_urut")))
    return redirect(url_for("admin_dashboard", msg="Mahasiswa dihapus." if ok else "Mahasiswa tidak ditemukan.", status="ok" if ok else "err", tab="mahasiswa"))

@app.route("/admin/wa-admin/add", methods=["POST"])
def admin_wa_add():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    ok, res = add_admin(request.form.get("phone", ""), request.form.get("label", "Bendahara"))
    return redirect(url_for("admin_dashboard", msg=f"Admin WA ditambahkan ({res})." if ok else res, status="ok" if ok else "err", tab="wa"))

@app.route("/admin/wa-admin/delete", methods=["POST"])
def admin_wa_del():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    ok, res = del_admin(request.form.get("phone", ""))
    return redirect(url_for("admin_dashboard", msg=f"Admin {res} dihapus." if ok else res, status="ok" if ok else "err", tab="wa"))

@app.route("/admin/reset-excel", methods=["POST"])
def admin_reset_excel():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    init_kas_db(force_seed=True)
    return redirect(url_for("admin_dashboard", msg="Data disinkronkan ulang sesuai master Excel.", status="ok", tab="sistem"))

@app.route("/admin/test-wa", methods=["POST"])
def admin_test_wa():
    if not is_admin_auth():
        return redirect(url_for("admin_dashboard", msg="Silakan login dulu.", status="err"))
    res = send_wa(request.form.get("target", "").strip(), request.form.get("message", "").strip())
    return redirect(url_for("admin_dashboard", msg=f"Hasil tes WA: {res}", status="ok", tab="sistem"))

@app.route("/webhook", methods=["GET", "POST"])
@app.route("/webhook/whatsapp", methods=["GET", "POST"])
def fonnte_webhook():
    if request.method == "GET":
        return jsonify({"status": "ok", "webhook": "kas-kelas-01sife006 active"}), 200
    payload = request.get_json(force=True, silent=True)
    if not isinstance(payload, dict) or not payload:
        if request.form:
            payload = request.form.to_dict()
        else:
            try:
                p = json.loads(request.get_data(as_text=True) or "{}")
                payload = p if isinstance(p, dict) else {}
            except Exception:
                payload = {}
    print(f"[DIRECT WEBHOOK] keys={list(payload.keys())} payload={str(payload)[:260]}", flush=True)
    raw_sender = str(payload.get("sender") or "").strip()
    is_group = str(payload.get("isgroup") or "").strip().lower() in ("true", "1", "yes") or ("@g.us" in raw_sender)
    m_hp = norm_phone(payload.get("member") or payload.get("pengirim") or ("" if is_group else raw_sender))
    m_lid = norm_phone(payload.get("memberlid"))
    s_lid = norm_phone(payload.get("senderlid")) if not is_group else ""
    cands = [c for c in dict.fromkeys([m_hp, m_lid, s_lid]) if c]
    valid_hp = [c for c in cands if c.startswith("62") and 10 <= len(c) <= 14]
    ev = {
        "candidates": cands, "member_phone": m_hp, "member_lid": m_lid,
        "fallback_phone": valid_hp[0] if valid_hp else "", "reply_target": raw_sender,
        "is_group": is_group, "group_id": raw_sender if is_group else "",
        "text": str(payload.get("message") or payload.get("pesan") or payload.get("text") or "").strip(),
    }
    if ev["text"] and not ev["text"].startswith(BOT_PREFIXES):
        log_webhook(ev, match_admin(cands)[0])
    return jsonify({"status": "ok", "handled": handle_webhook(ev)}), 200


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))
