import hashlib, hmac, io, json, os, re
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple
import openpyxl, psycopg2, requests
from flask import Flask, jsonify, redirect, render_template_string, request, send_file, session, url_for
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

app.secret_key = os.environ.get("SECRET_KEY", "").strip() or hashlib.sha256(
    f"{ADMIN_WEB_PIN}:{DATABASE_URL}:kas01sife006".encode("utf-8")
).hexdigest()
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax", PERMANENT_SESSION_LIFETIME=timedelta(hours=8))

DEFAULT_ADMINS = [
    ("6285797350344", "Franda"), ("6285707350344", "Franda (Alt)"),
    ("6281399685194", "Airin"), ("6289503008446", "Viola"),
    ("6281297224294", "Tatag"), ("6285117130048", "Bot Kas Kelas"),
]
BOT_PREFIXES = (
    "📚 *BOT KAS", "📊 *REKAPITULASI", "📊 *Laporan Kas", "📊 *Ringkasan Kas",
    "✅ *Kas Masuk", "✅ *Checklist", "✅ Admin", "🗑️", "💸 *Pengeluaran",
    "📝 Catatan", "👤 *STATUS KAS", "📋 *BELUM LUNAS", "🧾 *DAFTAR",
    "🪪 *IDENTITAS", "👮 *DAFTAR ADMIN", "⏳ Menyusun", "_(Dialihkan ke japri",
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
MONTH_NAMES = ["", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]
MONTH_ALIASES = {
    "jan": "JANUARI", "januari": "JANUARI", "january": "JANUARI", "feb": "FEBRUARI", "februari": "FEBRUARI", "february": "FEBRUARI",
    "mar": "MARET", "maret": "MARET", "march": "MARET", "apr": "APRIL", "april": "APRIL", "mei": "MEI", "may": "MEI",
    "jun": "JUNI", "juni": "JUNI", "june": "JUNI", "jul": "JULI", "juli": "JULI", "july": "JULI",
    "agu": "AGUSTUS", "ags": "AGUSTUS", "agustus": "AGUSTUS", "august": "AGUSTUS",
    "sep": "SEPTEMBER", "sept": "SEPTEMBER", "september": "SEPTEMBER", "okt": "OKTOBER", "oct": "OKTOBER", "oktober": "OKTOBER", "october": "OKTOBER",
    "nov": "NOVEMBER", "november": "NOVEMBER", "des": "DESEMBER", "dec": "DESEMBER", "desember": "DESEMBER", "december": "DESEMBER",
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
    if not DATABASE_URL: raise RuntimeError("DATABASE_URL belum diatur.")
    return psycopg2.connect(DATABASE_URL.replace("postgres://", "postgresql://", 1) if DATABASE_URL.startswith("postgres://") else DATABASE_URL)

def current_sem_month() -> Tuple[str, str]:
    dt = datetime.now(WIB)
    idx = max(1, min(8, (dt.year - 2026) * 2 + (1 if dt.month >= 7 else 0)))
    return f"S{idx}", MONTH_NAMES[dt.month]

def verify_pin(pin: str) -> bool:
    return bool(pin) and hmac.compare_digest(pin.strip(), ADMIN_WEB_PIN)

def is_bendahara() -> bool:
    return session.get("is_bendahara") is True or verify_pin(request.form.get("pin", ""))

def norm_phone(raw: Any) -> str:
    d = re.sub(r"\D", "", str(raw or "").split("@", 1)[0])
    return ("62" + d[1:]) if d.startswith("0") else d

def safe_int(val: Any, default: int = 0) -> int:
    try: return int(str(val).strip())
    except (TypeError, ValueError): return default

def fmt_rp(amt: int) -> str:
    return f"Rp {int(amt):,}".replace(",", ".")

def fmt_wib(ts: Any, pattern: str = "%d/%m %H:%M") -> str:
    if not ts: return ""
    return (ts.replace(tzinfo=timezone.utc).astimezone(WIB) if ts.tzinfo is None else ts.astimezone(WIB)).strftime(pattern)

def parse_nominal(token: str) -> Optional[int]:
    m = re.match(r"^([\d.,]+)\s*(k|rb|ribu|jt|juta)?$", token.strip().lower().replace("rp", "").strip())
    if not m: return None
    s, u = m.group(1), m.group(2) or ""
    if u:
        if s.count(",") == 1 and s.count(".") == 0: s = s.replace(",", ".")
        elif s.count(".") > 1: s = s.replace(".", "")
        elif s.count(",") >= 1 and s.count(".") >= 1: s = s.replace(".", "").replace(",", ".")
        try: return int(round(float(s) * (1000 if u in ("k","rb","ribu") else 1_000_000)))
        except ValueError: return None
    d = re.sub(r"[.,]", "", s)
    return int(d) if d.isdigit() else None

def get_all_admins() -> Dict[str, str]:
    admins = {p: n for p, n in DEFAULT_ADMINS}
    for p in ENV_ADMINS: admins.setdefault(p, "Admin")
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT phone, label FROM kas_kelas_admins ORDER BY created_at ASC;")
                for p, lbl in cur.fetchall():
                    if (np := norm_phone(p)): admins[np] = lbl or "Admin"
        finally: conn.close()
    except Exception: pass
    return admins

def match_admin(cands: List[str]) -> Tuple[bool, str]:
    admins = get_all_admins()
    for c in cands:
        if (p := norm_phone(c)) in admins: return True, admins[p]
    return False, (norm_phone(cands[0]) if cands else "Unknown")

def add_admin(phone: str, label: str) -> Tuple[bool, str]:
    np = norm_phone(phone)
    if len(np) < 8: return False, "Nomor / ID WhatsApp tidak valid (minimal 8 digit)."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("INSERT INTO kas_kelas_admins (phone, label) VALUES (%s,%s) ON CONFLICT (phone) DO UPDATE SET label=EXCLUDED.label;", (np, (label or "Bendahara").strip()[:40]))
        conn.commit()
        return True, np
    finally: conn.close()

def del_admin(phone: str) -> Tuple[bool, str]:
    np = norm_phone(phone)
    if np in {p for p, _ in DEFAULT_ADMINS}: return False, "Nomor admin bawaan utama tidak dapat dihapus."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_admins WHERE phone=%s;", (np,))
            ok = cur.rowcount > 0
        conn.commit()
        return (True, np) if ok else (False, "Nomor tidak ditemukan.")
    finally: conn.close()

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
        finally: conn.close()
    except Exception as exc: print(f"[WH LOG ERR] {exc}", flush=True)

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
            for no_u, nm, cat in STUDENTS_SEED:
                cur.execute("INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan) VALUES (%s,%s,%s) ON CONFLICT (no_urut) DO UPDATE SET nama=EXCLUDED.nama;", (no_u, nm, cat))
            cur.execute("SELECT COUNT(*) FROM kas_kelas_iuran;")
            if force_seed or cur.fetchone()[0] == 0:
                if force_seed: cur.execute("DELETE FROM kas_kelas_iuran;")
                for no_u, sem, bln, nom in INITIAL_IURAN:
                    cur.execute("INSERT INTO kas_kelas_iuran (no_urut,semester,bulan,nominal,updated_by) VALUES (%s,%s,%s,%s,'Import Excel') ON CONFLICT (no_urut,semester,bulan) DO NOTHING;", (no_u, sem, bln, nom))
            cur.execute("SELECT COUNT(*) FROM kas_kelas_pengeluaran;")
            if force_seed or cur.fetchone()[0] == 0:
                if force_seed: cur.execute("DELETE FROM kas_kelas_pengeluaran;")
                for sem, tgl, brg, qty, hrg, tot, ket in INITIAL_EXPENSES:
                    cur.execute("INSERT INTO kas_kelas_pengeluaran (semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,keterangan,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,'Import Excel');", (sem, tgl, brg, qty, hrg, tot, ket))
        conn.commit()
    finally: conn.close()

def find_student(query: str) -> Optional[Tuple[int, str]]:
    q = query.strip().upper()
    if not q: return None
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut, nama FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            rows = cur.fetchall()
        if q.isdigit():
            for r in rows:
                if r[0] == int(q): return r
        for fn in (lambda r: r[1] == q, lambda r: q in r[1].split(), lambda r: q in r[1]):
            for r in rows:
                if fn(r): return r
        return None
    finally: conn.close()

def infer_sem(bulan: str, explicit: Optional[str] = None) -> str:
    if explicit and explicit.upper() in SEMESTER_MAP: return explicit.upper()
    cur_s, _ = current_sem_month()
    odd = bulan.upper() in ("JULI","AGUSTUS","SEPTEMBER","OKTOBER","NOVEMBER","DESEMBER")
    if odd: return cur_s if cur_s in ("S1","S3","S5","S7") else "S1"
    return cur_s if cur_s in ("S2","S4","S6","S8") else "S2"

def upsert_iuran(no_u: int, sem: str, bln: str, nom: int, actor: str, cat: Optional[str] = None) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if nom <= 0: cur.execute("DELETE FROM kas_kelas_iuran WHERE no_urut=%s AND semester=%s AND bulan=%s;", (no_u, sem, bln))
            else: cur.execute("INSERT INTO kas_kelas_iuran (no_urut,semester,bulan,nominal,updated_by,updated_at) VALUES (%s,%s,%s,%s,%s,CURRENT_TIMESTAMP) ON CONFLICT (no_urut,semester,bulan) DO UPDATE SET nominal=EXCLUDED.nominal,updated_by=EXCLUDED.updated_by,updated_at=CURRENT_TIMESTAMP;", (no_u, sem, bln, nom, actor))
            if cat is not None: cur.execute("UPDATE kas_kelas_mahasiswa SET catatan=%s WHERE no_urut=%s;", (cat.strip(), no_u))
        conn.commit()
    finally: conn.close()

def add_expense(sem: str, brg: str, qty: int, hrg: int, ket: str, actor: str, tgl_str: str = "") -> None:
    tgl = datetime.now(WIB).date()
    if tgl_str:
        try: tgl = datetime.strptime(tgl_str.strip(), "%Y-%m-%d").date()
        except ValueError: pass
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("INSERT INTO kas_kelas_pengeluaran (semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,keterangan,created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s);", (sem, tgl, brg, qty, hrg, qty * hrg, ket, actor))
        conn.commit()
    finally: conn.close()

def del_expense(exp_id: int) -> bool:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id=%s;", (exp_id,))
            ok = cur.rowcount > 0
        conn.commit()
        return ok
    finally: conn.close()

def del_last_expense() -> Optional[Dict[str, Any]]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT id,semester,nama_barang,total_harga FROM kas_kelas_pengeluaran ORDER BY id DESC LIMIT 1;")
            row = cur.fetchone()
            if not row: return None
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id=%s;", (row[0],))
        conn.commit()
        return {"id": row[0], "semester": row[1], "nama_barang": row[2], "total_harga": row[3]}
    finally: conn.close()

def get_summary(include_private: bool = False) -> Dict[str, Any]:
    cur_sem, cur_month = current_sem_month()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut,nama,COALESCE(catatan,'') FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            students = cur.fetchall()
            cur.execute("SELECT no_urut,semester,bulan,nominal FROM kas_kelas_iuran;")
            iuran_rows = cur.fetchall()
            cur.execute("SELECT id,semester,tanggal,nama_barang,jumlah,harga_satuan,total_harga,COALESCE(keterangan,''),COALESCE(created_by,'') FROM kas_kelas_pengeluaran ORDER BY tanggal DESC, id DESC;")
            exp_rows = cur.fetchall()
            cur.execute("SELECT m.nama,i.semester,i.bulan,i.nominal,COALESCE(i.updated_by,''),i.updated_at FROM kas_kelas_iuran i JOIN kas_kelas_mahasiswa m ON m.no_urut=i.no_urut ORDER BY i.updated_at DESC LIMIT 8;")
            recent_iuran = cur.fetchall()
            wh_rows = []
            if include_private:
                cur.execute("SELECT created_at,is_group,group_id,member_phone,member_lid,fallback_phone,text_preview,is_admin FROM kas_kelas_webhook_log ORDER BY id DESC LIMIT 20;")
                wh_rows = cur.fetchall()
    finally: conn.close()

    paid = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
    semesters, tables, gin, gout = {}, {}, 0, 0
    for code, period, months in SEMESTERS_META:
        s_in = sum(r[3] for r in iuran_rows if r[1] == code)
        s_out = sum(r[6] for r in exp_rows if r[1] == code)
        gin += s_in; gout += s_out
        semesters[code] = {"period": period, "months": months, "kas_masuk": int(s_in), "pengeluaran": int(s_out), "selisih": int(s_in - s_out)}
        tables[code] = [{"no_urut": u, "nama": n, "months_map": {m: paid.get((u, code, m), 0) for m in months}, "total": sum(paid.get((u, code, m), 0) for m in months), "catatan": c} for u, n, c in students]

    total_st = len(students)
    paid_cnt = sum(1 for u, _, _ in students if paid.get((u, cur_sem, cur_month), 0) > 0)
    data: Dict[str, Any] = {
        "active_semester": cur_sem, "active_month": cur_month, "paid_active_count": paid_cnt,
        "paid_active_pct": round((paid_cnt / total_st) * 100) if total_st else 0, "student_count": total_st,
        "students": [{"no_urut": s[0], "nama": s[1], "catatan": s[2]} for s in students],
        "grand_in": int(gin), "grand_out": int(gout), "grand_balance": int(gin - gout),
        "semesters": semesters, "semester_tables": tables,
        "expenses": [{"id": r[0],"semester": r[1],"tanggal": str(r[2]),"nama_barang": r[3],"jumlah": int(r[4]),"harga_satuan": int(r[5]),"total_harga": int(r[6]),"keterangan": r[7],"created_by": r[8]} for r in exp_rows],
        "recent_logs": [{"nama": r[0],"semester": r[1],"bulan": r[2],"nominal": int(r[3]),"actor": r[4],"waktu": fmt_wib(r[5])} for r in recent_iuran],
    }
    if include_private:
        prot = {p for p, _ in DEFAULT_ADMINS}
        data["admins"] = [{"phone": p, "label": lbl, "protected": p in prot} for p, lbl in get_all_admins().items()]
        data["webhooks"] = [{"time": fmt_wib(r[0], "%d/%m %H:%M:%S"),"is_group": bool(r[1]),"group_id": r[2],"member_phone": r[3],"member_lid": r[4],"fallback_phone": r[5],"text": r[6],"is_admin": bool(r[7])} for r in wh_rows]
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
    finally: conn.close()
    paid = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    h_fill, s_fill, t_fill = PatternFill("solid", fgColor="1E3A8A"), PatternFill("solid", fgColor="DBEAFE"), PatternFill("solid", fgColor="FEF3C7")
    b_white, b_dark = Font(bold=True, color="FFFFFF"), Font(bold=True, color="0F172A")
    s_thin = Side(style="thin", color="CBD5E1"); brd = Border(left=s_thin, right=s_thin, top=s_thin, bottom=s_thin)

    for code, period, months in SEMESTERS_META:
        ws = wb.create_sheet(title=code); ws.merge_cells("A1:J1")
        ws["A1"] = f"LAPORAN KAS KELAS 01SIFE006 — SEMESTER {code} ({period})"
        ws["A1"].font, ws["A1"].alignment = Font(bold=True, size=13, color="1E3A8A"), Alignment(horizontal="center")
        ws.append([]); ws.append(["NO", "NAMA MAHASISWA/I"] + months + ["TOTAL DIBAYAR", "KETERANGAN"])
        for ci in range(1, 11):
            c = ws.cell(3, ci); c.fill, c.font, c.alignment, c.border = h_fill, b_white, Alignment(horizontal="center", vertical="center"), brd
        for idx, (u, nm, cat) in enumerate(students, start=4):
            ws.append([u, nm] + [paid.get((u, code, m), 0) for m in months] + [f"=SUM(C{idx}:H{idx})", cat])
            for ci in range(1, 11):
                c = ws.cell(idx, ci); c.border = brd
                if 3 <= ci <= 9: c.number_format = "#,##0"
        tr = len(students) + 4; ws.cell(tr, 2, f"TOTAL KAS {code} ({period})").font = b_dark
        for ci in range(3, 10):
            ltr = get_column_letter(ci); c = ws.cell(tr, ci, f"=SUM({ltr}4:{ltr}{tr-1})")
            c.font, c.fill, c.number_format, c.border = b_dark, t_fill, "#,##0", brd
        for i, w in enumerate([5, 32, 13, 13, 13, 13, 13, 13, 16, 24], start=1): ws.column_dimensions[get_column_letter(i)].width = w

    ws_e = wb.create_sheet(title="Pengeluaran KAS"); ws_e.merge_cells("A1:H1")
    ws_e["A1"] = "RINCIAN PENGELUARAN & REKAPITULASI KAS KELAS 01SIFE006"
    ws_e["A1"].font, ws_e["A1"].alignment = Font(bold=True, size=13, color="1E3A8A"), Alignment(horizontal="center")
    ws_e.append([]); ws_e.append(["NO", "SEMESTER", "TANGGAL", "NAMA BARANG / KEPERLUAN", "QTY", "HARGA SATUAN", "TOTAL HARGA", "KETERANGAN"])
    for ci in range(1, 9):
        c = ws_e.cell(3, ci); c.fill, c.font, c.alignment, c.border = h_fill, b_white, Alignment(horizontal="center"), brd
    for idx, (sem, tgl, brg, qty, hrg, tot, ket) in enumerate(exp_rows, start=4):
        ws_e.append([idx - 3, sem, str(tgl), brg, qty, hrg, f"=E{idx}*F{idx}", ket])
        for ci in range(1, 9):
            c = ws_e.cell(idx, ci); c.border = brd
            if ci in (6, 7): c.number_format = "#,##0"
    last_r = max(4, len(exp_rows) + 3); tot_r = last_r + 1
    ws_e.cell(tot_r, 4, "TOTAL PENGELUARAN").font = b_dark
    tc = ws_e.cell(tot_r, 7, f"=SUM(G4:G{last_r})" if exp_rows else 0); tc.font, tc.fill, tc.number_format = b_dark, t_fill, "#,##0"
    rs = tot_r + 3; ws_e.cell(rs, 2, "REKAPITULASI PER SEMESTER").font = b_dark
    for off, title in enumerate(["SEMESTER", "KAS MASUK", "PENGELUARAN", "SALDO"], start=2):
        c = ws_e.cell(rs + 1, off, title); c.fill, c.font, c.border = s_fill, b_dark, brd
    for idx_s, (code, _, _) in enumerate(SEMESTERS_META, start=rs + 2):
        ws_e.cell(idx_s, 2, code).border = brd
        for ci, fml in ((3, f"={code}!I{len(students)+4}"), (4, f'=SUMIF(B4:B{last_r},"{code}",G4:G{last_r})' if exp_rows else 0), (5, f"=C{idx_s}-D{idx_s}")):
            c = ws_e.cell(idx_s, ci, fml); c.number_format, c.border = "#,##0", brd
    ch = BarChart(); ch.title, ch.y_axis.title, ch.x_axis.title = "Kas Masuk vs Pengeluaran (S1-S8)", "Rupiah", "Semester"
    ch.add_data(Reference(ws_e, min_col=3, min_row=rs+1, max_col=4, max_row=rs+9), titles_from_data=True)
    ch.set_categories(Reference(ws_e, min_col=2, min_row=rs+2, max_row=rs+9))
    ch.width, ch.height = 18, 10; ws_e.add_chart(ch, f"G{rs}")
    for i, w in enumerate([5, 11, 13, 32, 8, 15, 16, 24], start=1): ws_e.column_dimensions[get_column_letter(i)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf

def fonnte_rejected(txt: str) -> bool:
    low = txt.lower()
    if "invalid group id" in low or '"status":false' in low or '"status": false' in low: return True
    try: return json.loads(txt).get("status") is False
    except Exception: return False

def send_wa(target: str, message: str, fallback: str = "") -> str:
    if not FONNTE_TOKEN or not target: return "SKIP: token/target kosong"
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
        print(f"[FONNTE ERR] {exc}", flush=True); return f"ERR: {exc}"

def send_wa_excel(target: str, buf: io.BytesIO, caption: str, fallback: str = "") -> None:
    if not FONNTE_TOKEN or not target: return
    fname = f"Laporan_Kas_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx"
    try:
        buf.seek(0)
        r = requests.post("https://api.fonnte.com/send", headers={"Authorization": FONNTE_TOKEN}, data={"target": target, "message": caption}, files={"file": (fname, buf, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}, timeout=30)
        print(f"[FONNTE FILE] target={target} status={r.status_code} body={r.text[:180]}", flush=True)
        if r.status_code != 200 or fonnte_rejected(r.text):
            link = f"{caption}\n📥 Download langsung:\n{PUBLIC_APP_URL}/download-excel"
            if "@g.us" in target and fallback: send_wa(fallback, f"_(Dialihkan ke japri karena pengiriman file grup ditolak Fonnte)_\n{link}")
            else: send_wa(target, link, fallback)
    except Exception as exc:
        print(f"[FONNTE FILE ERR] {exc}", flush=True)
        send_wa(fallback or target, f"{caption}\n📥 Download langsung:\n{PUBLIC_APP_URL}/download-excel")

def analyze_gemini(s: Dict[str, Any]) -> str:
    if not GEMINI_API_KEY:
        return f"📊 *Ringkasan Kas 01SIFE006*\n• Masuk: {fmt_rp(s['grand_in'])}\n• Keluar: {fmt_rp(s['grand_out'])}\n• Saldo: {fmt_rp(s['grand_balance'])}\n• Lunas {s['active_semester']} {s['active_month']}: {s['paid_active_count']}/{s['student_count']} ({s['paid_active_pct']}%)"
    light = {k: s[k] for k in ("active_semester","active_month","paid_active_count","paid_active_pct","student_count","grand_in","grand_out","grand_balance","semesters","expenses")}
    try:
        r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}", json={"contents": [{"parts": [{"text": f"Kamu asisten bendahara kelas 01SIFE006. Buat analisis singkat format WA (maks 160 kata, bahasa Indonesia santai & rapi) dari JSON: {json.dumps(light)}"}]}]}, timeout=20)
        return r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as exc: return f"⚠️ Gagal memuat analisis AI: {exc}"

def menu_text() -> str:
    return (
        "📚 *BOT KAS KELAS 01SIFE006 (S1–S8)*\n\n*1. Perintah Semua Anggota:*\n"
        "• `rekap` — Saldo & pemasukan S1–S8\n• `cek <nama>` — Riwayat bayar (cth: `cek franda`)\n"
        "• `tunggakan [bulan]` — Belum lunas (cth: `tunggakan des`)\n• `pengeluaran` — Daftar pengeluaran kas\n"
        "• `analisa kas` — Analisis AI Gemini\n• `excel` — Kirim file Excel `.xlsx` 9 sheet\n• `id saya` — Cek nomor/LID WA\n\n"
        "*2. Perintah Bendahara (Franda, Airin, Viola, Tatag):*\n"
        "• `[bayar] <nama> <bulan> [nominal]` — Catat iuran\n• `hapus <nama> <bulan>` — Tandai belum bayar\n"
        "• `keluar [S1-S8] <barang> [qty] <harga>` — Catat pengeluaran\n• `hapus keluar terakhir` — Hapus pengeluaran terakhir\n"
        "• `catatan <nama> | <isi>` — Update catatan\n• `daftar admin` / `tambah admin <nama> <nomor>` / `hapus admin <nomor>`\n\n"
        f"🌐 *Dashboard Web:* {PUBLIC_APP_URL}"
    )

def handle_checklist(text: str, actor: str) -> Optional[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines or ("KAS BULAN" not in lines[0].upper() and "✅" not in text): return None
    months = list(dict.fromkeys(MONTH_ALIASES[w.lower()] for w in re.findall(r"[A-Za-z]+", lines[0]) if w.lower() in MONTH_ALIASES))
    if not months: return None
    sm = re.search(r"\b(S[1-8])\b", lines[0].upper()); exp_sem = sm.group(1) if sm else None; updated = []
    for ln in lines[1:]:
        if "✅" not in ln: continue
        clean = re.sub(r"^\d+[\.\)\-\s]+", "", ln).replace("✅", "").strip(); nom = 10000
        nm = re.search(r"(\d+(?:[\.,]\d+)?\s*(?:k|rb|ribu|jt|juta)?)\s*$", clean, re.I)
        if nm and (pn := parse_nominal(nm.group(1))) and pn >= 1000: nom, clean = pn, clean[:nm.start()].strip()
        if (st := find_student(clean)):
            for m in months: upsert_iuran(st[0], infer_sem(m, exp_sem), m, nom, actor)
            if st[1] not in updated: updated.append(st[1])
    return f"✅ *Checklist Diproses ({', '.join(months)})*\n• Diperbarui: *{len(updated)} mahasiswa*\n• Oleh: {actor}" if updated else None

def handle_webhook(ev: Dict[str, Any]) -> bool:
    cands, fb, target, text = ev["candidates"], ev["fallback_phone"], ev["reply_target"], ev["text"]
    if not text or not target or text.startswith(BOT_PREFIXES): return False
    low = text.lower().strip(); is_adm, actor = match_admin(cands)
    reply = lambda m: send_wa(target, m, fb)

    if low in ("id", "id saya", "cek id", "whoami"):
        reply(f"🪪 *IDENTITAS WA*\n• Member HP: `{ev['member_phone'] or '-'}`\n• Member LID: `{ev['member_lid'] or '-'}`\n• Fallback HP: `{fb or '-'}`\n• Group ID: `{ev['group_id'] or '-'}`\n• Status Admin: *{'YA ('+actor+')' if is_adm else 'BUKAN ADMIN'}*"); return True
    if low in ("menu", "help", "bantuan", "panduan"):
        reply(menu_text()); return True
    if low in ("rekap", "saldo", "ringkasan", "kas"):
        s = get_summary()
        lines = ["📊 *REKAPITULASI KAS KELAS 01SIFE006*", f"• Total Masuk: *{fmt_rp(s['grand_in'])}*", f"• Total Keluar: *{fmt_rp(s['grand_out'])}*", f"• Sisa Saldo: *{fmt_rp(s['grand_balance'])}*", f"• Lunas {s['active_semester']} {s['active_month']}: *{s['paid_active_count']}/{s['student_count']} ({s['paid_active_pct']}%)*\n"]
        for c, p, _ in SEMESTERS_META:
            d = s["semesters"][c]
            if d["kas_masuk"] > 0 or d["pengeluaran"] > 0 or c in ("S1", "S2"): lines.append(f"• *{c}* ({p}): Masuk {fmt_rp(d['kas_masuk'])} | Keluar {fmt_rp(d['pengeluaran'])}")
        reply("\n".join(lines) + f"\n\n🌐 Web: {PUBLIC_APP_URL}"); return True
    if low in ("excel", "export", "laporan excel", "download excel"):
        reply("⏳ Menyusun file Excel Laporan Kas 01SIFE006 (S1–S8)...")
        send_wa_excel(target, generate_excel_bytes(), "📊 *Laporan Kas Kelas 01SIFE006 (S1–S8)*", fb); return True
    if low in ("analisa kas", "analisis kas", "analisa", "analisis"):
        reply(analyze_gemini(get_summary())); return True
    if low in ("pengeluaran", "list pengeluaran", "riwayat pengeluaran"):
        s = get_summary()
        if not s["expenses"]: reply("📭 Belum ada catatan pengeluaran."); return True
        reply("🧾 *DAFTAR PENGELUARAN KAS*\n" + "\n".join(f"{i}. [{e['semester']}] {e['nama_barang']} ({e['jumlah']}x) — *{fmt_rp(e['total_harga'])}*" for i, e in enumerate(s["expenses"][:15], 1)) + f"\n\nTotal: *{fmt_rp(s['grand_out'])}*"); return True
    if low.startswith("cek "):
        st = find_student(text[4:].strip())
        if not st: reply(f"❌ Mahasiswa *{text[4:].strip()}* tidak ditemukan."); return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT semester,bulan,nominal FROM kas_kelas_iuran WHERE no_urut=%s ORDER BY semester,id;", (st[0],)); rows = cur.fetchall()
                cur.execute("SELECT COALESCE(catatan,'') FROM kas_kelas_mahasiswa WHERE no_urut=%s;", (st[0],)); cat = cur.fetchone()[0]
        finally: conn.close()
        det = ", ".join(f"{r[0]} {r[1]} ({fmt_rp(r[2])})" for r in rows) if rows else "_Belum ada pembayaran_"
        reply(f"👤 *STATUS KAS*\n• *{st[0]}. {st[1]}*\n• Total: *{fmt_rp(sum(r[2] for r in rows))}*\n• Lunas: {det}" + (f"\n• Catatan: _{cat}_" if cat else "")); return True
    if low.startswith("tunggakan"):
        _, cur_m = current_sem_month(); toks = low.split()[1:]
        exp_s = next((t.upper() for t in toks if t.upper() in SEMESTER_MAP), None)
        bln = next((MONTH_ALIASES[t] for t in toks if t in MONTH_ALIASES), cur_m)
        sem = exp_s or infer_sem(bln)
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT m.no_urut,m.nama FROM kas_kelas_mahasiswa m LEFT JOIN kas_kelas_iuran i ON i.no_urut=m.no_urut AND i.semester=%s AND i.bulan=%s AND i.nominal>0 WHERE i.id IS NULL ORDER BY m.no_urut;", (sem, bln))
                unpaid = cur.fetchall()
        finally: conn.close()
        reply(f"🎉 Semua 35 mahasiswa sudah lunas *{sem} — {bln}*!" if not unpaid else f"📋 *BELUM LUNAS ({sem} — {bln})* ({len(unpaid)} org):\n" + "\n".join(f"{u[0]}. {u[1]}" for u in unpaid)); return True
    if not is_adm: return False

    if low in ("daftar admin", "list admin", "admin"):
        reply("👮 *DAFTAR ADMIN BENDAHARA*\n" + "\n".join(f"• *{l}*: `{p}`" for p, l in get_all_admins().items())); return True
    if low.startswith("tambah admin "):
        toks = text[13:].strip().split()
        raw_p, lbl = (toks[-1], " ".join(toks[:-1])) if len(toks) >= 2 else (toks[0] if toks else "", "Bendahara")
        ok, res = add_admin(raw_p, lbl)
        reply(f"✅ Admin ditambahkan: *{lbl}* (`{res}`) oleh {actor}" if ok else f"❌ {res}"); return True
    if low.startswith("hapus admin "):
        ok, res = del_admin(text[12:].strip())
        reply(f"🗑️ Admin `{res}` dihapus oleh {actor}." if ok else f"❌ {res}"); return True
    if (chk := handle_checklist(text, actor)): reply(chk); return True
    if low.startswith("catatan ") and "|" in text[8:]:
        m_name, note = [x.strip() for x in text[8:].split("|", 1)]; st = find_student(m_name)
        if not st: reply(f"❌ Mahasiswa *{m_name}* tidak ditemukan."); return True
        conn = get_conn()
        try:
            with conn.cursor() as cur: cur.execute("UPDATE kas_kelas_mahasiswa SET catatan=%s WHERE no_urut=%s;", (note, st[0]))
            conn.commit()
        finally: conn.close()
        reply(f"📝 Catatan *{st[1]}* diperbarui: _{note}_"); return True
    if low in ("hapus keluar terakhir", "hapus pengeluaran terakhir"):
        d = del_last_expense()
        reply(f"🗑️ Dihapus: *[{d['semester']}] {d['nama_barang']}* ({fmt_rp(d['total_harga'])})" if d else "⚠️ Tidak ada pengeluaran."); return True
    if low.startswith("keluar "):
        body = text[7:].strip()
        if "|" in body:
            p = [x.strip() for x in body.split("|")]
            sem = p[0].upper() if p[0].upper() in SEMESTER_MAP else current_sem_month()[0]
            brg, qty, hrg, ket = (p[1] if len(p)>1 else "Keperluan"), max(1, safe_int(p[2],1) if len(p)>2 else 1), (parse_nominal(p[3]) if len(p)>3 else 0), (p[4] if len(p)>4 else "")
            if hrg and hrg > 0: add_expense(sem, brg, qty, hrg, ket, actor); reply(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {fmt_rp(hrg)}) = *{fmt_rp(qty*hrg)}*\n• Oleh: {actor}"); return True
        toks = body.split()
        if len(toks) >= 2:
            sem = toks.pop(0).upper() if toks[0].upper() in SEMESTER_MAP else current_sem_month()[0]
            hrg = parse_nominal(toks[-1]) if toks else 0
            if hrg and hrg > 0:
                qty, brg = (max(1, int(toks[-2])), " ".join(toks[:-2])) if len(toks) >= 3 and toks[-2].isdigit() else (1, " ".join(toks[:-1]))
                if brg: add_expense(sem, brg, qty, hrg, "", actor); reply(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {fmt_rp(hrg)}) = *{fmt_rp(qty*hrg)}*\n• Oleh: {actor}"); return True
    if low.startswith("hapus ") or low.startswith("belum "):
        months, names, exp_s = [], [], None
        for t in text.split()[1:]:
            if t.upper() in SEMESTER_MAP: exp_s = t.upper()
            elif t.lower() in MONTH_ALIASES:
                if (ms := MONTH_ALIASES[t.lower()]) not in months: months.append(ms)
            else: names.append(t)
        if (st := find_student(" ".join(names))) and months:
            for m in months: upsert_iuran(st[0], infer_sem(m, exp_s), m, 0, actor)
            reply(f"🗑️ Iuran *{st[1]}* ({', '.join(months)}) diubah jadi *BELUM BAYAR* oleh {actor}."); return True
    toks = text.split()
    if toks and toks[0].lower() in ("bayar", "catat", "lunas"): toks = toks[1:]
    if len(toks) >= 2:
        months, names, exp_s, nom = [], [], None, 10000
        for t in toks:
            if t.upper() in SEMESTER_MAP: exp_s = t.upper()
            elif t.lower() in MONTH_ALIASES:
                if (ms := MONTH_ALIASES[t.lower()]) not in months: months.append(ms)
            elif (pn := parse_nominal(t)) and pn >= 1000 and months: nom = pn
            else: names.append(t)
        if months and names and (st := find_student(" ".join(names))):
            for m in months: upsert_iuran(st[0], infer_sem(m, exp_s), m, nom, actor)
            reply(f"✅ *Kas Masuk Tercatat*\n• *{st[0]}. {st[1]}*\n• Bulan: *{', '.join(months)}*\n• Nominal: *{fmt_rp(nom)}*/bln (Total *{fmt_rp(nom*len(months))}*)\n• Oleh: {actor}"); return True
    return False

try: init_kas_db(); print("[KAS KELAS] Database siap.", flush=True)
except Exception as exc: print(f"[KAS KELAS] Init DB warning: {exc}", flush=True)

DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="id"><head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Kas Kelas 01SIFE006 — Dashboard (S1–S8)</title>
<script src="https://cdn.tailwindcss.com"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
</head><body class="bg-slate-950 text-slate-100 min-h-screen font-sans">
<div class="max-w-7xl mx-auto px-4 py-6 space-y-6">
  <header class="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-800 pb-5">
    <div>
      <span class="text-xs uppercase tracking-wider px-2.5 py-1 rounded-full bg-indigo-500/20 text-indigo-300 font-semibold">Kelas 01SIFE006 • Angkatan 2026</span>
      <h1 class="text-2xl md:text-3xl font-bold mt-2">Transparansi Kas Kelas (S1 – S8)</h1>
      <p class="text-slate-400 text-sm">Sinkron otomatis Bot WhatsApp Bendahara, PostgreSQL & Excel</p>
    </div>
    <div class="flex flex-wrap gap-2">
      <a href="/download-excel" class="bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm">📥 Download Excel</a>
      {% if is_bendahara %}
        <button onclick="document.getElementById('panel-bendahara').classList.toggle('hidden')" class="bg-indigo-600 hover:bg-indigo-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm">⚙️ Panel Bendahara</button>
        <form method="POST" action="/web/logout"><button type="submit" class="bg-slate-800 hover:bg-slate-700 text-rose-300 border border-slate-700 font-semibold px-4 py-2.5 rounded-xl text-sm">🔒 Kunci</button></form>
      {% else %}
        <button onclick="document.getElementById('login-modal').classList.remove('hidden')" class="bg-indigo-600 hover:bg-indigo-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm">🔐 Login Bendahara</button>
      {% endif %}
    </div>
  </header>

  {% if msg %}
  <div class="px-4 py-3 rounded-xl border text-sm flex items-center justify-between {{ 'bg-emerald-950/70 border-emerald-700 text-emerald-200' if status == 'ok' else 'bg-rose-950/70 border-rose-700 text-rose-200' }}">
    <span>{{ msg }}</span><a href="/" class="text-xs opacity-70 hover:opacity-100 ml-4">✕</a>
  </div>
  {% endif %}

  {% if is_bendahara %}
  <section id="panel-bendahara" class="{{ '' if open_panel else 'hidden' }} bg-slate-900 border border-indigo-500/40 rounded-2xl p-5 space-y-4">
    <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 border-b border-slate-800 pb-3">
      <div><h2 class="text-lg font-bold text-indigo-300">Panel Kontrol Bendahara</h2><p class="text-xs text-slate-400">Klik sel bulan di tabel mahasiswa untuk edit cepat tanpa ketik PIN ulang.</p></div>
      <div class="flex flex-wrap gap-1">
        {% for tid, tlbl in [('iuran','💰 Iuran'),('keluar','💸 Pengeluaran'),('admin','👮 Admin WA'),('sistem','🛠️ Sistem & Log')] %}
        <button type="button" onclick="showAdminTab('{{ tid }}')" id="atab-btn-{{ tid }}" class="atab-btn px-3 py-1.5 rounded-lg text-xs font-semibold {{ 'bg-indigo-600 text-white' if active_tab == tid else 'bg-slate-800 text-slate-300' }}">{{ tlbl }}</button>
        {% endfor %}
      </div>
    </div>

    <div id="atab-iuran" class="atab-pane {{ '' if active_tab == 'iuran' else 'hidden' }}">
      <form method="POST" action="/web/iuran-bulk" class="grid grid-cols-1 md:grid-cols-12 gap-4 bg-slate-950/60 border border-slate-800 rounded-xl p-4">
        <div class="md:col-span-4 space-y-2">
          <select name="no_urut" required class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs">{% for st in summary.students %}<option value="{{ st.no_urut }}">{{ st.no_urut }}. {{ st.nama }}</option>{% endfor %}</select>
          <div class="grid grid-cols-2 gap-2">
            <select name="semester" id="bulk-sem" onchange="renderBulkMonths()" class="bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == summary.active_semester else '' }}>{{ c }}</option>{% endfor %}</select>
            <input type="number" name="nominal" value="10000" step="1000" min="0" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs" placeholder="0 = Hapus"/>
          </div>
        </div>
        <div class="md:col-span-5 space-y-2"><div id="bulk-months-box" class="grid grid-cols-3 gap-2"></div><input type="text" name="catatan" placeholder="Catatan opsional" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/></div>
        <div class="md:col-span-3 flex items-end"><button type="submit" class="w-full bg-sky-600 hover:bg-sky-500 text-white font-semibold py-2.5 rounded-lg text-xs">💾 Simpan Iuran Terpilih</button></div>
      </form>
    </div>

    <div id="atab-keluar" class="atab-pane {{ '' if active_tab == 'keluar' else 'hidden' }}">
      <form method="POST" action="/web/pengeluaran" class="grid grid-cols-1 md:grid-cols-12 gap-3 bg-slate-950/60 border border-slate-800 rounded-xl p-4 items-end">
        <select name="semester" class="md:col-span-1 bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == summary.active_semester else '' }}>{{ c }}</option>{% endfor %}</select>
        <input type="date" name="tanggal" value="{{ today_str }}" class="md:col-span-2 bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs"/>
        <input type="text" name="nama_barang" placeholder="Nama barang / keperluan" required class="md:col-span-3 bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        <input type="number" name="jumlah" value="1" min="1" required class="md:col-span-1 bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs"/>
        <input type="number" name="harga_satuan" min="1" placeholder="Harga (Rp)" required class="md:col-span-2 bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        <input type="text" name="keterangan" placeholder="Nota / toko" class="md:col-span-2 bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        <button type="submit" class="md:col-span-1 bg-amber-600 hover:bg-amber-500 text-white font-semibold py-2 rounded-lg text-xs">+ Catat</button>
      </form>
    </div>

    <div id="atab-admin" class="atab-pane {{ '' if active_tab == 'admin' else 'hidden' }}">
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 bg-slate-950/60 border border-slate-800 rounded-xl p-4">
        <form method="POST" action="/web/admin/add" class="space-y-3">
          <div class="grid grid-cols-2 gap-2">
            <input type="text" name="label" placeholder="Nama (cth: Tatag)" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
            <input type="text" name="phone" placeholder="0812xxxxxxxx / LID" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
          </div>
          <button type="submit" class="bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-4 py-2 rounded-lg text-xs">+ Tambah Admin</button>
        </form>
        <div class="max-h-40 overflow-y-auto divide-y divide-slate-800 text-xs">
          {% for adm in summary.admins %}
          <div class="py-1.5 flex items-center justify-between gap-2">
            <span><b>{{ adm.label }}</b> <span class="text-slate-400">({{ adm.phone }})</span></span>
            {% if adm.protected %}<span class="text-[10px] px-2 py-0.5 rounded bg-slate-800 text-slate-400">Utama</span>{% else %}
            <form method="POST" action="/web/admin/delete" onsubmit="return confirm('Hapus admin ini?')"><input type="hidden" name="phone" value="{{ adm.phone }}"/><button type="submit" class="text-rose-400 font-semibold">Hapus</button></form>{% endif %}
          </div>
          {% endfor %}
        </div>
      </div>
    </div>

    <div id="atab-sistem" class="atab-pane {{ '' if active_tab == 'sistem' else 'hidden' }}">
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2">
          <h3 class="font-semibold text-purple-300 text-sm">Log Webhook Masuk (20 Terakhir — Tersimpan DB)</h3>
          <div class="max-h-48 overflow-y-auto space-y-1.5 text-xs">
            {% for wh in summary.webhooks %}
            <div class="p-2 rounded bg-slate-900 border border-slate-800 flex items-center justify-between gap-2">
              <div class="min-w-0"><div class="truncate"><span class="text-slate-400">[{{ wh.time }}]</span> <b class="{{ 'text-emerald-400' if wh.is_admin else 'text-amber-300' }}">{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}</b> → "{{ wh.text[:32] }}"</div>
                <div class="text-[10px] text-slate-500">HP: {{ wh.member_phone or '-' }} | LID: {{ wh.member_lid or '-' }} | Grup: {{ 'Ya' if wh.is_group else 'Japri' }}</div></div>
              {% if not wh.is_admin and (wh.fallback_phone or wh.member_phone or wh.member_lid) %}
              <form method="POST" action="/web/admin/add" class="shrink-0"><input type="hidden" name="phone" value="{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}"/><input type="hidden" name="label" value="Admin Grup"/><button type="submit" class="bg-emerald-600 text-white px-2 py-1 rounded text-[10px]">+ Admin</button></form>
              {% endif %}
            </div>
            {% else %}<p class="text-slate-500">Belum ada webhook masuk.</p>{% endfor %}
          </div>
        </div>
        <div class="space-y-3">
          <form method="POST" action="/web/test-wa" class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2">
            <h3 class="font-semibold text-cyan-300 text-sm">Tes Kirim Pesan WA (Fonnte)</h3>
            <input type="text" name="target" placeholder="6285797350344 atau 120363...@g.us" required class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
            <input type="text" name="message" value="Tes koneksi Bot Kas Kelas 01SIFE006." required class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
            <button type="submit" class="w-full bg-cyan-600 hover:bg-cyan-500 text-white font-semibold py-2 rounded-lg text-xs">Kirim Tes WA</button>
          </form>
          <div class="bg-slate-950/60 border border-rose-900/60 rounded-xl p-4 flex items-center justify-between gap-2">
            <div class="text-xs"><b class="text-amber-300">Reset Master Excel</b><p class="text-[11px] text-slate-400">Timpa ulang iuran & pengeluaran sesuai file awal Excel.</p></div>
            <form method="POST" action="/web/reset-excel" onsubmit="return confirm('Timpa semua data kembali ke master awal Excel?')"><button type="submit" class="bg-amber-600/20 hover:bg-amber-600/40 text-amber-300 border border-amber-500/40 font-semibold px-3 py-1.5 rounded-lg text-xs">🔄 Sync Excel</button></form>
          </div>
        </div>
      </div>
    </div>
  </section>
  {% endif %}

  <section class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase">Total Kas Masuk</p><p class="text-2xl font-bold text-sky-400 mt-1">Rp {{ "{:,}".format(summary.grand_in).replace(",", ".") }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase">Total Pengeluaran</p><p class="text-2xl font-bold text-amber-400 mt-1">Rp {{ "{:,}".format(summary.grand_out).replace(",", ".") }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-xs uppercase">Sisa Saldo Kas</p><p class="text-2xl font-bold text-emerald-400 mt-1">Rp {{ "{:,}".format(summary.grand_balance).replace(",", ".") }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <p class="text-slate-400 text-xs uppercase">Lunas {{ summary.active_semester }} — {{ summary.active_month }}</p>
      <div class="flex items-baseline justify-between mt-1"><p class="text-2xl font-bold text-indigo-300">{{ summary.paid_active_count }}/{{ summary.student_count }}</p><span class="text-xs font-semibold text-indigo-200">{{ summary.paid_active_pct }}%</span></div>
      <div class="w-full h-2 bg-slate-800 rounded-full mt-2 overflow-hidden"><div class="h-full bg-indigo-500 rounded-full" style="width:{{ summary.paid_active_pct }}%"></div></div>
    </div>
  </section>

  <section class="grid grid-cols-1 lg:grid-cols-3 gap-6">
    <div class="lg:col-span-2 bg-slate-900 border border-slate-800 rounded-2xl p-5"><h2 class="text-base font-semibold mb-3">Grafik Kas Masuk vs Pengeluaran (S1 – S8)</h2><div class="h-60"><canvas id="kasChart"></canvas></div></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col">
      <div class="flex items-center justify-between mb-3"><h2 class="text-base font-semibold">Belum Lunas</h2><button onclick="copyUnpaidWA()" class="text-[11px] bg-emerald-600 hover:bg-emerald-500 text-white px-2.5 py-1 rounded-lg font-semibold">📋 Salin WA</button></div>
      <div class="grid grid-cols-2 gap-2 mb-2">
        <select id="unpaid-sem" onchange="renderUnpaidMonths();renderUnpaidList();" class="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs">{% for c,_,_ in semesters_meta %}<option value="{{ c }}" {{ 'selected' if c == summary.active_semester else '' }}>{{ c }}</option>{% endfor %}</select>
        <select id="unpaid-month" onchange="renderUnpaidList()" class="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs"></select>
      </div>
      <p id="unpaid-count" class="text-xs text-slate-400 mb-2"></p>
      <div id="unpaid-list" class="max-h-40 overflow-y-auto space-y-1 text-xs"></div>
    </div>
  </section>

  <section class="bg-slate-900 border border-slate-800 rounded-2xl p-5 overflow-x-auto">
    <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3 mb-4">
      <div><h2 class="text-lg font-semibold">Status Iuran 35 Mahasiswa (S1 – S8)</h2>{% if is_bendahara %}<p class="text-[11px] text-indigo-300">Klik nominal atau "-" pada bulan mana saja untuk edit langsung.</p>{% endif %}</div>
      <div class="flex flex-wrap items-center gap-2">
        <input type="text" id="search-student" oninput="filterStudents()" placeholder="🔍 Cari nama..." class="bg-slate-950 border border-slate-700 rounded-lg px-3 py-1.5 text-xs"/>
        <select id="filter-status" onchange="filterStudents()" class="bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs"><option value="all">Semua</option><option value="paid">Lunas {{ summary.active_month[:3] }}</option><option value="unpaid">Belum {{ summary.active_month[:3] }}</option></select>
        <div class="flex flex-wrap gap-1">{% for c,_,_ in semesters_meta %}<button type="button" onclick="showSem('{{ c }}')" id="btn-{{ c }}" class="sem-btn px-2.5 py-1.5 rounded-lg text-xs font-semibold {{ 'bg-indigo-600 text-white' if c == summary.active_semester else 'bg-slate-800 text-slate-300' }}">{{ c }}</button>{% endfor %}</div>
      </div>
    </div>
    {% for code, period, months in semesters_meta %}
    <div id="tab-{{ code }}" class="sem-tab {{ '' if code == summary.active_semester else 'hidden' }}">
      <p class="text-xs text-slate-400 mb-2">Periode: <b class="text-slate-200">{{ code }} ({{ period }})</b></p>
      <table class="w-full text-xs text-left">
        <thead class="uppercase bg-slate-800/70 text-slate-300"><tr><th class="px-3 py-2">No</th><th class="px-3 py-2">Nama Mahasiswa/i</th>{% for m in months %}<th class="px-3 py-2 text-right">{{ m[:3] }}</th>{% endfor %}<th class="px-3 py-2 text-right">Total</th><th class="px-3 py-2">Catatan</th></tr></thead>
        <tbody class="divide-y divide-slate-800">
          {% for row in summary.semester_tables[code] %}
          {% set active_paid = summary.semester_tables[summary.active_semester][loop.index0].months_map.get(summary.active_month, 0) > 0 %}
          <tr class="student-row hover:bg-slate-800/40" data-name="{{ row.nama.lower() }}" data-paid="{{ '1' if active_paid else '0' }}">
            <td class="px-3 py-2 text-slate-400">{{ row.no_urut }}</td><td class="px-3 py-2 font-medium whitespace-nowrap">{{ row.nama }}</td>
            {% for m in months %}{% set val = row.months_map[m] %}
              {% if is_bendahara %}<td class="px-3 py-2 text-right"><button type="button" onclick="openCellModal(this)" data-no="{{ row.no_urut }}" data-nama="{{ row.nama }}" data-sem="{{ code }}" data-bulan="{{ m }}" data-val="{{ val }}" data-catatan="{{ row.catatan }}" class="px-2 py-0.5 rounded hover:bg-indigo-500/30 {{ 'text-emerald-400 font-semibold' if val > 0 else 'text-slate-500' }}">{{ "{:,}".format(val).replace(",", ".") if val > 0 else "-" }}</button></td>
              {% else %}<td class="px-3 py-2 text-right {{ 'text-emerald-400 font-semibold' if val > 0 else 'text-slate-500' }}">{{ "{:,}".format(val).replace(",", ".") if val > 0 else "-" }}</td>{% endif %}
            {% endfor %}
            <td class="px-3 py-2 text-right font-bold text-sky-300 whitespace-nowrap">Rp {{ "{:,}".format(row.total).replace(",", ".") }}</td><td class="px-3 py-2 text-slate-400">{{ row.catatan }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% endfor %}
  </section>

  <section class="grid grid-cols-1 lg:grid-cols-3 gap-6">
    <div class="lg:col-span-2 space-y-6">
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 overflow-x-auto">
        <h2 class="text-base font-semibold mb-3">Rincian Pengeluaran Kas</h2>
        <table class="w-full text-xs text-left">
          <thead class="uppercase bg-slate-800/70 text-slate-300"><tr><th class="px-3 py-2">No</th><th class="px-3 py-2">Sem</th><th class="px-3 py-2">Keperluan</th><th class="px-3 py-2 text-center">Qty</th><th class="px-3 py-2 text-right">Total</th>{% if is_bendahara %}<th class="px-3 py-2 text-right">Aksi</th>{% endif %}</tr></thead>
          <tbody class="divide-y divide-slate-800">
            {% for e in summary.expenses %}
            <tr class="hover:bg-slate-800/40"><td class="px-3 py-2 text-slate-400">{{ loop.index }}</td><td class="px-3 py-2 font-semibold text-indigo-300">{{ e.semester }}</td><td class="px-3 py-2">{{ e.nama_barang }} <span class="text-slate-500">({{ e.tanggal }})</span>{% if e.keterangan %}<div class="text-[10px] text-slate-400">{{ e.keterangan }}</div>{% endif %}</td><td class="px-3 py-2 text-center">{{ e.jumlah }}</td><td class="px-3 py-2 text-right font-semibold text-amber-300 whitespace-nowrap">Rp {{ "{:,}".format(e.total_harga).replace(",", ".") }}</td>
            {% if is_bendahara %}<td class="px-3 py-2 text-right"><form method="POST" action="/web/pengeluaran/delete" onsubmit="return confirm('Hapus pengeluaran ini?')"><input type="hidden" name="exp_id" value="{{ e.id }}"/><button type="submit" class="text-rose-400 font-semibold">Hapus</button></form></td>{% endif %}</tr>
            {% else %}<tr><td colspan="{{ 6 if is_bendahara else 5 }}" class="px-3 py-4 text-center text-slate-500">Belum ada pengeluaran.</td></tr>{% endfor %}
          </tbody>
        </table>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 overflow-x-auto">
        <h2 class="text-base font-semibold mb-3">Rekapitulasi Per Semester</h2>
        <table class="w-full text-xs text-left">
          <thead class="uppercase bg-slate-800/70 text-slate-300"><tr><th class="px-3 py-2">Sem</th><th class="px-3 py-2">Periode</th><th class="px-3 py-2 text-right">Kas Masuk</th><th class="px-3 py-2 text-right">Pengeluaran</th><th class="px-3 py-2 text-right">Saldo</th></tr></thead>
          <tbody class="divide-y divide-slate-800">{% for c, p, _ in semesters_meta %}{% set s = summary.semesters[c] %}<tr class="hover:bg-slate-800/40"><td class="px-3 py-2 font-bold text-indigo-300">{{ c }}</td><td class="px-3 py-2 text-slate-300">{{ p }}</td><td class="px-3 py-2 text-right text-sky-300">Rp {{ "{:,}".format(s.kas_masuk).replace(",", ".") }}</td><td class="px-3 py-2 text-right text-amber-300">Rp {{ "{:,}".format(s.pengeluaran).replace(",", ".") }}</td><td class="px-3 py-2 text-right font-semibold text-emerald-300">Rp {{ "{:,}".format(s.selisih).replace(",", ".") }}</td></tr>{% endfor %}</tbody>
        </table>
      </div>
    </div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <h2 class="text-base font-semibold mb-3">Aktivitas Iuran Terbaru</h2>
      <div class="space-y-2 text-xs">{% for lg in summary.recent_logs %}<div class="p-2.5 rounded-lg bg-slate-950/60 border border-slate-800"><div class="font-semibold">{{ lg.nama }}</div><div class="text-slate-400">{{ lg.semester }} {{ lg.bulan }} • <span class="text-emerald-400 font-semibold">Rp {{ "{:,}".format(lg.nominal).replace(",", ".") }}</span></div><div class="text-[10px] text-slate-500 mt-0.5">Oleh {{ lg.actor }} • {{ lg.waktu }}</div></div>{% else %}<p class="text-slate-500">Belum ada aktivitas.</p>{% endfor %}</div>
    </div>
  </section>
</div>

{% if not is_bendahara %}
<div id="login-modal" class="hidden fixed inset-0 bg-black/70 backdrop-blur-sm z-50 flex items-center justify-center p-4">
  <div class="bg-slate-900 border border-slate-700 rounded-2xl p-6 w-full max-w-xs space-y-4">
    <div class="flex items-center justify-between"><h3 class="font-bold text-indigo-300">Login Bendahara</h3><button onclick="document.getElementById('login-modal').classList.add('hidden')" class="text-slate-400">✕</button></div>
    <form method="POST" action="/web/login" class="space-y-3"><input type="password" name="pin" inputmode="numeric" autofocus required placeholder="PIN Bendahara" class="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-sm text-center tracking-widest"/><button type="submit" class="w-full bg-indigo-600 hover:bg-indigo-500 text-white font-semibold py-2 rounded-lg text-sm">Masuk Panel</button></form>
  </div>
</div>
{% else %}
<div id="cell-modal" class="hidden fixed inset-0 bg-black/70 backdrop-blur-sm z-50 flex items-center justify-center p-4">
  <div class="bg-slate-900 border border-slate-700 rounded-2xl p-5 w-full max-w-sm space-y-3">
    <div class="flex items-center justify-between"><h3 class="font-bold text-sky-300 text-sm">Edit Iuran Mahasiswa</h3><button onclick="document.getElementById('cell-modal').classList.add('hidden')" class="text-slate-400">✕</button></div>
    <p id="cm-title" class="text-xs text-slate-300"></p>
    <form method="POST" action="/web/iuran" class="space-y-3">
      <input type="hidden" name="no_urut" id="cm-no"/><input type="hidden" name="semester" id="cm-sem"/><input type="hidden" name="bulan" id="cm-bulan"/>
      <input type="number" name="nominal" id="cm-nominal" min="0" step="1000" required class="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-sm"/>
      <input type="text" name="catatan" id="cm-catatan" placeholder="Catatan mahasiswa (opsional)" class="w-full bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
      <div class="flex gap-2"><button type="submit" class="flex-1 bg-sky-600 hover:bg-sky-500 text-white font-semibold py-2 rounded-lg text-xs">Simpan</button><button type="button" onclick="document.getElementById('cm-nominal').value=0;this.form.submit();" class="bg-rose-600/20 text-rose-300 border border-rose-500/40 font-semibold px-3 py-2 rounded-lg text-xs">Belum Bayar (0)</button></div>
    </form>
  </div>
</div>
{% endif %}

<script>
const SEM_MONTHS={{ sem_months_json|tojson }},SEM_DATA={{ sem_chart_json|tojson }},TABLES_DATA={{ tables_json|tojson }},ACTIVE_SEM={{ summary.active_semester|tojson }},ACTIVE_MONTH={{ summary.active_month|tojson }},APP_URL={{ public_url|tojson }};
function showAdminTab(id){document.querySelectorAll('.atab-pane').forEach(e=>e.classList.add('hidden'));document.getElementById('atab-'+id).classList.remove('hidden');document.querySelectorAll('.atab-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white');b.classList.add('bg-slate-800','text-slate-300');});const a=document.getElementById('atab-btn-'+id);if(a){a.classList.remove('bg-slate-800','text-slate-300');a.classList.add('bg-indigo-600','text-white');}}
function showSem(c){document.querySelectorAll('.sem-tab').forEach(e=>e.classList.add('hidden'));document.getElementById('tab-'+c).classList.remove('hidden');document.querySelectorAll('.sem-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white');b.classList.add('bg-slate-800','text-slate-300');});const a=document.getElementById('btn-'+c);if(a){a.classList.remove('bg-slate-800','text-slate-300');a.classList.add('bg-indigo-600','text-white');}}
function filterStudents(){const q=document.getElementById('search-student').value.toLowerCase().trim(),st=document.getElementById('filter-status').value;document.querySelectorAll('.student-row').forEach(r=>{const mn=(r.dataset.name||'').includes(q),pd=r.dataset.paid==='1';r.style.display=(mn&&(st==='all'||(st==='paid'&&pd)||(st==='unpaid'&&!pd)))?'':'none';});}
function renderBulkMonths(){const box=document.getElementById('bulk-months-box'),sel=document.getElementById('bulk-sem');if(!box||!sel)return;const s=sel.value;box.innerHTML=(SEM_MONTHS[s]||[]).map(m=>`<label class="flex items-center gap-1.5 bg-slate-900 border border-slate-700 rounded-lg px-2 py-1.5 text-[11px] cursor-pointer"><input type="checkbox" name="bulan" value="${m}" ${s===ACTIVE_SEM&&m===ACTIVE_MONTH?'checked':''} class="accent-sky-500"/><span>${m.slice(0,3)}</span></label>`).join('');}
function renderUnpaidMonths(){const s=document.getElementById('unpaid-sem').value;document.getElementById('unpaid-month').innerHTML=(SEM_MONTHS[s]||[]).map(m=>`<option value="${m}" ${s===ACTIVE_SEM&&m===ACTIVE_MONTH?'selected':''}>${m}</option>`).join('');}
function getUnpaid(){const s=document.getElementById('unpaid-sem').value,m=document.getElementById('unpaid-month').value;return(TABLES_DATA[s]||[]).filter(r=>!(r.months_map[m]>0));}
function renderUnpaidList(){const s=document.getElementById('unpaid-sem').value,m=document.getElementById('unpaid-month').value,u=getUnpaid();document.getElementById('unpaid-count').textContent=`${u.length} mahasiswa belum bayar (${s} — ${m})`;document.getElementById('unpaid-list').innerHTML=u.length?u.map(x=>`<div class="px-2 py-1 rounded bg-slate-950/60 border border-slate-800/80">${x.no_urut}. ${x.nama}</div>`).join(''):'<div class="text-emerald-400 font-semibold py-2">🎉 Semua mahasiswa sudah lunas!</div>';}
function copyUnpaidWA(){const s=document.getElementById('unpaid-sem').value,m=document.getElementById('unpaid-month').value,u=getUnpaid();const t=u.length?`📋 *Pengingat Kas Kelas 01SIFE006 (${s} — ${m})*\nBelum lunas (${u.length} org):\n`+u.map(x=>`${x.no_urut}. ${x.nama}`).join('\n')+`\n\nTransparansi: ${APP_URL}`:`🎉 Semua 35 mahasiswa sudah lunas kas *${s} — ${m}*!`;navigator.clipboard.writeText(t).then(()=>alert('Daftar pengingat WA disalin!'));}
function openCellModal(b){const m=document.getElementById('cell-modal');if(!m)return;document.getElementById('cm-no').value=b.dataset.no;document.getElementById('cm-sem').value=b.dataset.sem;document.getElementById('cm-bulan').value=b.dataset.bulan;document.getElementById('cm-title').textContent=`${b.dataset.no}. ${b.dataset.nama} — ${b.dataset.sem} ${b.dataset.bulan}`;document.getElementById('cm-nominal').value=Number(b.dataset.val)>0?b.dataset.val:10000;document.getElementById('cm-catatan').value=b.dataset.catatan||'';m.classList.remove('hidden');}
renderBulkMonths();renderUnpaidMonths();renderUnpaidList();
const ctx=document.getElementById('kasChart');
if(ctx&&window.Chart){new Chart(ctx,{type:'bar',data:{labels:SEM_DATA.labels,datasets:[{label:'Kas Masuk',data:SEM_DATA.in_vals,backgroundColor:'rgba(56,189,248,0.8)',borderRadius:6},{label:'Pengeluaran',data:SEM_DATA.out_vals,backgroundColor:'rgba(251,191,36,0.8)',borderRadius:6}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:'#cbd5e1',font:{size:11}}}},scales:{x:{ticks:{color:'#94a3b8'},grid:{display:false}},y:{ticks:{color:'#94a3b8'},grid:{color:'rgba(148,163,184,0.12)'}}}}});}
</script></body></html>"""


@app.route("/", methods=["GET"])
def index():
    logged = session.get("is_bendahara") is True
    s = get_summary(include_private=logged)
    return render_template_string(
        DASHBOARD_HTML, summary=s, semesters_meta=SEMESTERS_META,
        sem_months_json={c: m for c, _, m in SEMESTERS_META},
        sem_chart_json={"labels": [c for c, _, _ in SEMESTERS_META], "in_vals": [s["semesters"][c]["kas_masuk"] for c, _, _ in SEMESTERS_META], "out_vals": [s["semesters"][c]["pengeluaran"] for c, _, _ in SEMESTERS_META]},
        tables_json=s["semester_tables"], public_url=PUBLIC_APP_URL, is_bendahara=logged,
        msg=request.args.get("msg", ""), status=request.args.get("status", "ok"),
        open_panel=request.args.get("panel", "") == "1", active_tab=request.args.get("tab", "iuran"),
        today_str=datetime.now(WIB).strftime("%Y-%m-%d"),
    )

@app.route("/web/login", methods=["POST"])
def web_login():
    if verify_pin(request.form.get("pin", "")):
        session.permanent = True; session["is_bendahara"] = True
        return redirect(url_for("index", msg="Mode Bendahara aktif.", status="ok", panel="1", tab="iuran"))
    return redirect(url_for("index", msg="PIN Bendahara salah!", status="err"))

@app.route("/web/logout", methods=["POST"])
def web_logout():
    session.pop("is_bendahara", None)
    return redirect(url_for("index", msg="Panel Bendahara dikunci.", status="ok"))

@app.route("/web/iuran", methods=["POST"])
def web_iuran():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    u, sem, bln, nom = safe_int(request.form.get("no_urut")), request.form.get("semester", current_sem_month()[0]).upper(), request.form.get("bulan", current_sem_month()[1]).upper(), max(0, safe_int(request.form.get("nominal")))
    if u > 0 and sem in SEMESTER_MAP and bln in SEMESTER_MAP[sem][1]:
        upsert_iuran(u, sem, bln, nom, "Web Bendahara", request.form.get("catatan"))
        return redirect(url_for("index", msg=f"Iuran {sem} {bln} berhasil disimpan.", status="ok"))
    return redirect(url_for("index", msg="Input iuran tidak valid.", status="err"))

@app.route("/web/iuran-bulk", methods=["POST"])
def web_iuran_bulk():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    u, sem, nom, cat = safe_int(request.form.get("no_urut")), request.form.get("semester", current_sem_month()[0]).upper(), max(0, safe_int(request.form.get("nominal"))), request.form.get("catatan", "")
    ms = [m.upper() for m in request.form.getlist("bulan") if sem in SEMESTER_MAP and m.upper() in SEMESTER_MAP[sem][1]]
    if u > 0 and ms:
        for i, m in enumerate(ms): upsert_iuran(u, sem, m, nom, "Web Bendahara", cat if (i == 0 and cat.strip()) else None)
        return redirect(url_for("index", msg=f"Berhasil update {len(ms)} bulan ({', '.join(ms)}).", status="ok", panel="1", tab="iuran"))
    return redirect(url_for("index", msg="Pilih minimal satu bulan.", status="err", panel="1", tab="iuran"))

@app.route("/web/pengeluaran", methods=["POST"])
def web_pengeluaran():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    sem = request.form.get("semester", current_sem_month()[0]).upper()
    sem = sem if sem in SEMESTER_MAP else current_sem_month()[0]
    brg, qty, hrg = request.form.get("nama_barang", "").strip(), max(1, safe_int(request.form.get("jumlah"), 1)), max(0, safe_int(request.form.get("harga_satuan")))
    if brg and hrg > 0:
        add_expense(sem, brg, qty, hrg, request.form.get("keterangan", "").strip(), "Web Bendahara", request.form.get("tanggal", ""))
        return redirect(url_for("index", msg=f"Pengeluaran '{brg}' dicatat.", status="ok", panel="1", tab="keluar"))
    return redirect(url_for("index", msg="Nama barang dan harga satuan wajib diisi.", status="err", panel="1", tab="keluar"))

@app.route("/web/pengeluaran/delete", methods=["POST"])
def web_del_pengeluaran():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    ok = del_expense(safe_int(request.form.get("exp_id")))
    return redirect(url_for("index", msg="Pengeluaran dihapus." if ok else "Item tidak ditemukan.", status="ok" if ok else "err"))

@app.route("/web/admin/add", methods=["POST"])
def web_add_admin():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    ok, res = add_admin(request.form.get("phone", ""), request.form.get("label", "Bendahara"))
    return redirect(url_for("index", msg=f"Admin ditambahkan ({res})." if ok else res, status="ok" if ok else "err", panel="1", tab="admin"))

@app.route("/web/admin/delete", methods=["POST"])
def web_del_admin():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    ok, res = del_admin(request.form.get("phone", ""))
    return redirect(url_for("index", msg=f"Admin {res} dihapus." if ok else res, status="ok" if ok else "err", panel="1", tab="admin"))

@app.route("/web/reset-excel", methods=["POST"])
def web_reset_excel():
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    init_kas_db(force_seed=True)
    return redirect(url_for("index", msg="Data disinkronkan ulang sesuai master Excel.", status="ok", panel="1", tab="sistem"))

@app.route("/web/test-wa", methods=["GET", "POST"])
def web_test_wa():
    if request.method == "GET": return redirect(url_for("index"))
    if not is_bendahara(): return redirect(url_for("index", msg="Silakan login Bendahara dulu.", status="err"))
    return redirect(url_for("index", msg=f"Hasil tes WA: {send_wa(request.form.get('target','').strip(), request.form.get('message','').strip())}", status="ok", panel="1", tab="sistem"))

@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "Kas Kelas 01SIFE006", "timestamp": datetime.now(WIB).isoformat()}), 200

@app.route("/api/summary", methods=["GET"])
def api_summary():
    return jsonify(get_summary(include_private=False)), 200

@app.route("/download-excel", methods=["GET"])
def download_excel():
    return send_file(generate_excel_bytes(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=f"Laporan_Keuangan_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx")

@app.route("/webhook", methods=["GET", "POST"])
@app.route("/webhook/whatsapp", methods=["GET", "POST"])
def fonnte_webhook():
    if request.method == "GET": return jsonify({"status": "ok", "webhook": "kas-kelas-01sife006 active"}), 200
    payload = request.get_json(force=True, silent=True)
    if not isinstance(payload, dict) or not payload:
        if request.form: payload = request.form.to_dict()
        else:
            try: p = json.loads(request.get_data(as_text=True) or "{}"); payload = p if isinstance(p, dict) else {}
            except Exception: payload = {}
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
