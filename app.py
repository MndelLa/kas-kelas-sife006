import json
import os
import re
import tempfile
from collections import deque
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import psycopg2
import requests
from flask import Flask, jsonify, redirect, render_template_string, request, send_file, url_for
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
WIB = timezone(timedelta(hours=7))

FONNTE_TOKEN = os.environ.get("FONNTE_TOKEN", "").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
PUBLIC_APP_URL = os.environ.get("PUBLIC_APP_URL", "https://kas-kelas-sife006.onrender.com").rstrip("/")
ADMIN_WEB_PIN = os.environ.get("ADMIN_WEB_PIN", "0106").strip()

RECENT_WEBHOOKS = deque(maxlen=15)

DEFAULT_ADMINS = [
    ("6285707350344", "Franda"),
    ("6285797350344", "Franda (LID)"),
    ("6281399685194", "Airin"),
    ("6289503008446", "Viola"),
    ("6281297224294", "Tatag"),
    ("6285117130048", "Bot Kas Kelas"),
]

ENV_ADMIN_NUMBERS = set()
for raw_num in os.environ.get("EXTRA_ADMIN_NUMBERS", "").split(","):
    clean_num = re.sub(r"\D", "", raw_num)
    if clean_num:
        if clean_num.startswith("0"):
            clean_num = "62" + clean_num[1:]
        ENV_ADMIN_NUMBERS.add(clean_num)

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
SEMESTER_MAP = {code: (period, months) for code, period, months in SEMESTERS_META}

MONTH_ALIASES = {
    "jan": "JANUARI", "januari": "JANUARI", "january": "JANUARI",
    "feb": "FEBRUARI", "februari": "FEBRUARI", "february": "FEBRUARI",
    "mar": "MARET", "maret": "MARET", "march": "MARET",
    "apr": "APRIL", "april": "APRIL",
    "mei": "MEI", "may": "MEI",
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
    (1, "S1", "SEPTEMBER", 30000), (1, "S1", "OKTOBER", 10000),
    (2, "S1", "SEPTEMBER", 30000), (2, "S1", "OKTOBER", 10000), (2, "S1", "NOVEMBER", 10000),
    (3, "S1", "SEPTEMBER", 30000), (3, "S1", "OKTOBER", 10000), (3, "S1", "NOVEMBER", 10000), (3, "S1", "DESEMBER", 10000),
    (4, "S1", "SEPTEMBER", 30000), (4, "S1", "OKTOBER", 10000),
    (5, "S1", "SEPTEMBER", 30000), (5, "S1", "OKTOBER", 10000), (5, "S1", "NOVEMBER", 10000),
    (6, "S1", "SEPTEMBER", 30000), (6, "S1", "OKTOBER", 10000), (6, "S1", "NOVEMBER", 10000), (6, "S1", "DESEMBER", 10000),
    (7, "S1", "SEPTEMBER", 30000), (7, "S1", "OKTOBER", 10000),
    (8, "S1", "SEPTEMBER", 30000), (8, "S1", "OKTOBER", 10000), (8, "S1", "NOVEMBER", 10000), (8, "S1", "DESEMBER", 10000),
    (9, "S1", "SEPTEMBER", 30000),
    (10, "S1", "SEPTEMBER", 30000), (10, "S1", "OKTOBER", 10000), (10, "S1", "NOVEMBER", 10000),
    (11, "S1", "SEPTEMBER", 30000), (11, "S1", "OKTOBER", 10000), (11, "S1", "NOVEMBER", 10000),
    (12, "S1", "SEPTEMBER", 30000), (12, "S1", "OKTOBER", 10000), (12, "S1", "NOVEMBER", 10000),
    (13, "S1", "SEPTEMBER", 30000), (13, "S1", "OKTOBER", 10000), (13, "S1", "NOVEMBER", 10000),
    (14, "S1", "SEPTEMBER", 30000), (14, "S1", "OKTOBER", 10000), (14, "S1", "NOVEMBER", 10000),
    (15, "S1", "SEPTEMBER", 30000), (15, "S1", "OKTOBER", 10000), (15, "S1", "NOVEMBER", 10000),
    (17, "S1", "OKTOBER", 10000),
    (18, "S1", "SEPTEMBER", 30000), (18, "S1", "OKTOBER", 10000), (18, "S1", "NOVEMBER", 10000),
    (19, "S1", "SEPTEMBER", 30000), (19, "S1", "OKTOBER", 10000), (19, "S1", "NOVEMBER", 10000),
    (20, "S1", "SEPTEMBER", 30000), (20, "S1", "OKTOBER", 10000),
    (21, "S1", "SEPTEMBER", 30000), (21, "S1", "OKTOBER", 10000), (21, "S1", "NOVEMBER", 10000),
    (22, "S1", "SEPTEMBER", 30000), (22, "S1", "OKTOBER", 10000),
    (23, "S1", "SEPTEMBER", 30000), (23, "S1", "OKTOBER", 10000),
    (24, "S1", "SEPTEMBER", 30000),
    (25, "S1", "SEPTEMBER", 30000), (25, "S1", "OKTOBER", 10000), (25, "S1", "NOVEMBER", 10000),
    (26, "S1", "SEPTEMBER", 30000), (26, "S1", "OKTOBER", 10000), (26, "S1", "NOVEMBER", 10000),
    (27, "S1", "SEPTEMBER", 30000), (27, "S1", "OKTOBER", 10000),
    (28, "S1", "SEPTEMBER", 30000), (28, "S1", "OKTOBER", 10000), (28, "S1", "NOVEMBER", 10000), (28, "S1", "DESEMBER", 10000),
    (29, "S1", "SEPTEMBER", 30000), (29, "S1", "OKTOBER", 10000), (29, "S1", "NOVEMBER", 10000),
    (30, "S1", "SEPTEMBER", 30000), (30, "S1", "OKTOBER", 10000), (30, "S1", "NOVEMBER", 10000),
    (31, "S1", "SEPTEMBER", 30000), (31, "S1", "OKTOBER", 10000), (31, "S1", "NOVEMBER", 10000),
    (32, "S1", "SEPTEMBER", 30000), (32, "S1", "OKTOBER", 10000),
    (33, "S1", "SEPTEMBER", 30000), (33, "S1", "OKTOBER", 10000), (33, "S1", "NOVEMBER", 10000),
    (34, "S1", "SEPTEMBER", 30000), (34, "S1", "OKTOBER", 10000), (34, "S1", "NOVEMBER", 10000),
    (35, "S1", "SEPTEMBER", 30000), (35, "S1", "OKTOBER", 10000),
    (22, "S2", "JANUARI", 10000),
]

INITIAL_EXPENSES = [
    ("S1", "2026-10-01", "Kabel Serat 7 Meter", 2, 70000, 140000, ""),
    ("S1", "2026-10-01", "Stop Kontak 4 Lubang (Non-Broco)", 1, 35000, 35000, ""),
    ("S1", "2026-10-01", "Stop Kontak 5 Lubang (Non-Broco)", 1, 35000, 35000, ""),
    ("S1", "2026-10-01", "Stop Kontak Broco 4 Lubang", 5, 70000, 350000, ""),
    ("S1", "2026-10-01", "Steker (Non-Broco)", 2, 15000, 30000, ""),
    ("S1", "2026-10-01", "Steker T", 2, 30000, 60000, ""),
    ("S1", "2026-10-01", "Steker Broco", 5, 20000, 100000, ""),
    ("S1", "2026-10-01", "Spidol (1 Dus)", 1, 90000, 90000, ""),
    ("S1", "2026-10-01", "Isi Spidol", 4, 20000, 80000, ""),
    ("S1", "2026-10-01", "Penghapus", 1, 13000, 13000, ""),
    ("S1", "2026-10-01", "Ongkos Jalan", 1, 62000, 62000, ""),
]


def get_conn():
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL belum diatur.")
    url = DATABASE_URL.replace("postgres://", "postgresql://", 1) if DATABASE_URL.startswith("postgres://") else DATABASE_URL
    return psycopg2.connect(url)


def normalize_phone(raw: Any) -> str:
    s = str(raw or "").strip()
    if "@" in s:
        s = s.split("@", 1)[0]
    digits = re.sub(r"\D", "", s)
    if not digits:
        return ""
    return "62" + digits[1:] if digits.startswith("0") else digits


def get_all_admins() -> Dict[str, str]:
    admins = {p: name for p, name in DEFAULT_ADMINS}
    for p in ENV_ADMIN_NUMBERS:
        admins.setdefault(p, "Admin")
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT phone, label FROM kas_kelas_admins ORDER BY created_at ASC;")
                for phone, label in cur.fetchall():
                    norm = normalize_phone(phone)
                    if norm:
                        admins[norm] = label or "Admin"
        finally:
            conn.close()
    except Exception:
        pass
    return admins


def match_admin(candidates: List[str]) -> Tuple[bool, str]:
    admins = get_all_admins()
    for c in candidates:
        p = normalize_phone(c)
        if p and p in admins:
            return True, admins[p]
    return False, (normalize_phone(candidates[0]) if candidates else "Unknown")


def add_admin_number(phone: str, label: str) -> Tuple[bool, str]:
    norm = normalize_phone(phone)
    if len(norm) < 8:
        return False, "Nomor / ID WhatsApp tidak valid."
    clean_label = (label or "Bendahara").strip()[:40]
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "INSERT INTO kas_kelas_admins (phone, label) VALUES (%s, %s) ON CONFLICT (phone) DO UPDATE SET label = EXCLUDED.label;",
                (norm, clean_label),
            )
        conn.commit()
        return True, norm
    finally:
        conn.close()


def remove_admin_number(phone: str) -> Tuple[bool, str]:
    norm = normalize_phone(phone)
    if norm in {p for p, _ in DEFAULT_ADMINS}:
        return False, "Nomor admin bawaan utama tidak dapat dihapus."
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_admins WHERE phone = %s;", (norm,))
            deleted = cur.rowcount
        conn.commit()
        return (True, norm) if deleted else (False, "Nomor tidak ditemukan di daftar admin tambahan.")
    finally:
        conn.close()


def format_rp(amount: int) -> str:
    return f"Rp {int(amount):,}".replace(",", ".")


def parse_nominal(token: str) -> Optional[int]:
    t = token.strip().lower().replace("rp", "").replace(".", "").replace(",", "")
    m = re.match(r"^(\d+(?:\.\d+)?)(k|rb|ribu|jt|juta)?$", t)
    if not m:
        return None
    val = float(m.group(1))
    unit = m.group(2) or ""
    if unit in ("k", "rb", "ribu"):
        val *= 1000
    elif unit in ("jt", "juta"):
        val *= 1_000_000
    return int(round(val))


def init_kas_db(force_seed: bool = False) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT column_name FROM information_schema.columns WHERE table_name = 'kas_kelas_mahasiswa';")
            existing_cols = {r[0] for r in cur.fetchall()}
            if existing_cols and "nama" not in existing_cols:
                cur.execute("DROP TABLE IF EXISTS kas_kelas_iuran CASCADE;")
                cur.execute("DROP TABLE IF EXISTS kas_kelas_pengeluaran CASCADE;")
                cur.execute("DROP TABLE IF EXISTS kas_kelas_mahasiswa CASCADE;")

            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_mahasiswa (no_urut INTEGER PRIMARY KEY, nama TEXT NOT NULL, catatan TEXT DEFAULT '');")
            cur.execute("ALTER TABLE kas_kelas_mahasiswa DROP COLUMN IF EXISTS nim;")
            cur.execute("CREATE TABLE IF NOT EXISTS kas_kelas_admins (phone TEXT PRIMARY KEY, label TEXT NOT NULL DEFAULT 'Bendahara', created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);")
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS kas_kelas_iuran (
                    id SERIAL PRIMARY KEY,
                    no_urut INTEGER NOT NULL REFERENCES kas_kelas_mahasiswa(no_urut) ON DELETE CASCADE,
                    semester TEXT NOT NULL,
                    bulan TEXT NOT NULL,
                    nominal INTEGER NOT NULL DEFAULT 0,
                    updated_by TEXT DEFAULT '',
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE (no_urut, semester, bulan)
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS kas_kelas_pengeluaran (
                    id SERIAL PRIMARY KEY,
                    semester TEXT NOT NULL DEFAULT 'S1',
                    tanggal DATE NOT NULL DEFAULT CURRENT_DATE,
                    nama_barang TEXT NOT NULL,
                    jumlah INTEGER NOT NULL DEFAULT 1,
                    harga_satuan INTEGER NOT NULL DEFAULT 0,
                    total_harga INTEGER NOT NULL DEFAULT 0,
                    keterangan TEXT DEFAULT '',
                    created_by TEXT DEFAULT '',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )

            for phone, label in DEFAULT_ADMINS:
                cur.execute(
                    "INSERT INTO kas_kelas_admins (phone, label) VALUES (%s, %s) ON CONFLICT (phone) DO UPDATE SET label = EXCLUDED.label;",
                    (phone, label),
                )

            for no_urut, nama, catatan in STUDENTS_SEED:
                cur.execute(
                    "INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan) VALUES (%s, %s, %s) ON CONFLICT (no_urut) DO UPDATE SET nama = EXCLUDED.nama;",
                    (no_urut, nama, catatan),
                )

            cur.execute("SELECT COUNT(*) FROM kas_kelas_iuran;")
            if force_seed or cur.fetchone()[0] == 0:
                if force_seed:
                    cur.execute("DELETE FROM kas_kelas_iuran;")
                for no_urut, sem, bulan, nominal in INITIAL_IURAN:
                    cur.execute(
                        "INSERT INTO kas_kelas_iuran (no_urut, semester, bulan, nominal, updated_by) VALUES (%s, %s, %s, %s, 'Import Excel') ON CONFLICT (no_urut, semester, bulan) DO NOTHING;",
                        (no_urut, sem, bulan, nominal),
                    )

            cur.execute("SELECT COUNT(*) FROM kas_kelas_pengeluaran;")
            if force_seed or cur.fetchone()[0] == 0:
                if force_seed:
                    cur.execute("DELETE FROM kas_kelas_pengeluaran;")
                for sem, tgl, brg, qty, hrg, tot, ket in INITIAL_EXPENSES:
                    cur.execute(
                        "INSERT INTO kas_kelas_pengeluaran (semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, keterangan, created_by) VALUES (%s, %s, %s, %s, %s, %s, %s, 'Import Excel');",
                        (sem, tgl, brg, qty, hrg, tot, ket),
                    )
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
                num = int(q)
                for r in rows:
                    if r[0] == num:
                        return r
            for fn in (lambda r: r[1] == q, lambda r: q in r[1].split(), lambda r: q in r[1]):
                for r in rows:
                    if fn(r):
                        return r
            return None
    finally:
        conn.close()


def infer_semester_for_month(bulan: str, explicit_sem: Optional[str] = None) -> str:
    if explicit_sem and explicit_sem.upper() in SEMESTER_MAP:
        return explicit_sem.upper()
    return "S1" if bulan.upper() in ("JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER") else "S2"


def upsert_iuran(no_urut: int, semester: str, bulan: str, nominal: int, actor: str, catatan: Optional[str] = None) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if nominal <= 0:
                cur.execute("DELETE FROM kas_kelas_iuran WHERE no_urut = %s AND semester = %s AND bulan = %s;", (no_urut, semester, bulan))
            else:
                cur.execute(
                    """
                    INSERT INTO kas_kelas_iuran (no_urut, semester, bulan, nominal, updated_by, updated_at)
                    VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (no_urut, semester, bulan)
                    DO UPDATE SET nominal = EXCLUDED.nominal, updated_by = EXCLUDED.updated_by, updated_at = CURRENT_TIMESTAMP;
                    """,
                    (no_urut, semester, bulan, nominal, actor),
                )
            if catatan is not None and catatan.strip():
                cur.execute("UPDATE kas_kelas_mahasiswa SET catatan = %s WHERE no_urut = %s;", (catatan.strip(), no_urut))
        conn.commit()
    finally:
        conn.close()


def insert_pengeluaran(semester: str, nama_barang: str, jumlah: int, harga_satuan: int, keterangan: str, actor: str) -> int:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO kas_kelas_pengeluaran (semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, keterangan, created_by)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s) RETURNING id;
                """,
                (semester, datetime.now(WIB).date(), nama_barang, jumlah, harga_satuan, jumlah * harga_satuan, keterangan, actor),
            )
            new_id = cur.fetchone()[0]
        conn.commit()
        return new_id
    finally:
        conn.close()


def delete_pengeluaran_by_id(exp_id: int) -> bool:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id = %s;", (exp_id,))
            deleted = cur.rowcount
        conn.commit()
        return deleted > 0
    finally:
        conn.close()


def delete_last_pengeluaran() -> Optional[Dict[str, Any]]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT id, semester, nama_barang, total_harga FROM kas_kelas_pengeluaran ORDER BY id DESC LIMIT 1;")
            row = cur.fetchone()
            if not row:
                return None
            cur.execute("DELETE FROM kas_kelas_pengeluaran WHERE id = %s;", (row[0],))
        conn.commit()
        return {"id": row[0], "semester": row[1], "nama_barang": row[2], "total_harga": row[3]}
    finally:
        conn.close()


def get_summary_data() -> Dict[str, Any]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut, nama, COALESCE(catatan, '') FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            students = cur.fetchall()
            cur.execute("SELECT no_urut, semester, bulan, nominal FROM kas_kelas_iuran;")
            iuran_rows = cur.fetchall()
            cur.execute("SELECT id, semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, COALESCE(keterangan, ''), COALESCE(created_by, '') FROM kas_kelas_pengeluaran ORDER BY tanggal ASC, id ASC;")
            exp_rows = cur.fetchall()
            cur.execute("SELECT m.nama, i.semester, i.bulan, i.nominal, COALESCE(i.updated_by, ''), i.updated_at FROM kas_kelas_iuran i JOIN kas_kelas_mahasiswa m ON m.no_urut = i.no_urut ORDER BY i.updated_at DESC LIMIT 8;")
            recent_iuran = cur.fetchall()

        paid_map = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
        semesters, semester_tables = {}, {}
        grand_in = grand_out = 0

        for code, period, months in SEMESTERS_META:
            kas_masuk = sum(r[3] for r in iuran_rows if r[1] == code)
            pengeluaran = sum(r[6] for r in exp_rows if r[1] == code)
            grand_in += kas_masuk
            grand_out += pengeluaran
            semesters[code] = {"period": period, "months": months, "kas_masuk": int(kas_masuk), "pengeluaran": int(pengeluaran), "selisih": int(kas_masuk - pengeluaran)}
            semester_tables[code] = [
                {"no_urut": no_u, "nama": nm, "months": [paid_map.get((no_u, code, m), 0) for m in months], "total": sum(paid_map.get((no_u, code, m), 0) for m in months), "catatan": cat}
                for no_u, nm, cat in students
            ]

        protected = {p for p, _ in DEFAULT_ADMINS}
        admins_list = [{"phone": p, "label": lbl, "protected": p in protected} for p, lbl in get_all_admins().items()]

        return {
            "student_count": len(students),
            "students": [{"no_urut": s[0], "nama": s[1], "catatan": s[2]} for s in students],
            "grand_in": int(grand_in),
            "grand_out": int(grand_out),
            "grand_balance": int(grand_in - grand_out),
            "semesters": semesters,
            "semester_tables": semester_tables,
            "expenses": [{"id": r[0], "semester": r[1], "tanggal": str(r[2]), "nama_barang": r[3], "jumlah": int(r[4]), "harga_satuan": int(r[5]), "total_harga": int(r[6]), "keterangan": r[7], "created_by": r[8]} for r in exp_rows],
            "admins": admins_list,
            "recent_logs": [{"nama": r[0], "semester": r[1], "bulan": r[2], "nominal": int(r[3]), "actor": r[4], "waktu": r[5].strftime("%d/%m %H:%M") if r[5] else ""} for r in recent_iuran],
            "webhooks": list(RECENT_WEBHOOKS),
        }
    finally:
        conn.close()


def generate_excel_report() -> str:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT no_urut, nama, COALESCE(catatan, '') FROM kas_kelas_mahasiswa ORDER BY no_urut;")
            students = cur.fetchall()
            cur.execute("SELECT no_urut, semester, bulan, nominal FROM kas_kelas_iuran;")
            iuran_rows = cur.fetchall()
            cur.execute("SELECT semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, COALESCE(keterangan, '') FROM kas_kelas_pengeluaran ORDER BY tanggal ASC, id ASC;")
            exp_rows = cur.fetchall()
    finally:
        conn.close()

    paid_map = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1E3A8A")
    sub_fill = PatternFill("solid", fgColor="DBEAFE")
    total_fill = PatternFill("solid", fgColor="FEF3C7")
    bold_white = Font(bold=True, color="FFFFFF")
    bold_dark = Font(bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for code, period, months in SEMESTERS_META:
        ws = wb.create_sheet(title=code)
        ws.merge_cells("A1:J1")
        ws["A1"] = f"LAPORAN KAS KELAS 01SIFE006 — SEMESTER {code} ({period})"
        ws["A1"].font = Font(bold=True, size=13, color="1E3A8A")
        ws["A1"].alignment = Alignment(horizontal="center")

        ws.append([])
        ws.append(["NO", "NAMA MAHASISWA/I"] + months + ["TOTAL DIBAYAR", "KETERANGAN"])
        for col_idx in range(1, 11):
            c = ws.cell(row=3, column=col_idx)
            c.fill, c.font, c.alignment, c.border = header_fill, bold_white, Alignment(horizontal="center", vertical="center"), border

        for idx, (no_urut, nama, catatan) in enumerate(students, start=4):
            ws.append([no_urut, nama] + [paid_map.get((no_urut, code, m), 0) for m in months] + [f"=SUM(C{idx}:H{idx})", catatan])
            for c_i in range(1, 11):
                c = ws.cell(row=idx, column=c_i)
                c.border = border
                if 3 <= c_i <= 9:
                    c.number_format = "#,##0"

        tot_row = len(students) + 4
        ws.cell(row=tot_row, column=2, value=f"TOTAL KAS {code} ({period})").font = bold_dark
        for c_i in range(3, 10):
            col_ltr = get_column_letter(c_i)
            c = ws.cell(row=tot_row, column=c_i, value=f"=SUM({col_ltr}4:{col_ltr}{tot_row - 1})")
            c.font, c.fill, c.number_format, c.border = bold_dark, total_fill, "#,##0", border
        for i, w in enumerate([5, 32, 13, 13, 13, 13, 13, 13, 16, 24], start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    ws_exp = wb.create_sheet(title="Pengeluaran KAS")
    ws_exp.merge_cells("A1:H1")
    ws_exp["A1"] = "RINCIAN PENGELUARAN & REKAPITULASI KAS KELAS 01SIFE006"
    ws_exp["A1"].font = Font(bold=True, size=13, color="1E3A8A")
    ws_exp["A1"].alignment = Alignment(horizontal="center")

    ws_exp.append([])
    ws_exp.append(["NO", "SEMESTER", "TANGGAL", "NAMA BARANG / KEPERLUAN", "QTY", "HARGA SATUAN", "TOTAL HARGA", "KETERANGAN"])
    for c_i in range(1, 9):
        c = ws_exp.cell(row=3, column=c_i)
        c.fill, c.font, c.alignment, c.border = header_fill, bold_white, Alignment(horizontal="center"), border

    for idx, (sem, tgl, brg, qty, hrg, tot, ket) in enumerate(exp_rows, start=4):
        ws_exp.append([idx - 3, sem, str(tgl), brg, qty, hrg, f"=E{idx}*F{idx}", ket])
        for c_i in range(1, 9):
            c = ws_exp.cell(row=idx, column=c_i)
            c.border = border
            if c_i in (6, 7):
                c.number_format = "#,##0"

    last_exp_row = max(4, len(exp_rows) + 3)
    tot_exp_row = last_exp_row + 1
    ws_exp.cell(row=tot_exp_row, column=4, value="TOTAL PENGELUARAN").font = bold_dark
    tot_cell = ws_exp.cell(row=tot_exp_row, column=7, value=f"=SUM(G4:G{last_exp_row})" if exp_rows else 0)
    tot_cell.font, tot_cell.fill, tot_cell.number_format = bold_dark, total_fill, "#,##0"

    recap_start = tot_exp_row + 3
    ws_exp.cell(row=recap_start, column=2, value="REKAPITULASI PER SEMESTER").font = bold_dark
    recap_hdr = recap_start + 1
    for off, title in enumerate(["SEMESTER", "KAS MASUK", "PENGELUARAN", "SALDO"], start=2):
        c = ws_exp.cell(row=recap_hdr, column=off, value=title)
        c.fill, c.font, c.border = sub_fill, bold_dark, border

    for idx_s, (code, _, _) in enumerate(SEMESTERS_META, start=recap_hdr + 1):
        ws_exp.cell(row=idx_s, column=2, value=code).border = border
        c_in = ws_exp.cell(row=idx_s, column=3, value=f"={code}!I{len(students) + 4}")
        c_out = ws_exp.cell(row=idx_s, column=4, value=f'=SUMIF(B4:B{last_exp_row},"{code}",G4:G{last_exp_row})' if exp_rows else 0)
        c_bal = ws_exp.cell(row=idx_s, column=5, value=f"=C{idx_s}-D{idx_s}")
        for c in (c_in, c_out, c_bal):
            c.number_format, c.border = "#,##0", border

    chart = BarChart()
    chart.title, chart.y_axis.title, chart.x_axis.title = "Kas Masuk vs Pengeluaran (S1-S8)", "Rupiah", "Semester"
    chart.add_data(Reference(ws_exp, min_col=3, min_row=recap_hdr, max_col=4, max_row=recap_hdr + 8), titles_from_data=True)
    chart.set_categories(Reference(ws_exp, min_col=2, min_row=recap_hdr + 1, max_row=recap_hdr + 8))
    chart.width, chart.height = 18, 10
    ws_exp.add_chart(chart, f"G{recap_start}")

    for i, w in enumerate([5, 11, 13, 32, 8, 15, 16, 24], start=1):
        ws_exp.column_dimensions[get_column_letter(i)].width = w

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    wb.save(tmp.name)
    return tmp.name


def send_fonnte_text(target: str, message: str, fallback_phone: str = "") -> str:
    if not FONNTE_TOKEN or not target:
        return "SKIP: token/target kosong"
    try:
        resp = requests.post("https://api.fonnte.com/send", headers={"Authorization": FONNTE_TOKEN}, data={"target": target, "message": message}, timeout=20)
        print(f"[FONNTE SEND] target={target} status={resp.status_code} body={resp.text[:160]}", flush=True)
        if fallback_phone and fallback_phone != target and ("invalid group id" in resp.text.lower() or '"status":false' in resp.text.lower()):
            fb_msg = f"_(Balasan perintah grup — grup dibatasi paket Free Fonnte)_\n{message}"
            resp_fb = requests.post("https://api.fonnte.com/send", headers={"Authorization": FONNTE_TOKEN}, data={"target": fallback_phone, "message": fb_msg}, timeout=20)
            print(f"[FONNTE FALLBACK] target={fallback_phone} status={resp_fb.status_code} body={resp_fb.text[:160]}", flush=True)
            return f"Fallback japri {fallback_phone}: {resp_fb.text[:100]}"
        return resp.text[:120]
    except Exception as exc:
        print(f"[FONNTE ERR] {exc}", flush=True)
        return f"ERR: {exc}"


def send_fonnte_excel(target: str, xlsx_path: str, caption: str, fallback_phone: str = "") -> None:
    if not FONNTE_TOKEN or not target:
        return
    send_target = fallback_phone if ("@g.us" in target and fallback_phone) else target
    try:
        with open(xlsx_path, "rb") as f:
            resp = requests.post(
                "https://api.fonnte.com/send",
                headers={"Authorization": FONNTE_TOKEN},
                data={"target": send_target, "message": caption},
                files={"file": (f"Laporan_Kas_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                timeout=30,
            )
        if resp.status_code != 200 or '"status":false' in resp.text.lower():
            send_fonnte_text(send_target, f"{caption}\n📥 Link download langsung:\n{PUBLIC_APP_URL}/download-excel", fallback_phone)
    except Exception:
        send_fonnte_text(send_target, f"{caption}\n📥 Link download langsung:\n{PUBLIC_APP_URL}/download-excel", fallback_phone)


def analyze_with_gemini(summary: Dict[str, Any]) -> str:
    if not GEMINI_API_KEY:
        return f"📊 *Ringkasan Kas 01SIFE006*\n• Masuk: {format_rp(summary['grand_in'])}\n• Keluar: {format_rp(summary['grand_out'])}\n• Saldo: {format_rp(summary['grand_balance'])}"
    light = {k: summary[k] for k in ("student_count", "grand_in", "grand_out", "grand_balance", "semesters", "expenses")}
    prompt = f"Kamu asisten bendahara kelas 01SIFE006. Buat analisis singkat format WA (maks 160 kata) dari data JSON ini: {json.dumps(light)}"
    try:
        r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}", json={"contents": [{"parts": [{"text": prompt}]}]}, timeout=20)
        return r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as exc:
        return f"⚠️ Gagal memuat analisis AI: {exc}"


def build_menu_text() -> str:
    return (
        "📚 *BOT KAS KELAS 01SIFE006 (S1–S8)*\n\n"
        "*1. Perintah Semua Anggota:*\n"
        "• `rekap` — Saldo & pemasukan S1–S8\n"
        "• `cek <nama>` — Cek riwayat bayar (cth: `cek franda`)\n"
        "• `tunggakan [bulan]` — Belum lunas (cth: `tunggakan nov`)\n"
        "• `pengeluaran` — Daftar pengeluaran kas\n"
        "• `analisa kas` — Analisis AI Gemini\n"
        "• `excel` — Kirim file Excel `.xlsx` 9 sheet\n"
        "• `id saya` — Cek nomor/LID WA kamu di bot\n\n"
        "*2. Perintah Bendahara (Franda, Airin, Viola, Tatag):*\n"
        "• `<nama> <bulan> <nominal>` — Catat iuran (cth: `franda des 10k`)\n"
        "• `hapus <nama> <bulan>` — Tandai belum bayar\n"
        "• `keluar <barang> <qty> <harga>` — Catat pengeluaran\n"
        "• `hapus keluar terakhir` — Hapus pengeluaran terakhir\n"
        "• `catatan <nama> | <isi>` — Update catatan\n"
        "• `daftar admin` / `tambah admin <nama> <nomor>` / `hapus admin <nomor>`\n\n"
        f"🌐 *Dashboard Web:* {PUBLIC_APP_URL}"
    )


def handle_checklist_message(text: str, actor: str) -> Optional[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines or ("KAS BULAN" not in lines[0].upper() and "✅" not in text):
        return None
    detected_months = []
    for word in re.findall(r"[A-Za-z]+", lines[0]):
        alias = MONTH_ALIASES.get(word.lower())
        if alias and alias not in detected_months:
            detected_months.append(alias)
    if not detected_months:
        return None
    sem_m = re.search(r"\b(S[1-8])\b", lines[0].upper())
    explicit_sem = sem_m.group(1) if sem_m else None
    updated = []
    for ln in lines[1:]:
        if "✅" not in ln:
            continue
        clean = re.sub(r"^\d+[\.\)\-\s]+", "", ln).replace("✅", "").strip()
        nom_m = re.search(r"(\d+(?:[\.,]\d+)?\s*(?:k|rb|ribu)?)\s*$", clean, re.I)
        nominal = 10000
        if nom_m:
            pn = parse_nominal(nom_m.group(1))
            if pn and pn >= 1000:
                nominal, clean = pn, clean[:nom_m.start()].strip()
        student = find_student(clean)
        if student:
            for m in detected_months:
                upsert_iuran(student[0], infer_semester_for_month(m, explicit_sem), m, nominal, actor)
            if student[1] not in updated:
                updated.append(student[1])
    return f"✅ *Checklist Diproses ({', '.join(detected_months)})*\n• Diperbarui: *{len(updated)} mahasiswa*\n• Oleh: {actor}" if updated else None


def handle_kas_kelas_webhook(ev: Dict[str, Any]) -> bool:
    candidates = ev["candidates"]
    fallback_phone = ev["fallback_phone"]
    reply_target = ev["reply_target"]
    text = ev["text"]
    if not text or not reply_target:
        return False

    low = text.lower().strip()
    is_adm, actor = match_admin(candidates)

    def reply_text(msg: str) -> None:
        send_fonnte_text(reply_target, msg, fallback_phone=fallback_phone)

    if low in ("id", "id saya", "cek id", "whoami"):
        reply_text(
            f"🪪 *IDENTITAS WA TERDETEKSI*\n• Member HP: `{ev['member_phone'] or '-'}`\n• Member LID: `{ev['member_lid'] or '-'}`\n• Fallback HP: `{fallback_phone or '-'}`\n• Group ID: `{ev['group_id'] or '-'}`\n• Status Admin: *{'YA (' + actor + ')' if is_adm else 'BUKAN ADMIN'}*"
        )
        return True

    if low in ("menu", "help", "bantuan", "panduan"):
        reply_text(build_menu_text())
        return True

    if low in ("rekap", "saldo", "ringkasan", "kas"):
        s = get_summary_data()
        lines = [
            "📊 *REKAPITULASI KAS KELAS 01SIFE006*",
            f"• Total Masuk: *{format_rp(s['grand_in'])}*",
            f"• Total Keluar: *{format_rp(s['grand_out'])}*",
            f"• Sisa Saldo: *{format_rp(s['grand_balance'])}*\n",
        ]
        for code, period, _ in SEMESTERS_META:
            d = s["semesters"][code]
            if d["kas_masuk"] > 0 or d["pengeluaran"] > 0 or code in ("S1", "S2"):
                lines.append(f"• *{code}* ({period}): Masuk {format_rp(d['kas_masuk'])} | Keluar {format_rp(d['pengeluaran'])}")
        lines.append(f"\n🌐 Web: {PUBLIC_APP_URL}")
        reply_text("\n".join(lines))
        return True

    if low in ("excel", "export", "laporan excel", "download excel"):
        reply_text("⏳ Menyusun file Excel Laporan Kas 01SIFE006 (S1–S8)...")
        xlsx_path = generate_excel_report()
        try:
            send_fonnte_excel(reply_target, xlsx_path, "📊 *Laporan Kas Kelas 01SIFE006 (S1–S8)*", fallback_phone=fallback_phone)
        finally:
            if os.path.exists(xlsx_path):
                os.remove(xlsx_path)
        return True

    if low in ("analisa kas", "analisis kas", "analisa", "analisis"):
        reply_text(analyze_with_gemini(get_summary_data()))
        return True

    if low in ("pengeluaran", "list pengeluaran", "riwayat pengeluaran"):
        s = get_summary_data()
        if not s["expenses"]:
            reply_text("📭 Belum ada catatan pengeluaran.")
            return True
        lines = ["🧾 *DAFTAR PENGELUARAN KAS 01SIFE006*"]
        for i, e in enumerate(s["expenses"][-15:], start=1):
            lines.append(f"{i}. [{e['semester']}] {e['nama_barang']} ({e['jumlah']}x) — *{format_rp(e['total_harga'])}*")
        lines.append(f"\nTotal Pengeluaran: *{format_rp(s['grand_out'])}*")
        reply_text("\n".join(lines))
        return True

    if low.startswith("cek "):
        student = find_student(text[4:].strip())
        if not student:
            reply_text(f"❌ Mahasiswa *{text[4:].strip()}* tidak ditemukan.")
            return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT semester, bulan, nominal FROM kas_kelas_iuran WHERE no_urut = %s ORDER BY semester, id;", (student[0],))
                rows = cur.fetchall()
                cur.execute("SELECT COALESCE(catatan, '') FROM kas_kelas_mahasiswa WHERE no_urut = %s;", (student[0],))
                cat = cur.fetchone()[0]
        finally:
            conn.close()
        detail = ", ".join(f"{r[0]} {r[1]} ({format_rp(r[2])})" for r in rows) if rows else "_Belum ada pembayaran_"
        reply_text(f"👤 *STATUS KAS*\n• *{student[0]}. {student[1]}*\n• Total: *{format_rp(sum(r[2] for r in rows))}*\n• Lunas: {detail}" + (f"\n• Catatan: _{cat}_" if cat else ""))
        return True

    if low.startswith("tunggakan"):
        target_month = next((MONTH_ALIASES[p] for p in low.split()[1:] if p in MONTH_ALIASES), "NOVEMBER")
        sem = infer_semester_for_month(target_month)
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT m.no_urut, m.nama FROM kas_kelas_mahasiswa m LEFT JOIN kas_kelas_iuran i ON i.no_urut = m.no_urut AND i.semester = %s AND i.bulan = %s AND i.nominal > 0 WHERE i.id IS NULL ORDER BY m.no_urut;",
                    (sem, target_month),
                )
                unpaid = cur.fetchall()
        finally:
            conn.close()
        if not unpaid:
            reply_text(f"🎉 Semua 35 mahasiswa sudah lunas untuk *{sem} — {target_month}*!")
            return True
        reply_text(f"📋 *BELUM LUNAS ({sem} — {target_month})* ({len(unpaid)} org):\n" + "\n".join(f"{u[0]}. {u[1]}" for u in unpaid))
        return True

    if not is_adm:
        return False

    if low in ("daftar admin", "list admin", "admin"):
        reply_text("👮 *DAFTAR ADMIN BENDAHARA*\n" + "\n".join(f"• *{lbl}*: `{p}`" for p, lbl in get_all_admins().items()))
        return True

    if low.startswith("tambah admin "):
        toks = text[13:].strip().split()
        raw_p, lbl = (toks[-1], " ".join(toks[:-1])) if len(toks) >= 2 else (toks[0] if toks else "", "Bendahara")
        ok, res = add_admin_number(raw_p, lbl)
        reply_text(f"✅ Admin ditambahkan: *{lbl}* (`{res}`) oleh {actor}" if ok else f"❌ {res}")
        return True

    if low.startswith("hapus admin "):
        ok, res = remove_admin_number(text[12:].strip())
        reply_text(f"🗑️ Admin `{res}` dihapus oleh {actor}." if ok else f"❌ {res}")
        return True

    chk = handle_checklist_message(text, actor)
    if chk:
        reply_text(chk)
        return True

    if low.startswith("catatan ") and "|" in text[8:]:
        m_name, note_txt = [x.strip() for x in text[8:].split("|", 1)]
        st = find_student(m_name)
        if not st:
            reply_text(f"❌ Mahasiswa *{m_name}* tidak ditemukan.")
            return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("UPDATE kas_kelas_mahasiswa SET catatan = %s WHERE no_urut = %s;", (note_txt, st[0]))
            conn.commit()
        finally:
            conn.close()
        reply_text(f"📝 Catatan *{st[1]}* diperbarui: _{note_txt}_")
        return True

    if low in ("hapus keluar terakhir", "hapus pengeluaran terakhir"):
        d = delete_last_pengeluaran()
        reply_text(f"🗑️ Dihapus: *[{d['semester']}] {d['nama_barang']}* ({format_rp(d['total_harga'])})" if d else "⚠️ Tidak ada pengeluaran.")
        return True

    if low.startswith("keluar "):
        body = text[7:].strip()
        if "|" in body:
            p = [x.strip() for x in body.split("|")]
            sem = p[0].upper() if p[0].upper() in SEMESTER_MAP else "S1"
            brg = p[1] if len(p) > 1 else "Keperluan Kelas"
            qty = int(p[2]) if len(p) > 2 and p[2].isdigit() else 1
            hrg = parse_nominal(p[3]) if len(p) > 3 else 0
            ket = p[4] if len(p) > 4 else ""
            if hrg and hrg > 0:
                insert_pengeluaran(sem, brg, qty, hrg, ket, actor)
                reply_text(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {format_rp(hrg)}) = *{format_rp(qty * hrg)}*\n• Oleh: {actor}")
                return True
        toks = body.split()
        if len(toks) >= 2:
            sem = toks.pop(0).upper() if toks[0].upper() in SEMESTER_MAP else "S1"
            hrg = parse_nominal(toks[-1]) if toks else 0
            if hrg and hrg > 0:
                qty, brg = (int(toks[-2]), " ".join(toks[:-2])) if len(toks) >= 3 and toks[-2].isdigit() else (1, " ".join(toks[:-1]))
                if brg:
                    insert_pengeluaran(sem, brg, qty, hrg, "", actor)
                    reply_text(f"💸 *Pengeluaran ({sem})*\n• {brg} ({qty}x @ {format_rp(hrg)}) = *{format_rp(qty * hrg)}*\n• Oleh: {actor}")
                    return True

    if low.startswith("hapus ") or low.startswith("belum "):
        months_found, name_parts, explicit_sem = [], [], None
        for tok in text.split()[1:]:
            if tok.upper() in SEMESTER_MAP:
                explicit_sem = tok.upper()
            elif tok.lower() in MONTH_ALIASES:
                m_std = MONTH_ALIASES[tok.lower()]
                if m_std not in months_found:
                    months_found.append(m_std)
            else:
                name_parts.append(tok)
        st = find_student(" ".join(name_parts))
        if st and months_found:
            for m in months_found:
                upsert_iuran(st[0], infer_semester_for_month(m, explicit_sem), m, 0, actor)
            reply_text(f"🗑️ Iuran *{st[1]}* ({', '.join(months_found)}) diubah jadi *BELUM BAYAR* oleh {actor}.")
            return True

    toks = text.split()
    if len(toks) >= 2:
        explicit_sem, months_found, name_parts, nominal = None, [], [], 10000
        for tok in toks:
            if tok.upper() in SEMESTER_MAP:
                explicit_sem = tok.upper()
            elif tok.lower() in MONTH_ALIASES:
                m_std = MONTH_ALIASES[tok.lower()]
                if m_std not in months_found:
                    months_found.append(m_std)
            else:
                pn = parse_nominal(tok)
                if pn and pn >= 1000 and months_found:
                    nominal = pn
                else:
                    name_parts.append(tok)
        if months_found and name_parts:
            st = find_student(" ".join(name_parts))
            if st:
                for m in months_found:
                    upsert_iuran(st[0], infer_semester_for_month(m, explicit_sem), m, nominal, actor)
                reply_text(f"✅ *Kas Masuk Tercatat*\n• *{st[0]}. {st[1]}*\n• Bulan: *{', '.join(months_found)}*\n• Nominal: *{format_rp(nominal)}*/bln (Total *{format_rp(nominal * len(months_found))}*)\n• Oleh: {actor}")
                return True

    return False


try:
    init_kas_db()
    print("[KAS KELAS] Database siap & tersinkron data Excel 01SIFE006.", flush=True)
except Exception as exc:
    print(f"[KAS KELAS] Init DB warning: {exc}", flush=True)


DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="id"><head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Kas Kelas 01SIFE006 — Dashboard (S1–S8)</title>
<script src="https://cdn.tailwindcss.com"></script>
</head><body class="bg-slate-950 text-slate-100 min-h-screen font-sans">
<div class="max-w-7xl mx-auto px-4 py-6">
  <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-800 pb-5">
    <div>
      <span class="text-xs uppercase tracking-wider px-2.5 py-1 rounded-full bg-indigo-500/20 text-indigo-300 font-semibold">Kelas 01SIFE006 • Angkatan 2026</span>
      <h1 class="text-2xl md:text-3xl font-bold mt-2">Sistem Transparansi Kas Kelas (S1 – S8)</h1>
      <p class="text-slate-400 text-sm">Sinkron otomatis Bot WhatsApp Bendahara, PostgreSQL & Excel</p>
    </div>
    <div class="flex flex-wrap gap-2">
      <a href="/download-excel" class="bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm">📥 Download Excel</a>
      <button onclick="document.getElementById('panel-bendahara').classList.toggle('hidden')" class="bg-indigo-600 hover:bg-indigo-500 text-white font-semibold px-4 py-2.5 rounded-xl text-sm">⚙️ Panel Bendahara & Admin</button>
    </div>
  </div>

  {% if msg %}
  <div class="mt-4 px-4 py-3 rounded-xl border text-sm {{ 'bg-emerald-950/70 border-emerald-700 text-emerald-200' if status == 'ok' else 'bg-rose-950/70 border-rose-700 text-rose-200' }}">{{ msg }}</div>
  {% endif %}

  <div id="panel-bendahara" class="{{ '' if open_panel else 'hidden' }} mt-5 bg-slate-900 border border-indigo-500/40 rounded-2xl p-5 space-y-5">
    <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3 border-b border-slate-800 pb-3">
      <div>
        <h2 class="text-lg font-bold text-indigo-300">Panel Input, Admin WA & Monitor Grup</h2>
        <p class="text-xs text-slate-400">PIN Bendahara: <code class="text-amber-300">{{ pin_hint }}</code> • Jika pesan grup belum dibalas di grup (batas Free Fonnte), balasan otomatis masuk japri pengirim.</p>
      </div>
      <form method="POST" action="/web/reset-excel" class="flex items-center gap-2">
        <input type="password" name="pin" placeholder="PIN" required class="w-20 bg-slate-950 border border-slate-700 rounded-lg px-2 py-1.5 text-xs"/>
        <button type="submit" onclick="return confirm('Sinkron ulang semua data sesuai master Excel?')" class="bg-slate-800 hover:bg-slate-700 text-amber-300 border border-amber-500/30 font-semibold px-3 py-1.5 rounded-lg text-xs">🔄 Sync Master Excel</button>
      </form>
    </div>

    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
      <form method="POST" action="/web/iuran" class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2.5">
        <h3 class="font-semibold text-sky-300 text-sm">1. Catat / Ubah Iuran Mahasiswa</h3>
        <select name="no_urut" required class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs">
          {% for st in summary.students %}<option value="{{ st.no_urut }}">{{ st.no_urut }}. {{ st.nama }}</option>{% endfor %}
        </select>
        <div class="grid grid-cols-2 gap-2">
          <select name="semester" class="bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs">{% for code,_,_ in semesters_meta %}<option value="{{ code }}">{{ code }}</option>{% endfor %}</select>
          <select name="bulan" class="bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs">
            {% for m in ["JULI","AGUSTUS","SEPTEMBER","OKTOBER","NOVEMBER","DESEMBER","JANUARI","FEBRUARI","MARET","APRIL","MEI","JUNI"] %}<option value="{{ m }}" {{ 'selected' if m == 'NOVEMBER' else '' }}>{{ m }}</option>{% endfor %}
          </select>
        </div>
        <div class="grid grid-cols-2 gap-2">
          <input type="number" name="nominal" value="10000" step="1000" placeholder="0 = hapus" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
          <input type="password" name="pin" placeholder="PIN" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        </div>
        <input type="text" name="catatan" placeholder="Catatan opsional" class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        <button type="submit" class="w-full bg-sky-600 hover:bg-sky-500 text-white font-semibold py-2 rounded-lg text-xs">Simpan Iuran</button>
      </form>

      <form method="POST" action="/web/pengeluaran" class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2.5">
        <h3 class="font-semibold text-amber-300 text-sm">2. Catat Pengeluaran Kas</h3>
        <div class="grid grid-cols-3 gap-2">
          <select name="semester" class="bg-slate-900 border border-slate-700 rounded-lg px-2 py-2 text-xs">{% for code,_,_ in semesters_meta %}<option value="{{ code }}">{{ code }}</option>{% endfor %}</select>
          <input type="text" name="nama_barang" placeholder="Nama barang / keperluan" required class="col-span-2 bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        </div>
        <div class="grid grid-cols-2 gap-2">
          <input type="number" name="jumlah" value="1" min="1" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
          <input type="number" name="harga_satuan" placeholder="Harga satuan (Rp)" min="1" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        </div>
        <div class="grid grid-cols-2 gap-2">
          <input type="text" name="keterangan" placeholder="Keterangan" class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
          <input type="password" name="pin" placeholder="PIN" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        </div>
        <button type="submit" class="w-full bg-amber-600 hover:bg-amber-500 text-white font-semibold py-2 rounded-lg text-xs">Tambah Pengeluaran</button>
      </form>

      <div class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2.5">
        <h3 class="font-semibold text-emerald-300 text-sm">3. Admin Bendahara WA (Nomor / LID)</h3>
        <form method="POST" action="/web/admin/add" class="space-y-2">
          <div class="grid grid-cols-2 gap-2">
            <input type="text" name="label" placeholder="Nama (cth: Tatag)" required class="bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-2 text-xs"/>
            <input type="text" name="phone" placeholder="0812xxx / LID" required class="bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-2 text-xs"/>
          </div>
          <div class="flex gap-2">
            <input type="password" name="pin" placeholder="PIN" required class="w-1/2 bg-slate-900 border border-slate-700 rounded-lg px-2.5 py-2 text-xs"/>
            <button type="submit" class="w-1/2 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold py-2 rounded-lg text-xs">+ Tambah Admin</button>
          </div>
        </form>
        <div class="max-h-36 overflow-y-auto divide-y divide-slate-800 border-t border-slate-800 pt-1 text-xs">
          {% for adm in summary.admins %}
          <div class="py-1 flex items-center justify-between gap-2">
            <span class="truncate"><b>{{ adm.label }}</b> <span class="text-slate-400">({{ adm.phone }})</span></span>
            {% if adm.protected %}<span class="text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-slate-400">Utama</span>{% else %}
            <form method="POST" action="/web/admin/delete" class="flex items-center gap-1">
              <input type="hidden" name="phone" value="{{ adm.phone }}"/><input type="password" name="pin" placeholder="PIN" required class="w-12 bg-slate-900 border border-slate-700 rounded px-1 py-0.5 text-[10px]"/>
              <button type="submit" class="text-rose-400 font-semibold">Hapus</button>
            </form>{% endif %}
          </div>
          {% endfor %}
        </div>
      </div>
    </div>

    <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 pt-2 border-t border-slate-800">
      <div class="bg-slate-950/60 border border-slate-800 rounded-xl p-4">
        <h3 class="font-semibold text-purple-300 text-sm mb-2">4. Log Webhook Masuk (Deteksi Nomor/LID Grup)</h3>
        <div class="max-h-40 overflow-y-auto space-y-1.5 text-xs">
          {% for wh in summary.webhooks %}
          <div class="p-2 rounded bg-slate-900/90 border border-slate-800 flex items-center justify-between gap-2">
            <div class="truncate">
              <span class="text-slate-400">[{{ wh.time }}]</span>
              <span class="font-semibold {{ 'text-emerald-400' if wh.is_admin else 'text-amber-300' }}">{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}</span>
              <span class="text-slate-300">→ "{{ wh.text[:35] }}"</span>
              <div class="text-[10px] text-slate-500">HP: {{ wh.member_phone or '-' }} | LID: {{ wh.member_lid or '-' }} | Fallback: {{ wh.fallback_phone or '-' }} | Grup: {{ 'Ya' if wh.is_group else 'Japri' }}</div>
            </div>
            {% if not wh.is_admin and (wh.fallback_phone or wh.member_phone or wh.member_lid) %}
            <form method="POST" action="/web/admin/add" class="flex items-center gap-1 shrink-0">
              <input type="hidden" name="phone" value="{{ wh.fallback_phone or wh.member_phone or wh.member_lid }}"/>
              <input type="hidden" name="label" value="Admin Grup"/>
              <input type="password" name="pin" placeholder="PIN" required class="w-12 bg-slate-950 border border-slate-700 rounded px-1 py-0.5 text-[10px]"/>
              <button type="submit" class="bg-emerald-600 text-white px-2 py-1 rounded text-[10px]">+ Admin</button>
            </form>
            {% endif %}
          </div>
          {% else %}<p class="text-slate-500">Belum ada pesan masuk sejak server aktif. Kirim pesan di grup WA lalu refresh.</p>{% endfor %}
        </div>
      </div>

      <form method="POST" action="/web/test-wa" class="bg-slate-950/60 border border-slate-800 rounded-xl p-4 space-y-2.5">
        <h3 class="font-semibold text-cyan-300 text-sm">5. Tes Kirim Pesan WA (Cek Koneksi Fonnte)</h3>
        <div class="grid grid-cols-2 gap-2">
          <input type="text" name="target" placeholder="6285797350344 / ID Grup" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
          <input type="password" name="pin" placeholder="PIN" required class="bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        </div>
        <input type="text" name="message" value="Halo! Ini tes koneksi Bot Kas Kelas 01SIFE006." required class="w-full bg-slate-900 border border-slate-700 rounded-lg px-3 py-2 text-xs"/>
        <button type="submit" class="w-full bg-cyan-600 hover:bg-cyan-500 text-white font-semibold py-2 rounded-lg text-xs">Kirim Tes WA Sekarang</button>
      </form>
    </div>
  </div>

  <div class="grid grid-cols-1 md:grid-cols-3 gap-4 mt-6">
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-sm">Total Kas Masuk (S1–S8)</p><p class="text-2xl font-bold text-sky-400 mt-1">Rp {{ "{:,}".format(summary.grand_in).replace(",", ".") }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-sm">Total Pengeluaran (S1–S8)</p><p class="text-2xl font-bold text-amber-400 mt-1">Rp {{ "{:,}".format(summary.grand_out).replace(",", ".") }}</p></div>
    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5"><p class="text-slate-400 text-sm">Sisa Saldo Kas Saat Ini</p><p class="text-2xl font-bold text-emerald-400 mt-1">Rp {{ "{:,}".format(summary.grand_balance).replace(",", ".") }}</p></div>
  </div>

  <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 mt-6 overflow-x-auto">
    <h2 class="text-lg font-semibold mb-3">Rekapitulasi Per Semester (S1 – S8)</h2>
    <table class="w-full text-sm text-left">
      <thead class="text-xs uppercase bg-slate-800/70 text-slate-300">
        <tr><th class="px-4 py-2.5">Semester</th><th class="px-4 py-2.5">Periode</th><th class="px-4 py-2.5 text-right">Kas Masuk</th><th class="px-4 py-2.5 text-right">Pengeluaran</th><th class="px-4 py-2.5 text-right">Selisih</th></tr>
      </thead>
      <tbody class="divide-y divide-slate-800">
        {% for code, period, _ in semesters_meta %}{% set s = summary.semesters[code] %}
        <tr class="hover:bg-slate-800/40"><td class="px-4 py-2.5 font-bold text-indigo-300">{{ code }}</td><td class="px-4 py-2.5 text-slate-300">{{ period }}</td><td class="px-4 py-2.5 text-right text-sky-300">Rp {{ "{:,}".format(s.kas_masuk).replace(",", ".") }}</td><td class="px-4 py-2.5 text-right text-amber-300">Rp {{ "{:,}".format(s.pengeluaran).replace(",", ".") }}</td><td class="px-4 py-2.5 text-right font-semibold text-emerald-300">Rp {{ "{:,}".format(s.selisih).replace(",", ".") }}</td></tr>
        {% endfor %}
      </tbody>
    </table>
  </div>

  <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 mt-6 overflow-x-auto">
    <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 mb-4">
      <h2 class="text-lg font-semibold">Status Iuran 35 Mahasiswa (S1 – S8)</h2>
      <div class="flex flex-wrap items-center gap-2">
        <input type="text" id="search-student" onkeyup="filterStudents()" placeholder="🔍 Cari nama..." class="bg-slate-950 border border-slate-700 rounded-lg px-3 py-1.5 text-xs"/>
        <div class="flex flex-wrap gap-1">{% for code,_,_ in semesters_meta %}<button onclick="showSem('{{ code }}')" id="btn-{{ code }}" class="sem-btn px-3 py-1.5 rounded-lg text-xs font-semibold {{ 'bg-indigo-600 text-white' if code == 'S1' else 'bg-slate-800 text-slate-300' }}">{{ code }}</button>{% endfor %}</div>
      </div>
    </div>
    {% for code, period, months in semesters_meta %}
    <div id="tab-{{ code }}" class="sem-tab {{ '' if code == 'S1' else 'hidden' }}">
      <p class="text-xs text-slate-400 mb-2">Periode: <b class="text-slate-200">{{ code }} ({{ period }})</b></p>
      <table class="w-full text-xs text-left">
        <thead class="uppercase bg-slate-800/70 text-slate-300">
          <tr><th class="px-3 py-2">No</th><th class="px-3 py-2">Nama Mahasiswa/i</th>{% for m in months %}<th class="px-3 py-2 text-right">{{ m[:3] }}</th>{% endfor %}<th class="px-3 py-2 text-right">Total</th><th class="px-3 py-2">Catatan</th></tr>
        </thead>
        <tbody class="divide-y divide-slate-800">
          {% for row in summary.semester_tables[code] %}
          <tr class="student-row hover:bg-slate-800/40" data-name="{{ row.nama.lower() }}">
            <td class="px-3 py-2 text-slate-400">{{ row.no_urut }}</td>
            <td class="px-3 py-2 font-medium">{{ row.nama }}</td>
            {% for val in row.months %}<td class="px-3 py-2 text-right {{ 'text-emerald-400 font-semibold' if val > 0 else 'text-slate-500' }}">{{ "{:,}".format(val).replace(",", ".") if val > 0 else "-" }}</td>{% endfor %}
            <td class="px-3 py-2 text-right font-bold text-sky-300">Rp {{ "{:,}".format(row.total).replace(",", ".") }}</td>
            <td class="px-3 py-2 text-slate-400">{{ row.catatan }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% endfor %}
  </div>

  <div class="grid grid-cols-1 lg:grid-cols-3 gap-6 mt-6">
    <div class="lg:col-span-2 bg-slate-900 border border-slate-800 rounded-2xl p-5 overflow-x-auto">
      <h2 class="text-lg font-semibold mb-3">Rincian Pengeluaran Kas</h2>
      <table class="w-full text-xs text-left">
        <thead class="uppercase bg-slate-800/70 text-slate-300">
          <tr><th class="px-3 py-2">No</th><th class="px-3 py-2">Sem</th><th class="px-3 py-2">Keperluan</th><th class="px-3 py-2 text-center">Qty</th><th class="px-3 py-2 text-right">Total</th><th class="px-3 py-2 text-right">Aksi</th></tr>
        </thead>
        <tbody class="divide-y divide-slate-800">
          {% for e in summary.expenses %}
          <tr class="hover:bg-slate-800/40">
            <td class="px-3 py-2 text-slate-400">{{ loop.index }}</td>
            <td class="px-3 py-2 font-semibold text-indigo-300">{{ e.semester }}</td>
            <td class="px-3 py-2">{{ e.nama_barang }} <span class="text-slate-500">({{ e.tanggal }})</span></td>
            <td class="px-3 py-2 text-center">{{ e.jumlah }}</td>
            <td class="px-3 py-2 text-right font-semibold text-amber-300">Rp {{ "{:,}".format(e.total_harga).replace(",", ".") }}</td>
            <td class="px-3 py-2 text-right">
              <form method="POST" action="/web/pengeluaran/delete" class="inline-flex items-center gap-1">
                <input type="hidden" name="exp_id" value="{{ e.id }}"/><input type="password" name="pin" placeholder="PIN" required class="w-12 bg-slate-950 border border-slate-700 rounded px-1 py-0.5 text-[10px]"/>
                <button type="submit" class="text-rose-400 hover:text-rose-300 font-semibold">Hapus</button>
              </form>
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
      <h2 class="text-lg font-semibold mb-3">Aktivitas Iuran Terbaru</h2>
      <div class="space-y-2 text-xs">
        {% for lg in summary.recent_logs %}
        <div class="p-2.5 rounded-lg bg-slate-950/60 border border-slate-800">
          <div class="font-semibold text-slate-200">{{ lg.nama }}</div>
          <div class="text-slate-400">{{ lg.semester }} {{ lg.bulan }} • <span class="text-emerald-400 font-semibold">Rp {{ "{:,}".format(lg.nominal).replace(",", ".") }}</span></div>
          <div class="text-[10px] text-slate-500 mt-0.5">Oleh {{ lg.actor }} • {{ lg.waktu }}</div>
        </div>
        {% endfor %}
      </div>
    </div>
  </div>
</div>
<script>
function showSem(code){
  document.querySelectorAll('.sem-tab').forEach(el=>el.classList.add('hidden'));
  document.getElementById('tab-'+code).classList.remove('hidden');
  document.querySelectorAll('.sem-btn').forEach(b=>{b.classList.remove('bg-indigo-600','text-white');b.classList.add('bg-slate-800','text-slate-300');});
  const a=document.getElementById('btn-'+code);a.classList.remove('bg-slate-800','text-slate-300');a.classList.add('bg-indigo-600','text-white');
}
function filterStudents(){
  const q=document.getElementById('search-student').value.toLowerCase().trim();
  document.querySelectorAll('.student-row').forEach(r=>{r.style.display=(r.getAttribute('data-name')||'').includes(q)?'':'none';});
}
</script></body></html>"""


@app.route("/", methods=["GET"])
def index():
    return render_template_string(
        DASHBOARD_HTML,
        summary=get_summary_data(),
        semesters_meta=SEMESTERS_META,
        msg=request.args.get("msg", ""),
        status=request.args.get("status", "ok"),
        open_panel=request.args.get("panel", "") == "1",
        pin_hint="0106" if ADMIN_WEB_PIN == "0106" else "Sesuai ENV",
    )


@app.route("/web/iuran", methods=["POST"])
def web_update_iuran():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    no_urut = int(request.form.get("no_urut", "0"))
    semester = request.form.get("semester", "S1").upper()
    bulan = request.form.get("bulan", "NOVEMBER").upper()
    nominal = int(request.form.get("nominal", "0"))
    catatan = request.form.get("catatan", "")
    if no_urut > 0 and semester in SEMESTER_MAP:
        upsert_iuran(no_urut, semester, bulan, nominal, "Web Bendahara", catatan if catatan.strip() else None)
    return redirect(url_for("index", msg="Data iuran mahasiswa berhasil disimpan.", status="ok", panel="1"))


@app.route("/web/pengeluaran", methods=["POST"])
def web_add_pengeluaran():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    sem = request.form.get("semester", "S1").upper()
    brg = request.form.get("nama_barang", "").strip()
    qty = max(1, int(request.form.get("jumlah", "1")))
    hrg = max(0, int(request.form.get("harga_satuan", "0")))
    ket = request.form.get("keterangan", "").strip()
    if brg and hrg > 0:
        insert_pengeluaran(sem, brg, qty, hrg, ket, "Web Bendahara")
    return redirect(url_for("index", msg="Pengeluaran kas berhasil ditambahkan.", status="ok", panel="1"))


@app.route("/web/pengeluaran/delete", methods=["POST"])
def web_delete_pengeluaran():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err"))
    exp_id = int(request.form.get("exp_id", "0"))
    ok = delete_pengeluaran_by_id(exp_id)
    return redirect(url_for("index", msg="Item pengeluaran dihapus." if ok else "Item tidak ditemukan.", status="ok" if ok else "err"))


@app.route("/web/admin/add", methods=["POST"])
def web_add_admin():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    ok, res = add_admin_number(request.form.get("phone", ""), request.form.get("label", "Bendahara"))
    return redirect(url_for("index", msg=f"Admin ditambahkan ({res})." if ok else res, status="ok" if ok else "err", panel="1"))


@app.route("/web/admin/delete", methods=["POST"])
def web_delete_admin():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    ok, res = remove_admin_number(request.form.get("phone", ""))
    return redirect(url_for("index", msg=f"Admin {res} dihapus." if ok else res, status="ok" if ok else "err", panel="1"))


@app.route("/web/reset-excel", methods=["POST"])
def web_reset_excel():
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    init_kas_db(force_seed=True)
    return redirect(url_for("index", msg="Seluruh data berhasil disinkronkan ulang sesuai master Excel 01SIFE006.", status="ok", panel="1"))


@app.route("/web/test-wa", methods=["GET", "POST"])
def web_test_wa():
    if request.method == "GET":
        return redirect(url_for("index", panel="1"))
    if request.form.get("pin", "").strip() != ADMIN_WEB_PIN:
        return redirect(url_for("index", msg="PIN Bendahara salah!", status="err", panel="1"))
    res = send_fonnte_text(request.form.get("target", "").strip(), request.form.get("message", "").strip())
    return redirect(url_for("index", msg=f"Hasil tes kirim WA: {res}", status="ok", panel="1"))


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "Kas Kelas 01SIFE006", "timestamp": datetime.now(WIB).isoformat()}), 200


@app.route("/api/summary", methods=["GET"])
def api_summary():
    return jsonify(get_summary_data()), 200


@app.route("/download-excel", methods=["GET"])
def download_excel():
    xlsx_path = generate_excel_report()
    return send_file(xlsx_path, as_attachment=True, download_name=f"Laporan_Keuangan_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx")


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
            raw = request.get_data(as_text=True) or ""
            try:
                parsed = json.loads(raw) if raw.strip() else {}
                payload = parsed if isinstance(parsed, dict) else {}
            except Exception:
                payload = {}

    print(f"[DIRECT WEBHOOK] keys={list(payload.keys())} payload={str(payload)[:260]}", flush=True)

    raw_sender = str(payload.get("sender") or "").strip()
    is_group = bool(payload.get("isgroup") or ("@g.us" in raw_sender))
    member_phone = normalize_phone(payload.get("member") or payload.get("pengirim") or ("" if is_group else raw_sender))
    member_lid = normalize_phone(payload.get("memberlid"))
    sender_lid = normalize_phone(payload.get("senderlid")) if not is_group else ""
    candidates = [c for c in dict.fromkeys([member_phone, member_lid, sender_lid]) if c]
    valid_hp = [c for c in candidates if c.startswith("62") and 10 <= len(c) <= 14]
    fallback_phone = valid_hp[0] if valid_hp else ""
    message_text = str(payload.get("message") or payload.get("pesan") or payload.get("text") or "").strip()

    is_adm, _ = match_admin(candidates)
    if message_text:
        RECENT_WEBHOOKS.appendleft({
            "time": datetime.now(WIB).strftime("%H:%M:%S"),
            "is_group": is_group,
            "group_id": raw_sender if is_group else "",
            "member_phone": member_phone,
            "member_lid": member_lid,
            "fallback_phone": fallback_phone,
            "text": message_text,
            "is_admin": is_adm,
        })

    ev = {
        "candidates": candidates,
        "member_phone": member_phone,
        "member_lid": member_lid,
        "fallback_phone": fallback_phone,
        "reply_target": raw_sender,
        "is_group": is_group,
        "group_id": raw_sender if is_group else "",
        "text": message_text,
    }
    return jsonify({"status": "ok", "handled": handle_kas_kelas_webhook(ev)}), 200


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))
