import json
import os
import re
import tempfile
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, Optional, Tuple

import openpyxl
import psycopg2
import requests
from flask import Flask, jsonify, render_template_string, request, send_file
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
WIB = timezone(timedelta(hours=7))

FONNTE_TOKEN = os.environ.get("FONNTE_TOKEN", "").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
PUBLIC_APP_URL = os.environ.get("PUBLIC_APP_URL", "https://kas-kelas-sife006.onrender.com").rstrip("/")

ADMIN_NUMBERS = {
    "6285707350344",  # Franda
    "6285797350344",  # Franda (LID/alias Fonnte)
    "6281399685194",  # Airin
    "6289503008446",  # Viola
    "6285117130048",  # Bot WA Kas Kelas (085117130048)
}

for raw_num in os.environ.get("EXTRA_ADMIN_NUMBERS", "").split(","):
    clean_num = re.sub(r"\D", "", raw_num)
    if clean_num:
        if clean_num.startswith("0"):
            clean_num = "62" + clean_num[1:]
        ADMIN_NUMBERS.add(clean_num)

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
    (1, "AGIL ROSADI", ""),
    (2, "AHMAD RAFIDIN ALTAF", ""),
    (3, "AIRIN AULIA RACHMAN", ""),
    (4, "ARIF JAKSANA TELAUMBANUA", ""),
    (5, "DAFFA RIJA MULYANA", ""),
    (6, "FEYHAN ALEA AKBAR ZULFIKAR", ""),
    (7, "FITRI AMELIA", ""),
    (8, "FRANDA TEUNGKU MANDELLA", ""),
    (9, "GHATAN ARYA WINDANA", ""),
    (10, "JAELANI", ""),
    (11, "KEYSIA VRISILIA SIBURIAN", ""),
    (12, "M. RAYHAN REVOLI INDRATA", ""),
    (13, "MAURIC PAHLAN MAULANA", ""),
    (14, "MIKAIL AHZAMI PUTRA SYAHRUDIN", ""),
    (15, "MOHAMAD ILYAS ISKANDAR", ""),
    (16, "MUHAMMAD FAREL ARDIANTO", ""),
    (17, "MUHAMMAD REVALL DANIEL AKBAR", ""),
    (18, "MUHAMMAD RISQI MUCHTAR", ""),
    (19, "MUHAMMAD RUNFAI MAULANA", ""),
    (20, "MUTIARA DWI NURAZIZAH", ""),
    (21, "NABILA MALA HAPSARI", ""),
    (22, "NADIA CHARISMA LUTFI", ""),
    (23, "NADIA SALSABILA", ""),
    (24, "PANDYA NUGRAHA PRATAMA", ""),
    (25, "PARAS NURRFELIZIA", ""),
    (26, "RAINELDIS MOA", ""),
    (27, "RASYIFA ALFANDIO ARROSYID", ""),
    (28, "RENDI SAFTIAWAN", ""),
    (29, "RIZKI ARYA RACHMAN", ""),
    (30, "SAID SAEFUDIN", ""),
    (31, "TATAG WAHYUDI SHUTARTO", ""),
    (32, "VIOLA NUR KHOLIDAH", ""),
    (33, "WAFA IHDY FAUZAN", ""),
    (34, "YERIKHO CAESAR", ""),
    (35, "YUDHA APRIANSAH", ""),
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
        raise RuntimeError("DATABASE_URL belum diatur di environment.")
    url = DATABASE_URL
    if url.startswith("postgres://"):
        url = url.replace("postgres://", "postgresql://", 1)
    return psycopg2.connect(url)


def normalize_phone(raw: Any) -> str:
    digits = re.sub(r"\D", "", str(raw or ""))
    if not digits:
        return ""
    if digits.startswith("0"):
        digits = "62" + digits[1:]
    return digits


def is_admin(phone: str) -> bool:
    return normalize_phone(phone) in ADMIN_NUMBERS


def get_actor_label(phone: str) -> str:
    p = normalize_phone(phone)
    mapping = {
        "6285707350344": "Franda",
        "6285797350344": "Franda",
        "6281399685194": "Airin",
        "6289503008446": "Viola",
        "6285117130048": "Bot Kas Kelas",
    }
    return mapping.get(p, p)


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


def init_kas_db() -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name = 'kas_kelas_mahasiswa';
                """
            )
            existing_cols = {r[0] for r in cur.fetchall()}
            if existing_cols and "nama" not in existing_cols:
                cur.execute("DROP TABLE IF EXISTS kas_kelas_iuran CASCADE;")
                cur.execute("DROP TABLE IF EXISTS kas_kelas_pengeluaran CASCADE;")
                cur.execute("DROP TABLE IF EXISTS kas_kelas_mahasiswa CASCADE;")

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS kas_kelas_mahasiswa (
                    no_urut INTEGER PRIMARY KEY,
                    nama TEXT NOT NULL,
                    catatan TEXT DEFAULT ''
                );
                """
            )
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

            # Sinkronkan daftar 35 mahasiswa sesuai file Excel resmi 01SIFE006
            for no_urut, nama, catatan in STUDENTS_SEED:
                cur.execute(
                    """
                    INSERT INTO kas_kelas_mahasiswa (no_urut, nama, catatan)
                    VALUES (%s, %s, %s)
                    ON CONFLICT (no_urut) DO UPDATE SET nama = EXCLUDED.nama;
                    """,
                    (no_urut, nama, catatan),
                )

            # Isi data kas masuk awal dari Excel jika tabel iuran masih kosong
            cur.execute("SELECT COUNT(*) FROM kas_kelas_iuran;")
            if cur.fetchone()[0] == 0:
                for no_urut, sem, bulan, nominal in INITIAL_IURAN:
                    cur.execute(
                        """
                        INSERT INTO kas_kelas_iuran (no_urut, semester, bulan, nominal, updated_by)
                        VALUES (%s, %s, %s, %s, 'Import Excel')
                        ON CONFLICT (no_urut, semester, bulan) DO NOTHING;
                        """,
                        (no_urut, sem, bulan, nominal),
                    )

            # Isi data pengeluaran awal dari Excel jika tabel pengeluaran masih kosong
            cur.execute("SELECT COUNT(*) FROM kas_kelas_pengeluaran;")
            if cur.fetchone()[0] == 0:
                for sem, tgl, brg, qty, hrg, tot, ket in INITIAL_EXPENSES:
                    cur.execute(
                        """
                        INSERT INTO kas_kelas_pengeluaran
                        (semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, keterangan, created_by)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, 'Import Excel');
                        """,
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
            for r in rows:
                if r[1] == q:
                    return r
            for r in rows:
                if q in r[1].split():
                    return r
            for r in rows:
                if q in r[1]:
                    return r
            return None
    finally:
        conn.close()


def infer_semester_for_month(bulan: str, explicit_sem: Optional[str] = None) -> str:
    if explicit_sem and explicit_sem.upper() in SEMESTER_MAP:
        return explicit_sem.upper()
    b = bulan.upper()
    if b in ("JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"):
        return "S1"
    return "S2"


def upsert_iuran(no_urut: int, semester: str, bulan: str, nominal: int, actor: str) -> None:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if nominal <= 0:
                cur.execute(
                    """
                    DELETE FROM kas_kelas_iuran
                    WHERE no_urut = %s AND semester = %s AND bulan = %s;
                    """,
                    (no_urut, semester, bulan),
                )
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
        conn.commit()
    finally:
        conn.close()


def insert_pengeluaran(
    semester: str,
    nama_barang: str,
    jumlah: int,
    harga_satuan: int,
    keterangan: str,
    actor: str,
) -> int:
    total = jumlah * harga_satuan
    today_wib = datetime.now(WIB).date()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO kas_kelas_pengeluaran
                (semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, keterangan, created_by)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id;
                """,
                (semester, today_wib, nama_barang, jumlah, harga_satuan, total, keterangan, actor),
            )
            new_id = cur.fetchone()[0]
        conn.commit()
        return new_id
    finally:
        conn.close()


def delete_last_pengeluaran() -> Optional[Dict[str, Any]]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT id, semester, nama_barang, total_harga
                FROM kas_kelas_pengeluaran
                ORDER BY id DESC
                LIMIT 1;
                """
            )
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

            cur.execute(
                """
                SELECT id, semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, COALESCE(keterangan, '')
                FROM kas_kelas_pengeluaran
                ORDER BY tanggal ASC, id ASC;
                """
            )
            exp_rows = cur.fetchall()

        paid_map = {(r[0], r[1], r[2]): int(r[3]) for r in iuran_rows}
        semesters: Dict[str, Dict[str, Any]] = {}
        semester_tables: Dict[str, list] = {}
        grand_in = 0
        grand_out = 0

        for code, period, months in SEMESTERS_META:
            kas_masuk = sum(r[3] for r in iuran_rows if r[1] == code)
            pengeluaran = sum(r[6] for r in exp_rows if r[1] == code)
            selisih = kas_masuk - pengeluaran
            grand_in += kas_masuk
            grand_out += pengeluaran
            semesters[code] = {
                "period": period,
                "months": months,
                "kas_masuk": int(kas_masuk),
                "pengeluaran": int(pengeluaran),
                "selisih": int(selisih),
            }

            rows_table = []
            for no_urut, nama, catatan in students:
                m_vals = [paid_map.get((no_urut, code, m), 0) for m in months]
                rows_table.append({
                    "no_urut": no_urut,
                    "nama": nama,
                    "months": m_vals,
                    "total": sum(m_vals),
                    "catatan": catatan,
                })
            semester_tables[code] = rows_table

        expenses = [
            {
                "id": r[0],
                "semester": r[1],
                "tanggal": str(r[2]),
                "nama_barang": r[3],
                "jumlah": int(r[4]),
                "harga_satuan": int(r[5]),
                "total_harga": int(r[6]),
                "keterangan": r[7],
            }
            for r in exp_rows
        ]

        return {
            "student_count": len(students),
            "grand_in": int(grand_in),
            "grand_out": int(grand_out),
            "grand_balance": int(grand_in - grand_out),
            "semesters": semesters,
            "semester_tables": semester_tables,
            "expenses": expenses,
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
            cur.execute(
                """
                SELECT semester, tanggal, nama_barang, jumlah, harga_satuan, total_harga, COALESCE(keterangan, '')
                FROM kas_kelas_pengeluaran
                ORDER BY tanggal ASC, id ASC;
                """
            )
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

        headers = ["NO", "NAMA MAHASISWA/I"] + months + ["TOTAL DIBAYAR", "KETERANGAN"]
        ws.append([])
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=3, column=col_idx)
            cell.fill = header_fill
            cell.font = bold_white
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for idx, (no_urut, nama, catatan) in enumerate(students, start=4):
            row_vals = [no_urut, nama]
            for m in months:
                row_vals.append(paid_map.get((no_urut, code, m), 0))
            row_vals.append(f"=SUM(C{idx}:H{idx})")
            row_vals.append(catatan)
            ws.append(row_vals)
            for c_i in range(1, 11):
                cell = ws.cell(row=idx, column=c_i)
                cell.border = border
                if 3 <= c_i <= 9:
                    cell.number_format = "#,##0"

        tot_row = len(students) + 4
        ws.cell(row=tot_row, column=2, value=f"TOTAL KAS {code} ({period})").font = bold_dark
        for c_i in range(3, 10):
            col_ltr = get_column_letter(c_i)
            c = ws.cell(row=tot_row, column=c_i, value=f"=SUM({col_ltr}4:{col_ltr}{tot_row - 1})")
            c.font = bold_dark
            c.fill = total_fill
            c.number_format = "#,##0"
            c.border = border

        widths = [5, 32, 13, 13, 13, 13, 13, 13, 16, 24]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    ws_exp = wb.create_sheet(title="Pengeluaran KAS")
    ws_exp.merge_cells("A1:H1")
    ws_exp["A1"] = "RINCIAN PENGELUARAN & REKAPITULASI KAS KELAS 01SIFE006"
    ws_exp["A1"].font = Font(bold=True, size=13, color="1E3A8A")
    ws_exp["A1"].alignment = Alignment(horizontal="center")

    exp_headers = ["NO", "SEMESTER", "TANGGAL", "NAMA BARANG / KEPERLUAN", "QTY", "HARGA SATUAN", "TOTAL HARGA", "KETERANGAN"]
    ws_exp.append([])
    ws_exp.append(exp_headers)
    for c_i in range(1, 9):
        cell = ws_exp.cell(row=3, column=c_i)
        cell.fill = header_fill
        cell.font = bold_white
        cell.alignment = Alignment(horizontal="center")
        cell.border = border

    for idx, (sem, tgl, brg, qty, hrg, tot, ket) in enumerate(exp_rows, start=4):
        ws_exp.append([idx - 3, sem, str(tgl), brg, qty, hrg, f"=E{idx}*F{idx}", ket])
        for c_i in range(1, 9):
            cell = ws_exp.cell(row=idx, column=c_i)
            cell.border = border
            if c_i in (6, 7):
                cell.number_format = "#,##0"

    last_exp_row = max(4, len(exp_rows) + 3)
    tot_exp_row = last_exp_row + 1
    ws_exp.cell(row=tot_exp_row, column=4, value="TOTAL PENGELUARAN").font = bold_dark
    tot_cell = ws_exp.cell(row=tot_exp_row, column=7, value=f"=SUM(G4:G{last_exp_row})" if exp_rows else 0)
    tot_cell.font = bold_dark
    tot_cell.fill = total_fill
    tot_cell.number_format = "#,##0"

    recap_start = tot_exp_row + 3
    ws_exp.cell(row=recap_start, column=2, value="REKAPITULASI PER SEMESTER").font = bold_dark
    recap_hdr_row = recap_start + 1
    for offset, title in enumerate(["SEMESTER", "KAS MASUK", "PENGELUARAN", "SALDO"], start=2):
        c = ws_exp.cell(row=recap_hdr_row, column=offset, value=title)
        c.fill = sub_fill
        c.font = bold_dark
        c.border = border

    for idx_s, (code, _, _) in enumerate(SEMESTERS_META, start=recap_hdr_row + 1):
        ws_exp.cell(row=idx_s, column=2, value=code).border = border
        c_in = ws_exp.cell(row=idx_s, column=3, value=f"={code}!I{len(students) + 4}")
        c_out = ws_exp.cell(row=idx_s, column=4, value=f'=SUMIF(B4:B{last_exp_row},"{code}",G4:G{last_exp_row})' if exp_rows else 0)
        c_bal = ws_exp.cell(row=idx_s, column=5, value=f"=C{idx_s}-D{idx_s}")
        for c in (c_in, c_out, c_bal):
            c.number_format = "#,##0"
            c.border = border

    chart = BarChart()
    chart.title = "Perbandingan Kas Masuk vs Pengeluaran (S1-S8)"
    chart.y_axis.title = "Rupiah"
    chart.x_axis.title = "Semester"
    data_ref = Reference(ws_exp, min_col=3, min_row=recap_hdr_row, max_col=4, max_row=recap_hdr_row + 8)
    cats_ref = Reference(ws_exp, min_col=2, min_row=recap_hdr_row + 1, max_row=recap_hdr_row + 8)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 18
    chart.height = 10
    ws_exp.add_chart(chart, f"G{recap_start}")

    exp_widths = [5, 11, 13, 32, 8, 15, 16, 24]
    for i, w in enumerate(exp_widths, start=1):
        ws_exp.column_dimensions[get_column_letter(i)].width = w

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    wb.save(tmp.name)
    return tmp.name


def send_fonnte_text(target: str, message: str, fallback_phone: str = "") -> None:
    if not FONNTE_TOKEN or not target:
        print(f"[FONNTE SKIP] token={bool(FONNTE_TOKEN)} target={target}", flush=True)
        return
    try:
        resp = requests.post(
            "https://api.fonnte.com/send",
            headers={"Authorization": FONNTE_TOKEN},
            data={"target": target, "message": message},
            timeout=20,
        )
        print(f"[FONNTE SEND] target={target} status={resp.status_code} body={resp.text[:160]}", flush=True)
        if fallback_phone and fallback_phone != target and ("invalid group id" in resp.text.lower() or '"status":false' in resp.text.lower()):
            resp_fb = requests.post(
                "https://api.fonnte.com/send",
                headers={"Authorization": FONNTE_TOKEN},
                data={"target": fallback_phone, "message": f"_(Balasan perintah grup)_\n{message}"},
                timeout=20,
            )
            print(f"[FONNTE FALLBACK] target={fallback_phone} status={resp_fb.status_code} body={resp_fb.text[:160]}", flush=True)
    except Exception as exc:
        print(f"[FONNTE ERR] {exc}", flush=True)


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
                files={
                    "file": (
                        f"Laporan_Kas_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx",
                        f,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                },
                timeout=30,
            )
        print(f"[FONNTE FILE] target={send_target} status={resp.status_code} body={resp.text[:160]}", flush=True)
        if resp.status_code != 200 or '"status":false' in resp.text.lower():
            send_fonnte_text(send_target, f"{caption}\n📥 Link download langsung:\n{PUBLIC_APP_URL}/download-excel", fallback_phone)
    except Exception as exc:
        print(f"[FONNTE FILE ERR] {exc}", flush=True)
        send_fonnte_text(send_target, f"{caption}\n📥 Link download langsung:\n{PUBLIC_APP_URL}/download-excel", fallback_phone)


def analyze_with_gemini(summary: Dict[str, Any]) -> str:
    if not GEMINI_API_KEY:
        return (
            f"📊 *Ringkasan Kas 01SIFE006*\n"
            f"• Total Masuk: {format_rp(summary['grand_in'])}\n"
            f"• Total Keluar: {format_rp(summary['grand_out'])}\n"
            f"• Sisa Saldo: {format_rp(summary['grand_balance'])}\n"
            f"_(GEMINI_API_KEY belum terpasang untuk analisis AI mendalam)_"
        )
    light_summary = {
        "student_count": summary["student_count"],
        "grand_in": summary["grand_in"],
        "grand_out": summary["grand_out"],
        "grand_balance": summary["grand_balance"],
        "semesters": summary["semesters"],
        "expenses": summary["expenses"],
    }
    prompt = (
        "Kamu adalah asisten bendahara kelas mahasiswa 01SIFE006. "
        "Buat analisis singkat, jelas, dan ramah dalam format WhatsApp (maksimal 180 kata) "
        f"berdasarkan data JSON berikut: {json.dumps(light_summary)}"
    )
    try:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}"
        r = requests.post(
            url,
            json={"contents": [{"parts": [{"text": prompt}]}]},
            timeout=20,
        )
        data = r.json()
        return data["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as exc:
        return f"⚠️ Gagal memuat analisis AI: {exc}"


def build_menu_text() -> str:
    return (
        "📚 *BOT KAS KELAS 01SIFE006 (S1–S8)*\n\n"
        "*1. Perintah Semua Anggota Kelas:*\n"
        "• `rekap` — Ringkasan saldo & pemasukan S1–S8\n"
        "• `cek <nama>` — Cek riwayat bayar mahasiswa (cth: `cek franda`)\n"
        "• `tunggakan` — Daftar yang belum lunas bulan berjalan\n"
        "• `pengeluaran` — Daftar pengeluaran kas kelas\n"
        "• `analisa kas` — Analisis kesehatan kas oleh Gemini AI\n"
        "• `excel` — Kirim file Excel `.xlsx` lengkap 9 sheet\n\n"
        "*2. Perintah Khusus Bendahara (Franda, Airin, Viola):*\n"
        "• `<nama> <bulan> <nominal>` — Catat iuran (cth: `franda desember 10k`, `airin jan feb 10k`)\n"
        "• `hapus <nama> <bulan>` — Batalkan / tandai belum bayar\n"
        "• `keluar <barang> <qty> <harga>` — Catat pengeluaran (cth: `keluar spidol 2 15k`)\n"
        "• `hapus keluar terakhir` — Hapus pengeluaran terakhir\n"
        "• `catatan <nama> | <isi>` — Update catatan mahasiswa\n\n"
        f"🌐 *Dashboard Web:* {PUBLIC_APP_URL}"
    )


def handle_checklist_message(text: str, actor: str) -> Optional[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines:
        return None
    header = lines[0].upper()
    if "KAS BULAN" not in header and "✅" not in text:
        return None

    detected_months = []
    for word in re.findall(r"[A-Za-z]+", header):
        alias = MONTH_ALIASES.get(word.lower())
        if alias and alias not in detected_months:
            detected_months.append(alias)
    if not detected_months:
        return None

    sem_match = re.search(r"\b(S[1-8])\b", header)
    explicit_sem = sem_match.group(1) if sem_match else None

    updated_names = []
    for ln in lines[1:]:
        if "✅" not in ln:
            continue
        clean = re.sub(r"^\d+[\.\)\-\s]+", "", ln).replace("✅", "").strip()
        nom_match = re.search(r"(\d+(?:[\.,]\d+)?\s*(?:k|rb|ribu)?)\s*$", clean, re.I)
        nominal = 10000
        if nom_match:
            parsed_nom = parse_nominal(nom_match.group(1))
            if parsed_nom and parsed_nom >= 1000:
                nominal = parsed_nom
                clean = clean[:nom_match.start()].strip()
        student = find_student(clean)
        if student:
            for m in detected_months:
                sem = infer_semester_for_month(m, explicit_sem)
                upsert_iuran(student[0], sem, m, nominal, actor)
            if student[1] not in updated_names:
                updated_names.append(student[1])

    if not updated_names:
        return None
    return (
        f"✅ *Checklist Kas Diproses ({', '.join(detected_months)})*\n"
        f"• Jumlah mahasiswa diperbarui: *{len(updated_names)} orang*\n"
        f"• Dicatat oleh: {actor}"
    )


def handle_kas_kelas_webhook(payload: Dict[str, Any]) -> bool:
    ev = payload.get("_ev") or {}
    sender_phone = normalize_phone(ev.get("sender_phone") or payload.get("sender"))
    reply_target = str(ev.get("reply_target") or payload.get("sender") or "").strip()
    text = str(ev.get("text") or payload.get("message") or "").strip()

    if not text or not reply_target:
        return False

    low = text.lower().strip()
    actor = get_actor_label(sender_phone)

    def reply_text(msg: str) -> None:
        send_fonnte_text(reply_target, msg, fallback_phone=sender_phone)

    def reply_excel(path: str, cap: str) -> None:
        send_fonnte_excel(reply_target, path, cap, fallback_phone=sender_phone)

    if low in ("menu", "help", "bantuan", "panduan"):
        reply_text(build_menu_text())
        return True

    if low in ("rekap", "saldo", "ringkasan", "kas"):
        s = get_summary_data()
        lines = [
            "📊 *REKAPITULASI KAS KELAS 01SIFE006*",
            f"• Total Kas Masuk: *{format_rp(s['grand_in'])}*",
            f"• Total Pengeluaran: *{format_rp(s['grand_out'])}*",
            f"• Sisa Saldo Kas: *{format_rp(s['grand_balance'])}*\n",
            "*Rincian Per Semester:*",
        ]
        for code, period, _ in SEMESTERS_META:
            d = s["semesters"][code]
            if d["kas_masuk"] > 0 or d["pengeluaran"] > 0 or code in ("S1", "S2"):
                lines.append(
                    f"• *{code}* ({period}): Masuk {format_rp(d['kas_masuk'])} | Keluar {format_rp(d['pengeluaran'])}"
                )
        lines.append(f"\n🌐 Web: {PUBLIC_APP_URL}")
        reply_text("\n".join(lines))
        return True

    if low in ("excel", "export", "laporan excel", "download excel"):
        reply_text("⏳ Sedang menyusun file Excel Laporan Kas 01SIFE006 (S1–S8)...")
        xlsx_path = generate_excel_report()
        try:
            reply_excel(
                xlsx_path,
                "📊 *Laporan Keuangan Kas Kelas 01SIFE006 (S1–S8)*\nLengkap dengan rumus otomatis & grafik rekapitulasi.",
            )
        finally:
            if os.path.exists(xlsx_path):
                os.remove(xlsx_path)
        return True

    if low in ("analisa kas", "analisis kas", "analisa", "analisis"):
        s = get_summary_data()
        reply_text(analyze_with_gemini(s))
        return True

    if low in ("pengeluaran", "list pengeluaran", "riwayat pengeluaran"):
        s = get_summary_data()
        exps = s["expenses"]
        if not exps:
            reply_text("📭 Belum ada catatan pengeluaran kas kelas.")
            return True
        lines = ["🧾 *DAFTAR PENGELUARAN KAS 01SIFE006*"]
        for i, e in enumerate(exps[-15:], start=1):
            lines.append(
                f"{i}. [{e['semester']}] {e['nama_barang']} ({e['jumlah']}x) — *{format_rp(e['total_harga'])}* ({e['tanggal']})"
            )
        lines.append(f"\nTotal Pengeluaran: *{format_rp(s['grand_out'])}*")
        reply_text("\n".join(lines))
        return True

    if low.startswith("cek "):
        target_name = text[4:].strip()
        student = find_student(target_name)
        if not student:
            reply_text(f"❌ Mahasiswa dengan kata kunci *{target_name}* tidak ditemukan.")
            return True
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT semester, bulan, nominal
                    FROM kas_kelas_iuran
                    WHERE no_urut = %s
                    ORDER BY semester, id;
                    """,
                    (student[0],),
                )
                rows = cur.fetchall()
                cur.execute("SELECT COALESCE(catatan, '') FROM kas_kelas_mahasiswa WHERE no_urut = %s;", (student[0],))
                cat = cur.fetchone()[0]
        finally:
            conn.close()

        total_paid = sum(r[2] for r in rows)
        lines = [
            f"👤 *STATUS KAS MAHASISWA*",
            f"• No / Nama: *{student[0]}. {student[1]}*",
            f"• Total Disetor: *{format_rp(total_paid)}*",
        ]
        if rows:
            detail = ", ".join(f"{r[0]} {r[1]} ({format_rp(r[2])})" for r in rows)
            lines.append(f"• Rincian Lunas: {detail}")
        else:
            lines.append("• Rincian Lunas: _Belum ada pembayaran tercatat_")
        if cat:
            lines.append(f"• Catatan: _{cat}_")
        reply_text("\n".join(lines))
        return True

    if low.startswith("tunggakan"):
        parts = low.split()
        target_month = None
        for p in parts[1:]:
            if p in MONTH_ALIASES:
                target_month = MONTH_ALIASES[p]
                break
        if not target_month:
            target_month = "NOVEMBER"
        sem = infer_semester_for_month(target_month)
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT m.no_urut, m.nama
                    FROM kas_kelas_mahasiswa m
                    LEFT JOIN kas_kelas_iuran i
                      ON i.no_urut = m.no_urut AND i.semester = %s AND i.bulan = %s AND i.nominal > 0
                    WHERE i.id IS NULL
                    ORDER BY m.no_urut;
                    """,
                    (sem, target_month),
                )
                unpaid = cur.fetchall()
        finally:
            conn.close()

        if not unpaid:
            reply_text(f"🎉 Semua 35 mahasiswa sudah lunas untuk *{sem} — {target_month}*!")
            return True
        lines = [f"📋 *BELUM LUNAS ({sem} — {target_month})* — {len(unpaid)} Mahasiswa:"]
        for no_u, nm in unpaid:
            lines.append(f"{no_u}. {nm}")
        reply_text("\n".join(lines))
        return True

    if not is_admin(sender_phone):
        return False

    chk_reply = handle_checklist_message(text, actor)
    if chk_reply:
        reply_text(chk_reply)
        return True

    if low.startswith("catatan "):
        body = text[8:].strip()
        if "|" in body:
            m_name, note_txt = [x.strip() for x in body.split("|", 1)]
            student = find_student(m_name)
            if not student:
                reply_text(f"❌ Mahasiswa *{m_name}* tidak ditemukan.")
                return True
            conn = get_conn()
            try:
                with conn.cursor() as cur:
                    cur.execute(
                        "UPDATE kas_kelas_mahasiswa SET catatan = %s WHERE no_urut = %s;",
                        (note_txt, student[0]),
                    )
                conn.commit()
            finally:
                conn.close()
            reply_text(f"📝 Catatan *{student[1]}* diperbarui: _{note_txt}_")
            return True

    if low in ("hapus keluar terakhir", "hapus pengeluaran terakhir"):
        deleted = delete_last_pengeluaran()
        if not deleted:
            reply_text("⚠️ Tidak ada data pengeluaran untuk dihapus.")
            return True
        reply_text(
            f"🗑️ Pengeluaran terakhir dihapus: *[{deleted['semester']}] {deleted['nama_barang']}* ({format_rp(deleted['total_harga'])})"
        )
        return True

    if low.startswith("keluar "):
        body = text[7:].strip()
        if "|" in body:
            parts = [p.strip() for p in body.split("|")]
            sem = parts[0].upper() if parts[0].upper() in SEMESTER_MAP else "S1"
            brg = parts[1] if len(parts) > 1 else "Keperluan Kelas"
            qty = int(parts[2]) if len(parts) > 2 and parts[2].isdigit() else 1
            hrg = parse_nominal(parts[3]) if len(parts) > 3 else 0
            ket = parts[4] if len(parts) > 4 else ""
            if hrg and hrg > 0:
                insert_pengeluaran(sem, brg, qty, hrg, ket, actor)
                reply_text(
                    f"💸 *Pengeluaran Tercatat ({sem})*\n• Item: {brg} ({qty}x @ {format_rp(hrg)})\n• Total: *{format_rp(qty * hrg)}*\n• Oleh: {actor}"
                )
                return True
        tokens = body.split()
        if len(tokens) >= 2:
            sem = "S1"
            if tokens[0].upper() in SEMESTER_MAP:
                sem = tokens[0].upper()
                tokens = tokens[1:]
            hrg = parse_nominal(tokens[-1])
            if hrg and hrg > 0:
                if len(tokens) >= 3 and tokens[-2].isdigit():
                    qty = int(tokens[-2])
                    brg = " ".join(tokens[:-2])
                else:
                    qty = 1
                    brg = " ".join(tokens[:-1])
                if brg:
                    insert_pengeluaran(sem, brg, qty, hrg, "", actor)
                    reply_text(
                        f"💸 *Pengeluaran Tercatat ({sem})*\n• Item: {brg} ({qty}x @ {format_rp(hrg)})\n• Total: *{format_rp(qty * hrg)}*\n• Oleh: {actor}"
                    )
                    return True

    if low.startswith("hapus ") or low.startswith("belum "):
        tokens = text.split()[1:]
        months_found = []
        name_parts = []
        explicit_sem = None
        for tok in tokens:
            if tok.upper() in SEMESTER_MAP:
                explicit_sem = tok.upper()
            elif tok.lower() in MONTH_ALIASES:
                m_std = MONTH_ALIASES[tok.lower()]
                if m_std not in months_found:
                    months_found.append(m_std)
            else:
                name_parts.append(tok)
        student = find_student(" ".join(name_parts))
        if student and months_found:
            for m in months_found:
                sem = infer_semester_for_month(m, explicit_sem)
                upsert_iuran(student[0], sem, m, 0, actor)
            reply_text(
                f"🗑️ Status iuran *{student[1]}* untuk *{', '.join(months_found)}* dikembalikan menjadi *BELUM BAYAR* (oleh {actor})."
            )
            return True

    tokens = text.split()
    if len(tokens) >= 2:
        explicit_sem = None
        months_found = []
        name_parts = []
        nominal = 10000
        for tok in tokens:
            if tok.upper() in SEMESTER_MAP:
                explicit_sem = tok.upper()
            elif tok.lower() in MONTH_ALIASES:
                m_std = MONTH_ALIASES[tok.lower()]
                if m_std not in months_found:
                    months_found.append(m_std)
            else:
                parsed = parse_nominal(tok)
                if parsed and parsed >= 1000 and months_found:
                    nominal = parsed
                else:
                    name_parts.append(tok)

        if months_found and name_parts:
            student = find_student(" ".join(name_parts))
            if student:
                for m in months_found:
                    sem = infer_semester_for_month(m, explicit_sem)
                    upsert_iuran(student[0], sem, m, nominal, actor)
                total_tx = nominal * len(months_found)
                reply_text(
                    f"✅ *Kas Masuk Tercatat*\n"
                    f"• Mahasiswa: *{student[0]}. {student[1]}*\n"
                    f"• Bulan: *{', '.join(months_found)}*\n"
                    f"• Nominal: *{format_rp(nominal)}*/bln (Total *{format_rp(total_tx)}*)\n"
                    f"• Dicatat oleh: {actor}"
                )
                return True

    return False


try:
    init_kas_db()
    print("[KAS KELAS] Database siap & terisi data Excel 01SIFE006.", flush=True)
except Exception as exc:
    print(f"[KAS KELAS] Init DB warning: {exc}", flush=True)


DASHBOARD_HTML = """
<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Kas Kelas 01SIFE006 — Dashboard Keuangan (S1–S8)</title>
  <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-slate-950 text-slate-100 min-h-screen font-sans">
  <div class="max-w-7xl mx-auto px-4 py-8">
    <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-800 pb-6">
      <div>
        <span class="text-xs uppercase tracking-wider px-2.5 py-1 rounded-full bg-indigo-500/20 text-indigo-300 font-semibold">Kelas 01SIFE006 • Angkatan 2026</span>
        <h1 class="text-2xl md:text-3xl font-bold mt-2">Sistem Transparansi Kas Kelas (S1 – S8)</h1>
        <p class="text-slate-400 text-sm mt-1">Tersinkronisasi otomatis dengan Bot WhatsApp Bendahara & Generator Excel</p>
      </div>
      <a href="/download-excel" class="inline-flex items-center justify-center gap-2 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold px-5 py-3 rounded-xl shadow-lg transition">
        <span>📥 Download Laporan Excel (.xlsx)</span>
      </a>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-3 gap-4 mt-6">
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <p class="text-slate-400 text-sm">Total Kas Masuk (S1–S8)</p>
        <p class="text-2xl font-bold text-sky-400 mt-1">Rp {{ "{:,}".format(summary.grand_in).replace(",", ".") }}</p>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <p class="text-slate-400 text-sm">Total Pengeluaran (S1–S8)</p>
        <p class="text-2xl font-bold text-amber-400 mt-1">Rp {{ "{:,}".format(summary.grand_out).replace(",", ".") }}</p>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <p class="text-slate-400 text-sm">Sisa Saldo Kas Saat Ini</p>
        <p class="text-2xl font-bold text-emerald-400 mt-1">Rp {{ "{:,}".format(summary.grand_balance).replace(",", ".") }}</p>
      </div>
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 mt-6 overflow-x-auto">
      <h2 class="text-lg font-semibold mb-4">Rekapitulasi Per Semester (S1 – S8)</h2>
      <table class="w-full text-sm text-left">
        <thead class="text-xs uppercase bg-slate-800/70 text-slate-300">
          <tr>
            <th class="px-4 py-3 rounded-l-lg">Semester</th>
            <th class="px-4 py-3">Periode</th>
            <th class="px-4 py-3 text-right">Kas Masuk</th>
            <th class="px-4 py-3 text-right">Pengeluaran</th>
            <th class="px-4 py-3 text-right rounded-r-lg">Selisih</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-800">
          {% for code, period, _ in semesters_meta %}
          {% set s = summary.semesters[code] %}
          <tr class="hover:bg-slate-800/40">
            <td class="px-4 py-3 font-bold text-indigo-300">{{ code }}</td>
            <td class="px-4 py-3 text-slate-300">{{ period }}</td>
            <td class="px-4 py-3 text-right text-sky-300">Rp {{ "{:,}".format(s.kas_masuk).replace(",", ".") }}</td>
            <td class="px-4 py-3 text-right text-amber-300">Rp {{ "{:,}".format(s.pengeluaran).replace(",", ".") }}</td>
            <td class="px-4 py-3 text-right font-semibold text-emerald-300">Rp {{ "{:,}".format(s.selisih).replace(",", ".") }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 mt-6 overflow-x-auto">
      <div class="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 mb-4">
        <h2 class="text-lg font-semibold">Status Iuran 35 Mahasiswa (S1 – S8)</h2>
        <div class="flex flex-wrap gap-1.5">
          {% for code, period, _ in semesters_meta %}
          <button onclick="showSem('{{ code }}')" id="btn-{{ code }}" class="sem-btn px-3 py-1.5 rounded-lg text-xs font-semibold transition {{ 'bg-indigo-600 text-white' if code == 'S1' else 'bg-slate-800 text-slate-300 hover:bg-slate-700' }}">
            {{ code }}
          </button>
          {% endfor %}
        </div>
      </div>

      {% for code, period, months in semesters_meta %}
      <div id="tab-{{ code }}" class="sem-tab {{ '' if code == 'S1' else 'hidden' }}">
        <p class="text-xs text-slate-400 mb-3">Periode: <span class="text-slate-200 font-semibold">{{ code }} ({{ period }})</span></p>
        <table class="w-full text-xs text-left">
          <thead class="uppercase bg-slate-800/70 text-slate-300">
            <tr>
              <th class="px-3 py-2.5 rounded-l-lg">No</th>
              <th class="px-3 py-2.5">Nama Mahasiswa/i</th>
              {% for m in months %}
              <th class="px-3 py-2.5 text-right">{{ m[:3] }}</th>
              {% endfor %}
              <th class="px-3 py-2.5 text-right">Total</th>
              <th class="px-3 py-2.5 rounded-r-lg">Catatan</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-slate-800">
            {% for row in summary.semester_tables[code] %}
            <tr class="hover:bg-slate-800/40">
              <td class="px-3 py-2 text-slate-400">{{ row.no_urut }}</td>
              <td class="px-3 py-2 font-medium text-slate-100">{{ row.nama }}</td>
              {% for val in row.months %}
              <td class="px-3 py-2 text-right {{ 'text-emerald-400 font-semibold' if val > 0 else 'text-slate-500' }}">
                {{ "{:,}".format(val).replace(",", ".") if val > 0 else "-" }}
              </td>
              {% endfor %}
              <td class="px-3 py-2 text-right font-bold text-sky-300">Rp {{ "{:,}".format(row.total).replace(",", ".") }}</td>
              <td class="px-3 py-2 text-slate-400">{{ row.catatan }}</td>
            </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
      {% endfor %}
    </div>

    <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5 mt-6 overflow-x-auto">
      <h2 class="text-lg font-semibold mb-4">Rincian Pengeluaran Kas</h2>
      <table class="w-full text-sm text-left">
        <thead class="text-xs uppercase bg-slate-800/70 text-slate-300">
          <tr>
            <th class="px-4 py-3 rounded-l-lg">No</th>
            <th class="px-4 py-3">Semester</th>
            <th class="px-4 py-3">Tanggal</th>
            <th class="px-4 py-3">Nama Barang / Keperluan</th>
            <th class="px-4 py-3 text-center">Qty</th>
            <th class="px-4 py-3 text-right">Harga Satuan</th>
            <th class="px-4 py-3 text-right rounded-r-lg">Total</th>
          </tr>
        </thead>
        <tbody class="divide-y divide-slate-800">
          {% for e in summary.expenses %}
          <tr class="hover:bg-slate-800/40">
            <td class="px-4 py-2.5 text-slate-400">{{ loop.index }}</td>
            <td class="px-4 py-2.5 font-semibold text-indigo-300">{{ e.semester }}</td>
            <td class="px-4 py-2.5 text-slate-400">{{ e.tanggal }}</td>
            <td class="px-4 py-2.5">{{ e.nama_barang }}</td>
            <td class="px-4 py-2.5 text-center">{{ e.jumlah }}</td>
            <td class="px-4 py-2.5 text-right">Rp {{ "{:,}".format(e.harga_satuan).replace(",", ".") }}</td>
            <td class="px-4 py-2.5 text-right font-semibold text-amber-300">Rp {{ "{:,}".format(e.total_harga).replace(",", ".") }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
  </div>

  <script>
    function showSem(code) {
      document.querySelectorAll('.sem-tab').forEach(el => el.classList.add('hidden'));
      document.getElementById('tab-' + code).classList.remove('hidden');
      document.querySelectorAll('.sem-btn').forEach(btn => {
        btn.classList.remove('bg-indigo-600', 'text-white');
        btn.classList.add('bg-slate-800', 'text-slate-300');
      });
      const activeBtn = document.getElementById('btn-' + code);
      activeBtn.classList.remove('bg-slate-800', 'text-slate-300');
      activeBtn.classList.add('bg-indigo-600', 'text-white');
    }
  </script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def index():
    summary = get_summary_data()
    return render_template_string(
        DASHBOARD_HTML,
        summary=summary,
        semesters_meta=SEMESTERS_META,
    )


@app.route("/health", methods=["GET"])
def health():
    return jsonify({
        "status": "ok",
        "service": "Kas Kelas 01SIFE006",
        "timestamp": datetime.now(WIB).isoformat(),
    }), 200


@app.route("/api/summary", methods=["GET"])
def api_summary():
    return jsonify(get_summary_data()), 200


@app.route("/download-excel", methods=["GET"])
def download_excel():
    xlsx_path = generate_excel_report()
    return send_file(
        xlsx_path,
        as_attachment=True,
        download_name=f"Laporan_Keuangan_01SIFE006_{datetime.now(WIB).strftime('%Y%m%d')}.xlsx",
    )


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

    print(f"[DIRECT WEBHOOK] keys={list(payload.keys())} payload={str(payload)[:250]}", flush=True)

    raw_sender = str(payload.get("sender") or "").strip()
    is_group = bool(payload.get("isgroup") or ("@g.us" in raw_sender))
    sender_phone = str(
        payload.get("memberlid")
        or payload.get("member")
        or ("" if is_group else raw_sender)
    ).strip()
    message_text = str(
        payload.get("message")
        or payload.get("pesan")
        or payload.get("text")
        or ""
    ).strip()

    normalized_payload = dict(payload)
    normalized_payload["_ev"] = {
        "sender_phone": sender_phone,
        "reply_target": raw_sender,
        "is_group": is_group,
        "group_id": raw_sender if is_group else "",
        "text": message_text,
    }

    handled = handle_kas_kelas_webhook(normalized_payload)
    return jsonify({"status": "ok", "handled": handled}), 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port)
