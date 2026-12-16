import json
import os
import re
import sqlite3
from datetime import datetime, timedelta, timezone
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import requests

# ================= KONFIGURASI ENVIRONMENT (AMAN - TANPA HARDCODE SECRET) =================
FONNTE_TOKEN = os.environ.get("FONNTE_TOKEN", "").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash").strip()
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
GRUP_KAS_KELAS = os.environ.get("GRUP_KAS_KELAS", "").strip()
PUBLIC_APP_URL = os.environ.get("PUBLIC_APP_URL", "").strip().rstrip("/")
DEFAULT_KAS_AMOUNT = int(os.environ.get("DEFAULT_KAS_AMOUNT", "10000"))

WIB = timezone(timedelta(hours=7))

# Daftar Nomor Admin Penginput (Bendahara Kelas 01SIFE006):
# Franda (085707350344), Airin (+62 813-9968-5194), Viola (+62 895-0300-8446), Bot (081313012502)
ADMIN_NUMBERS = {
    "6285707350344",  # Franda
    "6281399685194",  # Airin
    "6289503008446",  # Viola
    "6281313012502",  # Bot WA
}
for _raw_num in os.environ.get("EXTRA_ADMIN_NUMBERS", "").split(","):
    _cleaned = re.sub(r"\D", "", _raw_num)
    if _cleaned.startswith("0"):
        _cleaned = "62" + _cleaned[1:]
    if _cleaned:
        ADMIN_NUMBERS.add(_cleaned)

BULAN_LIST = [
    "januari", "februari", "maret", "april", "mei", "juni",
    "juli", "agustus", "september", "oktober", "november", "desember"
]

BULAN_ALIASES = {
    "jan": "januari", "januari": "januari",
    "feb": "februari", "peb": "februari", "februari": "februari",
    "mar": "maret", "maret": "maret",
    "apr": "april", "april": "april",
    "mei": "mei",
    "jun": "juni", "juni": "juni",
    "jul": "juli", "juli": "juli",
    "agu": "agustus", "agt": "agustus", "aug": "agustus", "agustus": "agustus",
    "sep": "september", "sept": "september", "september": "september",
    "okt": "oktober", "oct": "oktober", "oktober": "oktober",
    "nov": "november", "nop": "november", "november": "november",
    "des": "desember", "dec": "desember", "desember": "desember",
}

SEMESTERS_META = [
    ("S1", "Jul – Des 2026", ["Status Kas Juli 2026", "Status Kas Agustus 2026", "Status Kas September 2026", "Status Kas Oktober 2026", "Status Kas November 2026", "Status Kas Desember 2026"]),
    ("S2", "Jan – Jun 2027", ["Status Kas Januari 2027", "Status Kas Februari 2027", "Status Kas Maret 2027", "Status Kas April 2027", "Status Kas Mei 2027", "Status Kas Juni 2027"]),
    ("S3", "Jul – Des 2027", ["Status Kas Juli 2027", "Status Kas Agustus 2027", "Status Kas September 2027", "Status Kas Oktober 2027", "Status Kas November 2027", "Status Kas Desember 2027"]),
    ("S4", "Jan – Jun 2028", ["Status Kas Januari 2028", "Status Kas Februari 2028", "Status Kas Maret 2028", "Status Kas April 2028", "Status Kas Mei 2028", "Status Kas Juni 2028"]),
    ("S5", "Jul – Des 2028", ["Status Kas Juli 2028", "Status Kas Agustus 2028", "Status Kas September 2028", "Status Kas Oktober 2028", "Status Kas November 2028", "Status Kas Desember 2028"]),
    ("S6", "Jan – Jun 2029", ["Status Kas Januari 2029", "Status Kas Februari 2029", "Status Kas Maret 2029", "Status Kas April 2029", "Status Kas Mei 2029", "Status Kas Juni 2029"]),
    ("S7", "Jul – Des 2029", ["Status Kas Juli 2029", "Status Kas Agustus 2029", "Status Kas September 2029", "Status Kas Oktober 2029", "Status Kas November 2029", "Status Kas Desember 2029"]),
    ("S8", "Jan – Jun 2030", ["Status Kas Januari 2030", "Status Kas Februari 2030", "Status Kas Maret 2030", "Status Kas April 2030", "Status Kas Mei 2030", "Status Kas Juni 2030"]),
]

SEED_STUDENTS = [(1, 'AGIL ROSADI', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (2, 'AHMAD RAFIDIN ALTAF', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (3, 'AIRIN AULIA RACHMAN', [None, None, 30000, 10000, 10000, 10000], [None, None, None, None, None, None]), (4, 'ARIF JAKSANA TELAUMBANUA', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (5, 'DAFFA RIJA MULYANA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (6, 'FEYHAN ALEA AKBAR ZULFIKAR', [None, None, 30000, 10000, 10000, 10000], [None, None, None, None, None, None]), (7, 'FITRI AMELIA', [None, None, 30000, 10000, None, None], [None, None, None, None, None, None]), (8, 'FRANDA TEUNGKU MANDELLA', [None, None, 30000, 10000, 10000, 10000], [None, None, None, None, None, None]), (9, 'GHATAN ARYA WINDANA', [None, None, 30000, 'Belum Lunas', 'Belum Lunas', None], [None, None, None, None, None, None]), (10, 'JAELANI', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (11, 'KEYSIA VRISILIA SIBURIAN', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (12, 'M. RAYHAN REVOLI INDRATA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (13, 'MAURIC PAHLAN MAULANA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (14, 'MIKAIL AHZAMI PUTRA SYAHRUDIN', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (15, 'MOHAMAD ILYAS ISKANDAR', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (16, 'MUHAMMAD FAREL ARDIANTO', [None, None, 'Belum Lunas', 'Belum Lunas', 'Belum Lunas', None], [None, None, None, None, None, None]), (17, 'MUHAMMAD REVALL DANIEL AKBAR', [None, None, 'Belum Lunas', 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (18, 'MUHAMMAD RISQI MUCHTAR', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (19, 'MUHAMMAD RUNFAI MAULANA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (20, 'MUTIARA DWI NURAZIZAH', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (21, 'NABILA MALA HAPSARI', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (22, 'NADIA CHARISMA LUTFI', [None, None, 30000, 10000, 10000, 10000], [10000, None, None, None, None, None]), (23, 'NADIA SALSABILA', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (24, 'PANDYA NUGRAHA PRATAMA', [None, None, 30000, 'Belum Lunas', 'Belum Lunas', None], [None, None, None, None, None, None]), (25, 'PARAS NURRFELIZIA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (26, 'RAINELDIS MOA', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (27, 'RASYIFA ALFANDIO ARROSYID', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (28, 'RENDI SAFTIAWAN', [None, None, 30000, 10000, 10000, 10000], [None, None, None, None, None, None]), (29, 'RIZKI ARYA RACHMAN', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (30, 'SAID SAEFUDIN', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (31, 'TATAG WAHYUDI SHUTARTO', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (32, 'VIOLA NUR KHOLIDAH', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None]), (33, 'WAFA IHDY FAUZAN', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (34, 'YERIKHO CAESAR', [None, None, 30000, 10000, 10000, None], [None, None, None, None, None, None]), (35, 'YUDHA APRIANSAH', [None, None, 30000, 10000, 'Belum Lunas', None], [None, None, None, None, None, None])]

SEED_EXPENSES = [('S1', 'Kabel Serat 7 Meter', 2, 70000, None), ('S1', 'Stop Kontak 4 Lubang (Non-Broco)', 1, 35000, None), ('S1', 'Stop Kontak 5 Lubang (Non-Broco)', 1, 35000, None), ('S1', 'Stop Kontak Broco 4 Lubang', 5, 70000, None), ('S1', 'Steker (Non-Broco)', 2, 15000, None), ('S1', 'Steker T', 2, 30000, None), ('S1', 'Steker Broco', 5, 20000, None), ('S1', 'Spidol (1 Dus)', 1, 90000, None), ('S1', 'Isi Spidol', 4, 20000, None), ('S1', 'Penghapus', 1, 13000, None), ('S1', 'Ongkos Jalan', 1, 62000, None)]


# ================= KONEKSI & INISIALISASI DATABASE =================
def get_db_conn():
    db_url = DATABASE_URL
    if db_url:
        import psycopg2
        if db_url.startswith("postgres://"):
            db_url = db_url.replace("postgres://", "postgresql://", 1)
        conn = psycopg2.connect(db_url)
        return conn, "%s"
    conn = sqlite3.connect("kas_kelas_local.db")
    return conn, "?"


def init_kas_db():
    conn, ph = get_db_conn()
    cur = conn.cursor()

    if ph == "%s":
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_mahasiswa (
                no_urut INTEGER PRIMARY KEY,
                nama_mahasiswa VARCHAR(120) NOT NULL,
                keterangan TEXT
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_iuran (
                no_urut INTEGER NOT NULL,
                semester VARCHAR(5) NOT NULL,
                bulan_ke INTEGER NOT NULL,
                status_nilai VARCHAR(30),
                updated_by VARCHAR(60),
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (no_urut, semester, bulan_ke)
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_pengeluaran (
                id SERIAL PRIMARY KEY,
                semester VARCHAR(5) NOT NULL,
                tanggal VARCHAR(20),
                nama_barang VARCHAR(150) NOT NULL,
                jumlah INTEGER NOT NULL,
                harga_satuan INTEGER NOT NULL,
                keterangan TEXT,
                created_by VARCHAR(60)
            );
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_mahasiswa (
                no_urut INTEGER PRIMARY KEY,
                nama_mahasiswa TEXT NOT NULL,
                keterangan TEXT
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_iuran (
                no_urut INTEGER NOT NULL,
                semester TEXT NOT NULL,
                bulan_ke INTEGER NOT NULL,
                status_nilai TEXT,
                updated_by TEXT,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (no_urut, semester, bulan_ke)
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kas_kelas_pengeluaran (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                semester TEXT NOT NULL,
                tanggal TEXT,
                nama_barang TEXT NOT NULL,
                jumlah INTEGER NOT NULL,
                harga_satuan INTEGER NOT NULL,
                keterangan TEXT,
                created_by TEXT
            );
        """)

    cur.execute("SELECT COUNT(*) FROM kas_kelas_mahasiswa;")
    if cur.fetchone()[0] == 0:
        for no, nama, s1_vals, s2_vals in SEED_STUDENTS:
            cur.execute(
                f"INSERT INTO kas_kelas_mahasiswa (no_urut, nama_mahasiswa, keterangan) VALUES ({ph}, {ph}, {ph})",
                (no, nama, None)
            )
            for idx, val in enumerate(s1_vals, start=1):
                if val is not None:
                    cur.execute(
                        f"INSERT INTO kas_kelas_iuran (no_urut, semester, bulan_ke, status_nilai) VALUES ({ph}, {ph}, {ph}, {ph})",
                        (no, "S1", idx, str(val))
                    )
            for idx, val in enumerate(s2_vals, start=1):
                if val is not None:
                    cur.execute(
                        f"INSERT INTO kas_kelas_iuran (no_urut, semester, bulan_ke, status_nilai) VALUES ({ph}, {ph}, {ph}, {ph})",
                        (no, "S2", idx, str(val))
                    )

    cur.execute("SELECT COUNT(*) FROM kas_kelas_pengeluaran;")
    if cur.fetchone()[0] == 0:
        for sem, barang, qty, harga, ket in SEED_EXPENSES:
            cur.execute(
                f"INSERT INTO kas_kelas_pengeluaran (semester, tanggal, nama_barang, jumlah, harga_satuan, keterangan) VALUES ({ph}, {ph}, {ph}, {ph}, {ph}, {ph})",
                (sem, None, barang, qty, harga, ket)
            )

    conn.commit()
    cur.close()
    conn.close()


# ================= HELPER PARSING & OPERASI DATABASE =================
def normalize_phone(num: str) -> str:
    digits = re.sub(r"\D", "", str(num or ""))
    if digits.startswith("0"):
        digits = "62" + digits[1:]
    return digits


def get_actor_label(phone: str) -> str:
    p = normalize_phone(phone)
    mapping = {
        "6285707350344": "Franda",
        "6281399685194": "Airin",
        "6289503008446": "Viola",
        "6281313012502": "Bot",
    }
    return mapping.get(p, p)


def get_current_default_semester() -> str:
    now = datetime.now(WIB)
    sem_num = ((now.year - 2026) * 2 + 1) if now.month >= 7 else ((now.year - 2026) * 2)
    sem_num = max(1, min(8, sem_num))
    return f"S{sem_num}"


def get_sem_and_month_pos(bulan_idx: int, tahun: int):
    """Memetakan (bulan 0..11, tahun) -> (semester 'S1'..'S8', bulan_ke 1..6)."""
    sem_num = ((tahun - 2026) * 2 + 1) if bulan_idx >= 6 else ((tahun - 2026) * 2)
    sem_code = f"S{sem_num}"
    bulan_ke = (bulan_idx - 6 + 1) if bulan_idx >= 6 else (bulan_idx + 1)
    return sem_code, bulan_ke


def resolve_smart_year(bulan_idx: int, explicit_year: int | None = None, explicit_sem: str | None = None) -> int:
    if explicit_sem and re.match(r"^S[1-8]$", explicit_sem.upper()):
        s_num = int(explicit_sem[1])
        return 2026 + (s_num // 2)
    if explicit_year:
        return explicit_year
    return 2026 if bulan_idx >= 6 else 2027


def parse_nominal_token(tok: str) -> int | None:
    t = tok.strip().lower().replace("rp", "").strip()
    m_k = re.match(r"^(\d+(?:[.,]\d+)?)\s*(?:k|rb|ribu)$", t)
    if m_k:
        val = float(m_k.group(1).replace(",", "."))
        return int(round(val * 1000))
    digits = re.sub(r"[.,]", "", t)
    if digits.isdigit():
        val = int(digits)
        if 1000 <= val <= 100_000_000 and not (2026 <= val <= 2035):
            return val
    return None


def find_matching_students(name_query: str) -> list[tuple[int, str]]:
    conn, _ = get_db_conn()
    cur = conn.cursor()
    cur.execute("SELECT no_urut, nama_mahasiswa FROM kas_kelas_mahasiswa ORDER BY no_urut;")
    rows = cur.fetchall()
    cur.close()
    conn.close()

    q = " ".join(name_query.lower().split())
    if not q:
        return []

    exact = [(no, nama) for no, nama in rows if nama.lower() == q]
    if exact:
        return exact

    sub = [(no, nama) for no, nama in rows if q in nama.lower()]
    if sub:
        return sub

    q_tokens = q.split()
    return [
        (no, nama) for no, nama in rows
        if all(any(part.startswith(qt) or qt in part for part in nama.lower().split()) for qt in q_tokens)
    ]


def apply_iuran_updates(no_urut: int, nama_resmi: str, targets: list[tuple[int, int]], nilai: str | None, actor: str = "") -> list[str]:
    conn, ph = get_db_conn()
    cur = conn.cursor()
    updated = []
    actor_name = get_actor_label(actor)

    for bulan_idx, tahun in targets:
        sem_code, bulan_ke = get_sem_and_month_pos(bulan_idx, tahun)
        if sem_code not in {f"S{i}" for i in range(1, 9)}:
            continue

        if nilai is None:
            cur.execute(
                f"DELETE FROM kas_kelas_iuran WHERE no_urut={ph} AND semester={ph} AND bulan_ke={ph}",
                (no_urut, sem_code, bulan_ke)
            )
        elif ph == "%s":
            cur.execute(
                """
                INSERT INTO kas_kelas_iuran (no_urut, semester, bulan_ke, status_nilai, updated_by, updated_at)
                VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (no_urut, semester, bulan_ke)
                DO UPDATE SET status_nilai = EXCLUDED.status_nilai,
                              updated_by = EXCLUDED.updated_by,
                              updated_at = CURRENT_TIMESTAMP;
                """,
                (no_urut, sem_code, bulan_ke, str(nilai), actor_name)
            )
        else:
            cur.execute(
                "INSERT OR REPLACE INTO kas_kelas_iuran (no_urut, semester, bulan_ke, status_nilai, updated_by) VALUES (?, ?, ?, ?, ?)",
                (no_urut, sem_code, bulan_ke, str(nilai), actor_name)
            )

        lbl_val = f"Rp {int(nilai):,}" if (nilai and str(nilai).isdigit()) else (nilai or "Dikosongkan")
        updated.append(f"{nama_resmi} — *{sem_code}* {BULAN_LIST[bulan_idx].title()} {tahun} ({lbl_val})")

    conn.commit()
    cur.close()
    conn.close()
    return updated


def update_student_note(name_query: str, note_text: str) -> str:
    matches = find_matching_students(name_query)
    if not matches:
        return f"⚠️ Mahasiswa '{name_query}' tidak ditemukan."
    if len(matches) > 1:
        opts = ", ".join(m[1] for m in matches)
        return f"⚠️ Nama '{name_query}' cocok dengan beberapa mahasiswa: *{opts}*. Mohon tulis lebih lengkap."

    no_urut, nama_resmi = matches[0]
    clean_note = None if note_text.strip().lower() in ("", "-", "hapus", "kosong") else note_text.strip()
    conn, ph = get_db_conn()
    cur = conn.cursor()
    cur.execute(
        f"UPDATE kas_kelas_mahasiswa SET keterangan = {ph} WHERE no_urut = {ph}",
        (clean_note, no_urut)
    )
    conn.commit()
    cur.close()
    conn.close()
    return f"📝 Keterangan *{nama_resmi}* diperbarui: *{clean_note or '(Dikosongkan)'}*"


# ================= PARSER CEPAT (SHORTHAND & CHECKLIST WA) =================
def parse_natural_payment_line(line: str, actor: str = "") -> tuple[bool, str]:
    raw = line.strip()
    if not raw:
        return False, ""

    if "|" in raw and re.match(r"^(bayar|lunas|belum|hapus|reset)\s+", raw, re.IGNORECASE):
        cmd_word = raw.split()[0].lower()
        rest = raw.partition(" ")[2].strip()
        parts = [p.strip() for p in rest.split("|")]
        if len(parts) >= 3:
            nama_q = parts[0]
            bulan_str = parts[1].lower()
            base_tahun = int(re.sub(r"\D", "", parts[2]) or "2026")
            nom = parse_nominal_token(parts[3]) if len(parts) >= 4 else DEFAULT_KAS_AMOUNT
            tokens = [BULAN_ALIASES[t.strip()] for t in re.split(r"[,/&\-\s]+", bulan_str) if t.strip() in BULAN_ALIASES]
            if not tokens:
                return True, "⚠️ Nama bulan tidak dikenali."
            matches = find_matching_students(nama_q)
            if not matches:
                return True, f"⚠️ Nama '{nama_q}' tidak ditemukan."
            if len(matches) > 1:
                opts = ", ".join(m[1] for m in matches)
                return True, f"⚠️ Nama '{nama_q}' cocok dengan lebih dari 1 mahasiswa: *{opts}*."
            first_idx = BULAN_LIST.index(tokens[0])
            targets = [
                (BULAN_LIST.index(tok), base_tahun + 1 if (first_idx >= 9 and BULAN_LIST.index(tok) <= 2) else base_tahun)
                for tok in tokens
            ]
            val = None if cmd_word in ("hapus", "reset") else ("Belum Lunas" if cmd_word == "belum" else str(nom or DEFAULT_KAS_AMOUNT))
            res = apply_iuran_updates(matches[0][0], matches[0][1], targets, val, actor)
            return True, "✅ *Kas Diperbarui:*\n" + "\n".join(f"• {u}" for u in res)

    text_clean = re.sub(r"[/&]+", " ", raw)
    tokens = text_clean.split()
    if len(tokens) < 2:
        return False, ""

    mode = "pay"
    filtered_tokens = []
    for tok in tokens:
        tl = tok.lower().strip(",")
        if tl in ("bayar", "lunas", "sudah", "paid"):
            mode = "pay"
        elif tl in ("belum", "tunggak", "utang", "hutang"):
            mode = "unpaid"
        elif tl in ("hapus", "reset", "batal", "kosongkan"):
            mode = "clear"
        else:
            filtered_tokens.append(tok)

    explicit_sem = None
    explicit_year = None
    found_months = []
    found_nominal = None
    name_tokens = []

    for tok in filtered_tokens:
        tl = tok.lower().strip(",")
        if re.match(r"^s[1-8]$", tl):
            explicit_sem = tl.upper()
        elif re.match(r"^20(2[6-9]|30)$", tl):
            explicit_year = int(tl)
        elif tl in BULAN_ALIASES:
            found_months.append(BULAN_ALIASES[tl])
        else:
            nom = parse_nominal_token(tl)
            if nom is not None:
                found_nominal = nom
            else:
                name_tokens.append(tok)

    if not found_months or not name_tokens:
        return False, ""

    raw_name_str = " ".join(name_tokens)
    name_candidates = [n.strip() for n in raw_name_str.split(",") if n.strip()]

    targets = []
    first_idx = BULAN_LIST.index(found_months[0])
    base_yr = resolve_smart_year(first_idx, explicit_year, explicit_sem)
    for m_name in found_months:
        m_idx = BULAN_LIST.index(m_name)
        yr = base_yr + 1 if (explicit_year is None and explicit_sem is None and first_idx >= 9 and m_idx <= 2) else base_yr
        targets.append((m_idx, yr))

    if mode == "clear":
        val_to_save = None
    elif mode == "unpaid":
        val_to_save = "Belum Lunas"
    else:
        if found_nominal is None:
            per_month_nom = DEFAULT_KAS_AMOUNT
        elif len(targets) > 1 and found_nominal == len(targets) * DEFAULT_KAS_AMOUNT:
            per_month_nom = DEFAULT_KAS_AMOUNT
        else:
            per_month_nom = found_nominal
        val_to_save = str(per_month_nom)

    all_updates = []
    ambiguous_msgs = []
    for cand in name_candidates:
        matches = find_matching_students(cand)
        if not matches:
            if len(name_candidates) == 1:
                return False, ""
            ambiguous_msgs.append(f"⚠️ Nama *{cand}* tidak ditemukan.")
            continue
        if len(matches) > 1:
            opts = ", ".join(m[1] for m in matches)
            ambiguous_msgs.append(f"⚠️ Nama *{cand}* cocok dengan beberapa mahasiswa: *{opts}*. Ketik lebih lengkap.")
            continue
        all_updates.extend(apply_iuran_updates(matches[0][0], matches[0][1], targets, val_to_save, actor))

    if not all_updates and not ambiguous_msgs:
        return False, ""

    parts_out = []
    if all_updates:
        parts_out.append("✅ *Kas Diperbarui:*\n" + "\n".join(f"• {u}" for u in all_updates))
    if ambiguous_msgs:
        parts_out.extend(ambiguous_msgs)
    return True, "\n\n".join(parts_out)


def parse_wa_checklist(text: str, actor: str = "") -> str:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    header_match = re.search(r"KAS BULAN\s+([A-Z]+)\s+(\d{4})", lines[0], re.IGNORECASE)
    if not header_match:
        return "Format header tidak valid. Pastikan diawali: *KAS BULAN <BULAN> <TAHUN>*"

    header_bulan_raw = header_match.group(1).lower()
    header_bulan = BULAN_ALIASES.get(header_bulan_raw, header_bulan_raw)
    header_tahun = int(header_match.group(2))
    if header_bulan not in BULAN_LIST:
        return f"Nama bulan '{header_bulan_raw}' tidak dikenali."
    base_idx = BULAN_LIST.index(header_bulan)

    log_updates = []
    for line in lines[1:]:
        if "✅" not in line:
            continue
        m_name = re.match(r"^\d+\.\s*([^✅(]+)", line)
        if not m_name:
            continue
        nama = m_name.group(1).strip()

        m_paren = re.search(r"\(([^)]+)\)", line)
        targets = []
        if m_paren:
            isi = m_paren.group(1).lower()
            m_jml = re.search(r"(\d+)\s*bulan", isi)
            if m_jml:
                n_bln = int(m_jml.group(1))
                for offset in range(n_bln):
                    idx = (base_idx - offset) % 12
                    thn = header_tahun - (1 if base_idx - offset < 0 else 0)
                    targets.append((idx, thn))
            else:
                for token in re.split(r"[,/&\-]+", isi):
                    tok = BULAN_ALIASES.get(token.strip(), token.strip())
                    if tok in BULAN_LIST:
                        idx = BULAN_LIST.index(tok)
                        thn = header_tahun + 1 if (base_idx >= 9 and idx <= 2) else header_tahun
                        targets.append((idx, thn))
        else:
            targets.append((base_idx, header_tahun))

        matches = find_matching_students(nama)
        if len(matches) == 1:
            log_updates.extend(apply_iuran_updates(matches[0][0], matches[0][1], targets, str(DEFAULT_KAS_AMOUNT), actor))

    if not log_updates:
        return "Tidak ada baris bertanda ✅ yang cocok dengan daftar mahasiswa."
    return f"✅ *Checklist Kas Ter-update ({len(log_updates)} entri):*\n" + "\n".join(f"• {u}" for u in log_updates)


def insert_expense_db(sem: str, barang: str, qty: int, harga_satuan: int, ket: str = "", actor: str = "") -> str:
    sem = sem.upper()
    if sem not in {f"S{i}" for i in range(1, 9)}:
        return "⚠️ Kode semester harus antara *S1* sampai *S8*."
    if qty <= 0 or qty > 10000:
        return "⚠️ Jumlah barang tidak valid (harus 1 – 10.000)."
    if harga_satuan <= 0 or harga_satuan > 100_000_000:
        return "⚠️ Nominal harga satuan tidak valid."

    tgl = datetime.now(WIB).strftime("%d/%m/%Y")
    actor_name = get_actor_label(actor)
    conn, ph = get_db_conn()
    cur = conn.cursor()
    cur.execute(
        f"INSERT INTO kas_kelas_pengeluaran (semester, tanggal, nama_barang, jumlah, harga_satuan, keterangan, created_by) VALUES ({ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph})",
        (sem, tgl, barang[:140], qty, harga_satuan, (ket[:200] if ket else None), actor_name)
    )
    conn.commit()
    cur.close()
    conn.close()
    return (
        f"✅ *Pengeluaran Dicatat:*\n"
        f"• Semester: *{sem}* ({tgl})\n"
        f"• Barang: *{barang}*\n"
        f"• Rincian: {qty} x Rp {harga_satuan:,} = *Rp {qty * harga_satuan:,}*"
    )


def parse_and_add_pengeluaran(raw_msg: str, actor: str = "") -> str:
    body = raw_msg.partition(" ")[2].strip()
    if not body:
        return "Contoh format pengeluaran:\n• `keluar spidol 2 15k`\n• `keluar S1 | Spidol | 2 | 15000 | Ket`"

    if "|" in body:
        parts = [p.strip() for p in body.split("|")]
        if len(parts) < 4:
            return "Format pipe: *keluar S1 | Nama Barang | Jumlah | Harga Satuan | Keterangan*"
        sem = parts[0].upper()
        barang = parts[1]
        qty = int(re.sub(r"\D", "", parts[2]) or "1")
        harga_satuan = parse_nominal_token(parts[3]) or int(re.sub(r"\D", "", parts[3]) or "0")
        ket = parts[4] if len(parts) > 4 else ""
        return insert_expense_db(sem, barang, qty, harga_satuan, ket, actor)

    tokens = body.split()
    sem = get_current_default_semester()
    harga_satuan = None
    qty = 1
    item_words = []

    for tok in tokens:
        tl = tok.lower()
        if re.match(r"^s[1-8]$", tl):
            sem = tl.upper()
        elif parse_nominal_token(tl) is not None and harga_satuan is None:
            harga_satuan = parse_nominal_token(tl)
        elif re.match(r"^\d+(?:pcs|buah|unit|dus|pak|lembar|x)?$", tl) and qty == 1:
            num_val = int(re.sub(r"\D", "", tl))
            if 1 <= num_val <= 500:
                qty = num_val
            else:
                item_words.append(tok)
        else:
            item_words.append(tok)

    if not item_words or not harga_satuan:
        return "Format belum lengkap. Contoh: `keluar spidol 2 15k` atau `keluar ongkos jalan 62rb`"
    barang = " ".join(item_words).title()
    return insert_expense_db(sem, barang, qty, harga_satuan, "", actor)


def delete_pengeluaran(arg: str) -> str:
    conn, ph = get_db_conn()
    cur = conn.cursor()
    cur.execute("SELECT id, semester, nama_barang, jumlah, harga_satuan FROM kas_kelas_pengeluaran ORDER BY id;")
    rows = cur.fetchall()
    if not rows:
        cur.close()
        conn.close()
        return "⚠️ Belum ada data pengeluaran yang tercatat."

    target_row = None
    if arg.strip().lower() in ("terakhir", "last"):
        target_row = rows[-1]
    elif arg.strip().isdigit():
        idx = int(arg.strip())
        if 1 <= idx <= len(rows):
            target_row = rows[idx - 1]
        else:
            matched_id = [r for r in rows if r[0] == idx]
            if matched_id:
                target_row = matched_id[0]

    if not target_row:
        cur.close()
        conn.close()
        return "⚠️ Gunakan `hapus keluar terakhir` atau `hapus keluar <nomor urut>` (cek nomor di `pengeluaran`)."

    cur.execute(f"DELETE FROM kas_kelas_pengeluaran WHERE id = {ph}", (target_row[0],))
    conn.commit()
    cur.close()
    conn.close()
    tot = int(target_row[3]) * int(target_row[4])
    return f"🗑️ Pengeluaran dihapus: *[{target_row[1]}] {target_row[2]}* (Rp {tot:,})"


# ================= INTEGRASI GEMINI AI (PARSER BAHASA BEBAS & ANALISA KAS) =================
def call_gemini_api(prompt: str, json_mode: bool = False) -> str | None:
    if not GEMINI_API_KEY:
        return None
    models_to_try = [GEMINI_MODEL, "gemini-2.0-flash"]
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": GEMINI_API_KEY,
    }
    gen_config = {"temperature": 0.1 if json_mode else 0.4}
    if json_mode:
        gen_config["responseMimeType"] = "application/json"

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": gen_config,
    }

    for model_name in dict.fromkeys(models_to_try):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=20)
            if resp.status_code == 200:
                data = resp.json()
                candidates = data.get("candidates") or []
                if candidates:
                    parts = candidates[0].get("content", {}).get("parts", [])
                    if parts and "text" in parts[0]:
                        return parts[0]["text"].strip()
        except Exception as exc:
            print(f"[GEMINI API ERROR {model_name}] {exc}", flush=True)
    return None


def parse_with_gemini_ai(message_text: str, actor: str = "") -> tuple[bool, str]:
    if not GEMINI_API_KEY:
        return False, ""

    if len(message_text.strip()) < 6:
        return False, ""

    student_names = [f"{no}. {nama}" for no, nama, _, _ in SEED_STUDENTS]
    default_sem = get_current_default_semester()

    roster_text = "\n".join(student_names)
    system_prompt = (
        f"Kamu adalah asisten pencatat kas kelas 01SIFE006 (angkatan 2026).\n"
        f"Pemetaan semester:\n"
        f"- S1 = Juli s.d. Desember 2026\n"
        f"- S2 = Januari s.d. Juni 2027\n"
        f"- S3 = Juli s.d. Desember 2027\n"
        f"- S4 = Januari s.d. Juni 2028\n"
        f"- S5 = Juli s.d. Desember 2028\n"
        f"- S6 = Januari s.d. Juni 2029\n"
        f"- S7 = Juli s.d. Desember 2029\n"
        f"- S8 = Januari s.d. Juni 2030\n"
        f"Semester aktif saat ini: {default_sem}. Nominal kas default: Rp {DEFAULT_KAS_AMOUNT}.\n\n"
        f"Daftar 35 mahasiswa resmi:\n{roster_text}\n\n"
        f"Analisis pesan berikut dari Bendahara:\n---\n{message_text}\n---\n\n"
        'Jika pesan BUKAN instruksi pencatatan/perubahan kas atau pengeluaran (misalnya hanya obrolan kelas, pertanyaan jadwal, candaan), kembalikan:\n'
        '{"action": "none"}\n\n'
        'Jika pesan adalah instruksi pencatatan iuran kas mahasiswa, kembalikan JSON:\n'
        '{"action": "update_iuran", "items": [{"nama": "<nama resmi dari daftar>", "targets": [{"bulan": "januari", "tahun": 2027}], "status": "10000"}]}\n'
        'Catatan: status bisa berupa angka string seperti "10000", "Belum Lunas", atau "CLEAR" untuk mengosongkan. Jika membayar total misal 20rb untuk 2 bulan, isi status per bulan "10000".\n\n'
        'Jika pesan adalah pencatatan pengeluaran kas kelas, kembalikan JSON:\n'
        f'{{"action": "add_pengeluaran", "semester": "{default_sem}", "nama_barang": "<nama barang/keperluan>", "jumlah": 1, "harga_satuan": 15000, "keterangan": ""}}\n'
    )

    raw_json = call_gemini_api(system_prompt, json_mode=True)
    if not raw_json:
        return False, ""

    try:
        parsed = json.loads(raw_json)
    except Exception:
        return False, ""

    action = parsed.get("action")
    if action == "update_iuran":
        items = parsed.get("items") or []
        updates = []
        for it in items:
            nama_q = str(it.get("nama") or "").strip()
            matches = find_matching_students(nama_q)
            if len(matches) != 1:
                continue
            targets = []
            for t in it.get("targets") or []:
                b_str = BULAN_ALIASES.get(str(t.get("bulan") or "").lower().strip(), "")
                if b_str in BULAN_LIST:
                    b_idx = BULAN_LIST.index(b_str)
                    thn = int(t.get("tahun") or resolve_smart_year(b_idx))
                    targets.append((b_idx, thn))
            st_raw = str(it.get("status") or DEFAULT_KAS_AMOUNT).strip()
            val = None if st_raw.upper() == "CLEAR" else st_raw
            if targets:
                updates.extend(apply_iuran_updates(matches[0][0], matches[0][1], targets, val, actor))
        if updates:
            return True, "🤖 *AI Kas Diperbarui:*\n" + "\n".join(f"• {u}" for u in updates)

    elif action == "add_pengeluaran":
        sem = str(parsed.get("semester") or default_sem).upper()
        barang = str(parsed.get("nama_barang") or "").strip()
        qty = int(parsed.get("jumlah") or 1)
        harga = int(parsed.get("harga_satuan") or 0)
        ket = str(parsed.get("keterangan") or "").strip()
        if barang and harga > 0:
            res = insert_expense_db(sem, barang, qty, harga, ket, actor)
            return True, "🤖 " + res

    return False, ""


def build_ai_financial_analysis() -> str:
    data = get_summary_data()
    if not GEMINI_API_KEY:
        return "⚠️ GEMINI_API_KEY belum diatur di server."

    s1 = data["semesters"]["S1"]
    s2 = data["semesters"]["S2"]
    exp_summary = [f"{e['semester']}: {e['nama_barang']} (Rp {e['total_harga']:,})" for e in data["expenses"][-15:]]

    prompt = f"""Buat ringkasan analisis keuangan kas kelas 01SIFE006 yang singkat, rapi, dan objektif untuk dibagikan di grup WhatsApp mahasiswa (gunakan format bold *teks* WhatsApp, maksimal 12 baris):
- Total Kas Masuk S1–S8: Rp {data['grand_in']:,}
- Total Pengeluaran S1–S8: Rp {data['grand_out']:,}
- Sisa Saldo Kas: Rp {data['grand_balance']:,}
- Kas Masuk S1 (Jul–Des 2026): Rp {s1['kas_masuk']:,}, Pengeluaran S1: Rp {s1['pengeluaran']:,}
- Kas Masuk S2 (Jan–Jun 2027): Rp {s2['kas_masuk']:,}, Pengeluaran S2: Rp {s2['pengeluaran']:,}
- Daftar Pengeluaran Terbaru: {', '.join(exp_summary) if exp_summary else 'Belum ada'}

Sertakan:
1. Kondisi kesehatan kas kelas saat ini.
2. Evaluasi pos pengeluaran terbesar.
3. Saran singkat untuk kelancaran iuran semester berjalan."""

    ai_text = call_gemini_api(prompt, json_mode=False)
    if not ai_text:
        return "⚠️ Layanan AI sedang sibuk, silakan coba beberapa saat lagi."
    return f"🤖 *ANALISA AI KEUANGAN KAS 01SIFE006*\n\n{ai_text}"


# ================= DATA REKAP, CEK MAHASISWA, PENGELUARAN & TUNGGAKAN =================
def get_summary_data() -> dict:
    conn, _ = get_db_conn()
    cur = conn.cursor()

    cur.execute("SELECT no_urut, nama_mahasiswa, keterangan FROM kas_kelas_mahasiswa ORDER BY no_urut;")
    mhs_rows = cur.fetchall()

    cur.execute("SELECT no_urut, semester, bulan_ke, status_nilai FROM kas_kelas_iuran;")
    iuran_rows = cur.fetchall()

    cur.execute("SELECT id, semester, tanggal, nama_barang, jumlah, harga_satuan, keterangan FROM kas_kelas_pengeluaran ORDER BY id;")
    exp_rows = cur.fetchall()

    cur.close()
    conn.close()

    iuran_map = {}
    in_by_sem = {f"S{i}": 0 for i in range(1, 9)}
    for no, sem, b_ke, val in iuran_rows:
        parsed_v = int(val) if str(val).isdigit() else val
        iuran_map[(no, sem, b_ke)] = parsed_v
        if sem in in_by_sem and isinstance(parsed_v, int):
            in_by_sem[sem] += parsed_v

    out_by_sem = {f"S{i}": 0 for i in range(1, 9)}
    expenses_list = []
    for eid, sem, tgl, barang, qty, harga, ket in exp_rows:
        tot = int(qty) * int(harga)
        if sem in out_by_sem:
            out_by_sem[sem] += tot
        expenses_list.append({
            "id": eid,
            "semester": sem,
            "tanggal": tgl or "-",
            "nama_barang": barang,
            "jumlah": int(qty),
            "harga_satuan": int(harga),
            "total_harga": tot,
            "keterangan": ket or ""
        })

    semesters_detail = {}
    for sem_code, period_lbl, month_headers in SEMESTERS_META:
        students_sem = []
        for no, nama, ket in mhs_rows:
            months = [iuran_map.get((no, sem_code, b)) for b in range(1, 7)]
            tot_paid = sum(v for v in months if isinstance(v, int))
            unpaid_cnt = sum(1 for v in months if isinstance(v, str) and v.lower() == "belum lunas")
            students_sem.append({
                "no": no,
                "nama": nama,
                "months": months,
                "total_dibayar": tot_paid,
                "belum_lunas": unpaid_cnt,
                "keterangan": ket or ""
            })
        semesters_detail[sem_code] = {
            "code": sem_code,
            "period": period_lbl,
            "headers": [h.replace("Status Kas ", "") for h in month_headers],
            "kas_masuk": in_by_sem[sem_code],
            "pengeluaran": out_by_sem[sem_code],
            "selisih": in_by_sem[sem_code] - out_by_sem[sem_code],
            "students": students_sem
        }

    grand_in = sum(in_by_sem.values())
    grand_out = sum(out_by_sem.values())
    return {
        "grand_in": grand_in,
        "grand_out": grand_out,
        "grand_balance": grand_in - grand_out,
        "semesters": semesters_detail,
        "expenses": expenses_list
    }


def build_rekap_text() -> str:
    data = get_summary_data()
    lines = ["📊 *REKAP KAS KELAS 01SIFE006 (S1 – S8)*\n"]
    for i in range(1, 9):
        s_code = f"S{i}"
        s_info = data["semesters"][s_code]
        if s_info["kas_masuk"] > 0 or s_info["pengeluaran"] > 0:
            lines.append(
                f"• *{s_code}* ({s_info['period']}): Masuk Rp {s_info['kas_masuk']:,} | Keluar Rp {s_info['pengeluaran']:,} | Sisa Rp {s_info['selisih']:,}"
            )

    lines.append(
        f"\n💰 Total Kas Masuk: *Rp {data['grand_in']:,}*"
        f"\n💸 Total Pengeluaran: *Rp {data['grand_out']:,}*"
        f"\n✅ Sisa Uang Kas: *Rp {data['grand_balance']:,}*"
    )
    if PUBLIC_APP_URL:
        lines.append(f"\n🌐 Cek tabel & download Excel online:\n{PUBLIC_APP_URL}")
    return "\n".join(lines)


def build_expenses_text() -> str:
    data = get_summary_data()
    exps = data["expenses"]
    if not exps:
        return "Belum ada pengeluaran kas yang tercatat."
    lines = ["💸 *DAFTAR PENGELUARAN KAS KELAS 01SIFE006*\n"]
    for idx, e in enumerate(exps, start=1):
        tgl_str = f" ({e['tanggal']})" if e["tanggal"] != "-" else ""
        lines.append(
            f"{idx}. *[{e['semester']}]* {e['nama_barang']}{tgl_str} — {e['jumlah']} x Rp {e['harga_satuan']:,} = *Rp {e['total_harga']:,}*"
        )
    lines.append(f"\n🧾 Total Pengeluaran: *Rp {data['grand_out']:,}*")
    return "\n".join(lines)


def build_cek_mahasiswa(query: str) -> str:
    matches = find_matching_students(query)
    if not matches:
        return f"Mahasiswa '{query}' tidak ditemukan di daftar kelas 01SIFE006."
    if len(matches) > 1:
        opts = ", ".join(m[1] for m in matches)
        return f"Ditemukan beberapa nama: *{opts}*. Ketik nama lebih lengkap."

    no_urut, nama_resmi = matches[0]
    data = get_summary_data()
    hasil = [f"📌 *{nama_resmi}* (No. {no_urut})"]
    total_all = 0
    note_val = ""
    for sem_code, _, _ in SEMESTERS_META:
        s_info = data["semesters"][sem_code]
        st = next(x for x in s_info["students"] if x["no"] == no_urut)
        if st["keterangan"]:
            note_val = st["keterangan"]
        lunas, tunggak = [], []
        for idx, val in enumerate(st["months"]):
            bln_lbl = s_info["headers"][idx]
            if isinstance(val, int) and val > 0:
                lunas.append(f"{bln_lbl} (Rp {val:,})")
                total_all += val
            elif isinstance(val, str) and val.lower() == "belum lunas":
                tunggak.append(bln_lbl)
        if lunas or tunggak:
            hasil.append(
                f"\n*[{sem_code}]*"
                f"\n  Lunas: {', '.join(lunas) if lunas else '-'}"
                f"\n  Belum Lunas: {', '.join(tunggak) if tunggak else 'Tidak ada'}"
            )
    if note_val:
        hasil.append(f"\n📝 Catatan: {note_val}")
    hasil.append(f"\n💵 Total Terbayar (S1–S8): *Rp {total_all:,}*")
    return "\n".join(hasil)


def build_tunggakan_text() -> str:
    data = get_summary_data()
    lines = ["📋 *DAFTAR TUNGGAKAN KAS (BELUM LUNAS)*\n"]
    found_any = False
    for sem_code, period_lbl, _ in SEMESTERS_META:
        s_info = data["semesters"][sem_code]
        sem_lines = []
        for st in s_info["students"]:
            bln_list = [
                s_info["headers"][idx]
                for idx, val in enumerate(st["months"])
                if isinstance(val, str) and val.lower() == "belum lunas"
            ]
            if bln_list:
                sem_lines.append(f"• {st['nama']}: {', '.join(bln_list)}")
        if sem_lines:
            found_any = True
            lines.append(f"*[{sem_code} — {period_lbl}]*")
            lines.extend(sem_lines)
            lines.append("")
    return "\n".join(lines).strip() if found_any else "✅ Tidak ada catatan status Belum Lunas saat ini."


def build_menu_text() -> str:
    ai_badge = "Aktif (Gemini AI)" if GEMINI_API_KEY else "Standar"
    lines = [
        "🤖 *PANDUAN BOT KAS KELAS 01SIFE006 (S1 – S8)*",
        f"Status Mesin: *{ai_badge}*\n",
        "━━━━━━━━━━━━━━━━━━━━",
        "📌 *1. PERINTAH SEMUA ANGGOTA KELAS*",
        "• `rekap` — Ringkasan saldo kas masuk, keluar, & sisa kas",
        "• `cek <nama>` — Cek status bayar & tunggakan (contoh: `cek agil`)",
        "• `tunggakan` — Daftar semua status *Belum Lunas*",
        "• `pengeluaran` — Rincian daftar belanja/pengeluaran kas",
        "• `analisa kas` — Evaluasi & ringkasan keuangan dari Gemini AI",
        "• `excel` — Unduh file Excel terbaru (`S1`–`S8` + `Pengeluaran`)",
        "• `menu` — Menampilkan panduan perintah ini\n",
        "━━━━━━━━━━━━━━━━━━━━",
        "🔐 *2. INPUT PEMASUKAN — KHUSUS BENDAHARA*",
        "_(Franda, Airin, Viola)_",
        "• *1 Bulan:* `franda januari 10k`",
        "• *Banyak Bulan:* `airin jan feb 10k`",
        "• *Nominal Rapel:* `viola mar apr 20k` _(otomatis 10k/bln)_",
        "• *Lintas Semester:* `nadia charisma nov des jan 10k`",
        "• *Banyak Nama:* `franda, airin, viola februari 10k`",
        "• *Semester Khusus:* `franda S3 juli 10k`",
        "• *Tandai Tunggakan:* `belum agil desember`",
        "• *Kosongkan Status:* `hapus agil desember`",
        "• *Checklist WA:* Paste langsung list `KAS BULAN ...` bertanda ✅\n",
        "━━━━━━━━━━━━━━━━━━━━",
        "🧾 *3. PENGELUARAN & CATATAN — KHUSUS BENDAHARA*",
        "• *Input Cepat:* `keluar spidol snowman 2 15k`",
        "• *Input Lengkap:* `keluar S2 | Fotokopi Modul | 1 | 25000 | UTS`",
        "• *Hapus Pengeluaran:* `hapus keluar terakhir` atau `hapus keluar 12`",
        "• *Catatan Mahasiswa:* `catatan agil | Lunas minggu depan`\n",
        "━━━━━━━━━━━━━━━━━━━━",
        "✨ *4. MODE BAHASA BEBAS (GEMINI AI)*",
        "Bendahara juga bisa mengetik kalimat bebas tanpa format baku, contoh:",
        '• _"tolong catetin daffa bayar kas januari 10rb"_',
        '• _"kemarin beli penghapus papan tulis 2 biji harganya 15k"_',
    ]
    if PUBLIC_APP_URL:
        lines.append(f"\n🌐 *Web Dashboard & Download Excel:*\n{PUBLIC_APP_URL}")
    return "\n".join(lines)


# ================= GENERATOR FILE EXCEL (.XLSX) =================
def generate_excel_report(out_path: str = "/tmp/Laporan_Keuangan_01SIFE006_S1-S8.xlsx") -> str:
    data = get_summary_data()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    RP_FORMAT = '_-"Rp"* #,##0_-;\\-"Rp"* #,##0_-;_-"Rp"* "-"_-;_-@_-'
    DATE_FORMAT = "dd/mm/yyyy"

    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_subhdr = Font(name="Calibri", size=11, bold=True, color="1B365D")
    font_body = Font(name="Calibri", size=11, bold=False, color="1E293B")
    font_muted = Font(name="Calibri", size=10, bold=False, color="94A3B8")
    font_unpaid = Font(name="Calibri", size=11, bold=False, color="B91C1C")
    font_total = Font(name="Calibri", size=11, bold=True, color="1B365D")
    font_grand = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    fill_navy = PatternFill(fill_type="solid", start_color="1B365D", end_color="1B365D")
    fill_accent = PatternFill(fill_type="solid", start_color="0F4C81", end_color="0F4C81")
    fill_zebra = PatternFill(fill_type="solid", start_color="F8FAFC", end_color="F8FAFC")
    fill_white = PatternFill(fill_type="solid", start_color="FFFFFF", end_color="FFFFFF")
    fill_total = PatternFill(fill_type="solid", start_color="E2E8F0", end_color="E2E8F0")
    fill_soft_blue = PatternFill(fill_type="solid", start_color="EFF6FF", end_color="EFF6FF")
    fill_soft_green = PatternFill(fill_type="solid", start_color="ECFDF5", end_color="ECFDF5")
    fill_unpaid = PatternFill(fill_type="solid", start_color="FEF2F2", end_color="FEF2F2")

    thin_side = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color="1B365D")
    double_bottom = Side(border_style="double", color="1B365D")

    border_grid = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_header = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
    border_total = Border(left=thin_side, right=thin_side, top=med_navy, bottom=double_bottom)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    for sem_code, period_label, month_headers in SEMESTERS_META:
        ws = wb.create_sheet(title=sem_code)
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "C2"
        ws.sheet_properties.tabColor = "1B365D" if sem_code == "S1" else "475569"

        headers = ["No", "Nama Mahasiswa/i"] + month_headers + ["Total Dibayar", "Belum Lunas (Bln)", "Keterangan"]
        ws.row_dimensions[1].height = 32
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(1, col_idx, h_text)
            cell.font = font_header
            cell.fill = fill_navy
            cell.border = border_header
            cell.alignment = align_center if col_idx != 2 else align_left

        unpaid_rule = CellIsRule(operator="equal", formula=['"Belum Lunas"'], stopIfTrue=True, fill=fill_unpaid, font=font_unpaid)
        ws.conditional_formatting.add("C2:H36", unpaid_rule)

        sem_students = data["semesters"][sem_code]["students"]
        for idx, st in enumerate(sem_students):
            r = idx + 2
            ws.row_dimensions[r].height = 21
            row_fill = fill_zebra if idx % 2 == 1 else fill_white

            c_no = ws.cell(r, 1, st["no"])
            c_no.font = font_body
            c_no.alignment = align_center
            c_no.fill = row_fill
            c_no.border = border_grid

            c_nama = ws.cell(r, 2, st["nama"])
            c_nama.font = font_body
            c_nama.alignment = align_left
            c_nama.fill = row_fill
            c_nama.border = border_grid

            for b_idx, val in enumerate(st["months"]):
                col_idx = 3 + b_idx
                c = ws.cell(r, col_idx, val)
                c.number_format = RP_FORMAT
                c.alignment = align_center
                c.border = border_grid
                if isinstance(val, str) and val.lower() == "belum lunas":
                    c.font = font_unpaid
                    c.fill = fill_unpaid
                else:
                    c.font = font_body
                    c.fill = row_fill

            c_tot = ws.cell(r, 9, f"=SUM(C{r}:H{r})")
            c_tot.font = font_subhdr
            c_tot.number_format = RP_FORMAT
            c_tot.alignment = align_right
            c_tot.fill = row_fill
            c_tot.border = border_grid

            c_cnt = ws.cell(r, 10, f'=COUNTIF(C{r}:H{r},"Belum Lunas")')
            c_cnt.font = font_body
            c_cnt.alignment = align_center
            c_cnt.fill = row_fill
            c_cnt.border = border_grid

            c_ket = ws.cell(r, 11, st["keterangan"] or None)
            c_ket.font = font_body
            c_ket.alignment = align_left
            c_ket.fill = row_fill
            c_ket.border = border_grid

        ws.row_dimensions[37].height = 25
        ws.cell(37, 1, "").fill = fill_total
        ws.cell(37, 1).border = border_total

        c_lbl = ws.cell(37, 2, f"TOTAL KAS {sem_code} ({period_label})")
        c_lbl.font = font_total
        c_lbl.alignment = align_center
        c_lbl.fill = fill_total
        c_lbl.border = border_total

        for col_idx in range(3, 9):
            col_let = get_column_letter(col_idx)
            c = ws.cell(37, col_idx, f"=SUM({col_let}2:{col_let}36)")
            c.font = font_total
            c.number_format = RP_FORMAT
            c.alignment = align_center
            c.fill = fill_total
            c.border = border_total

        c_i37 = ws.cell(37, 9, "=SUM(C37:H37)")
        c_i37.font = font_grand
        c_i37.number_format = RP_FORMAT
        c_i37.alignment = align_right
        c_i37.fill = fill_navy
        c_i37.border = border_total

        c_j37 = ws.cell(37, 10, "=SUM(J2:J36)")
        c_j37.font = font_total
        c_j37.alignment = align_center
        c_j37.fill = fill_total
        c_j37.border = border_total

        ws.cell(37, 11, "").fill = fill_total
        ws.cell(37, 11).border = border_total

        for sr, slbl, sformula, sfill, sfont in [
            (39, f"Total Kas Masuk ({sem_code})", "=I37", fill_soft_blue, font_total),
            (40, f"Total Pengeluaran ({sem_code})", f'=SUMIFS(\'Pengeluaran KAS\'!$G$2:$G$151,\'Pengeluaran KAS\'!$B$2:$B$151,"{sem_code}")', fill_white, font_body),
            (41, f"Selisih Kas ({sem_code})", "=C39-C40", fill_soft_green, font_total),
        ]:
            ws.row_dimensions[sr].height = 21
            cl = ws.cell(sr, 2, slbl)
            cl.font = sfont
            cl.alignment = align_left
            cl.fill = sfill
            cl.border = border_grid
            cv = ws.cell(sr, 3, sformula)
            cv.font = sfont
            cv.number_format = RP_FORMAT
            cv.alignment = align_right
            cv.fill = sfill
            cv.border = border_grid

        for col_let, w in {"A": 6.0, "B": 35.0, "C": 22.0, "D": 22.0, "E": 23.0, "F": 22.0, "G": 23.0, "H": 23.0, "I": 18.5, "J": 17.5, "K": 22.0}.items():
            ws.column_dimensions[col_let].width = w

    ws_exp = wb.create_sheet(title="Pengeluaran KAS")
    ws_exp.views.sheetView[0].showGridLines = True
    ws_exp.freeze_panes = "A2"
    ws_exp.sheet_properties.tabColor = "0F4C81"

    exp_headers = ["No", "Semester", "Tanggal", "Nama Barang / Keperluan", "Jumlah", "Harga Satuan", "Total Harga", "Keterangan"]
    ws_exp.row_dimensions[1].height = 32
    for col_idx, h_text in enumerate(exp_headers, start=1):
        cell = ws_exp.cell(1, col_idx, h_text)
        cell.font = font_header
        cell.fill = fill_navy
        cell.border = border_header
        cell.alignment = align_center if col_idx in (1, 2, 3, 5) else (align_right if col_idx in (6, 7) else align_left)

    MAX_EXP_ROW = 151
    dv_sem = DataValidation(type="list", formula1='"S1,S2,S3,S4,S5,S6,S7,S8"', allow_blank=True)
    ws_exp.add_data_validation(dv_sem)
    dv_sem.add(f"B2:B{MAX_EXP_ROW}")

    exp_rows = data["expenses"]
    for r in range(2, MAX_EXP_ROW + 1):
        ws_exp.row_dimensions[r].height = 20
        idx = r - 2
        row_fill = fill_zebra if idx % 2 == 1 else fill_white
        item = exp_rows[idx] if idx < len(exp_rows) else None

        c1 = ws_exp.cell(r, 1, idx + 1)
        c1.font = font_body if item else font_muted
        c1.alignment = align_center
        c1.fill = row_fill
        c1.border = border_grid

        c2 = ws_exp.cell(r, 2, item["semester"] if item else None)
        c2.font = font_subhdr if item else font_body
        c2.alignment = align_center
        c2.fill = row_fill
        c2.border = border_grid

        c3 = ws_exp.cell(r, 3, (None if item["tanggal"] == "-" else item["tanggal"]) if item else None)
        c3.font = font_body
        c3.number_format = DATE_FORMAT
        c3.alignment = align_center
        c3.fill = row_fill
        c3.border = border_grid

        c4 = ws_exp.cell(r, 4, item["nama_barang"] if item else None)
        c4.font = font_body
        c4.alignment = align_left
        c4.fill = row_fill
        c4.border = border_grid

        c5 = ws_exp.cell(r, 5, item["jumlah"] if item else None)
        c5.font = font_body
        c5.alignment = align_center
        c5.fill = row_fill
        c5.border = border_grid

        c6 = ws_exp.cell(r, 6, item["harga_satuan"] if item else None)
        c6.font = font_body
        c6.number_format = RP_FORMAT
        c6.alignment = align_right
        c6.fill = row_fill
        c6.border = border_grid

        c7 = ws_exp.cell(r, 7, f'=IF(AND(E{r}="",F{r}=""),"",E{r}*F{r})')
        c7.font = font_body
        c7.number_format = RP_FORMAT
        c7.alignment = align_right
        c7.fill = row_fill
        c7.border = border_grid

        c8 = ws_exp.cell(r, 8, (item["keterangan"] or None) if item else None)
        c8.font = font_body
        c8.alignment = align_left
        c8.fill = row_fill
        c8.border = border_grid

    TOT_ROW = MAX_EXP_ROW + 1
    ws_exp.row_dimensions[TOT_ROW].height = 25
    for col_idx in range(1, 9):
        c = ws_exp.cell(TOT_ROW, col_idx)
        c.fill = fill_total
        c.border = border_total

    ws_exp.cell(TOT_ROW, 4, "TOTAL SELURUH PENGELUARAN (S1 – S8)").font = font_total
    ws_exp.cell(TOT_ROW, 4).alignment = align_left
    c_tqty = ws_exp.cell(TOT_ROW, 5, f"=SUM(E2:E{MAX_EXP_ROW})")
    c_tqty.font = font_total
    c_tqty.alignment = align_center
    c_texp = ws_exp.cell(TOT_ROW, 7, f"=SUM(G2:G{MAX_EXP_ROW})")
    c_texp.font = font_total
    c_texp.number_format = RP_FORMAT
    c_texp.alignment = align_right

    ws_exp.merge_cells("J1:N1")
    c_rec_hdr = ws_exp.cell(1, 10, "REKAPITULASI KEUANGAN KELAS 01SIFE006 (S1 – S8)")
    c_rec_hdr.font = font_header
    c_rec_hdr.fill = fill_navy
    c_rec_hdr.alignment = align_center
    for col_idx in range(10, 15):
        ws_exp.cell(1, col_idx).border = border_header
        ws_exp.cell(1, col_idx).fill = fill_navy

    for r_idx, lbl, formula, fl, fnt in [
        (2, "Total Kas Masuk (Otomatis S1 – S8)", "=SUM(L7:L14)", fill_soft_blue, font_total),
        (3, "Total Pengeluaran (Otomatis S1 – S8)", "=SUM(M7:M14)", fill_white, font_total),
        (4, "Sisa Uang Kas Keseluruhan", "=M2-M3", fill_soft_green, font_total),
    ]:
        ws_exp.merge_cells(start_row=r_idx, start_column=10, end_row=r_idx, end_column=12)
        ws_exp.merge_cells(start_row=r_idx, start_column=13, end_row=r_idx, end_column=14)
        cl = ws_exp.cell(r_idx, 10, lbl)
        cl.font = fnt
        cl.alignment = align_left
        cv = ws_exp.cell(r_idx, 13, formula)
        cv.font = fnt
        cv.number_format = RP_FORMAT
        cv.alignment = align_right
        for c_i in range(10, 15):
            cell_i = ws_exp.cell(r_idx, c_i)
            cell_i.fill = fl
            cell_i.border = border_total if r_idx == 4 else border_grid

    for idx, h_txt in enumerate(["Semester", "Periode", "Kas Masuk", "Pengeluaran", "Selisih Kas"]):
        c = ws_exp.cell(6, 10 + idx, h_txt)
        c.font = font_header
        c.fill = fill_accent
        c.alignment = align_center if idx < 2 else align_right
        c.border = border_header

    for s_idx, (sem_code, period_lbl, _) in enumerate(SEMESTERS_META):
        r = 7 + s_idx
        r_fill = fill_zebra if s_idx % 2 == 1 else fill_white
        cs = ws_exp.cell(r, 10, sem_code)
        cs.font = font_subhdr
        cs.alignment = align_center
        cs.fill = r_fill
        cs.border = border_grid

        cp = ws_exp.cell(r, 11, period_lbl)
        cp.font = font_body
        cp.alignment = align_center
        cp.fill = r_fill
        cp.border = border_grid

        cin = ws_exp.cell(r, 12, f"='{sem_code}'!I37")
        cin.font = font_body
        cin.number_format = RP_FORMAT
        cin.alignment = align_right
        cin.fill = r_fill
        cin.border = border_grid

        cout = ws_exp.cell(r, 13, f"=SUMIFS($G$2:$G${MAX_EXP_ROW},$B$2:$B${MAX_EXP_ROW},J{r})")
        cout.font = font_body
        cout.number_format = RP_FORMAT
        cout.alignment = align_right
        cout.fill = r_fill
        cout.border = border_grid

        cnet = ws_exp.cell(r, 14, f"=L{r}-M{r}")
        cnet.font = font_body
        cnet.number_format = RP_FORMAT
        cnet.alignment = align_right
        cnet.fill = r_fill
        cnet.border = border_grid

    ws_exp.merge_cells("J15:K15")
    ct_lbl = ws_exp.cell(15, 10, "TOTAL (S1 – S8)")
    ct_lbl.font = font_total
    ct_lbl.alignment = align_center
    ws_exp.cell(15, 10).fill = fill_total
    ws_exp.cell(15, 10).border = border_total
    ws_exp.cell(15, 11).fill = fill_total
    ws_exp.cell(15, 11).border = border_total

    for col_idx in (12, 13, 14):
        col_let = get_column_letter(col_idx)
        c = ws_exp.cell(15, col_idx, f"=SUM({col_let}7:{col_let}14)")
        c.font = font_total
        c.number_format = RP_FORMAT
        c.alignment = align_right
        c.fill = fill_total
        c.border = border_total

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.grouping = "clustered"
    chart.overlap = -15
    chart.title = "Perbandingan Kas Masuk vs Pengeluaran (S1 – S8)"
    chart.y_axis.title = "Nominal (Rp)"
    chart.x_axis.title = "Semester"
    chart.width = 18.5
    chart.height = 10.5
    data_ref = Reference(ws_exp, min_col=12, max_col=13, min_row=6, max_row=14)
    cats_ref = Reference(ws_exp, min_col=10, min_row=7, max_row=14)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.series[0].graphicalProperties.solidFill = "1B365D"
    chart.series[1].graphicalProperties.solidFill = "D97706"
    ws_exp.add_chart(chart, "J17")

    for col_let, w in {"A": 5.5, "B": 11.0, "C": 13.0, "D": 34.0, "E": 9.5, "F": 16.5, "G": 17.5, "H": 22.0, "I": 3.5, "J": 10.5, "K": 16.0, "L": 17.5, "M": 17.5, "N": 17.5}.items():
        ws_exp.column_dimensions[col_let].width = w

    wb.save(out_path)
    return out_path


# ================= KIRIM PESAN / FILE VIA FONNTE =================
def send_fonnte(target: str, message: str, file_path: str | None = None):
    if not FONNTE_TOKEN:
        print("[FONNTE SKIP] FONNTE_TOKEN belum diisi.", flush=True)
        return
    if not target:
        print("[FONNTE SKIP] Target kosong.", flush=True)
        return
    url = "https://api.fonnte.com/send"
    headers = {"Authorization": FONNTE_TOKEN}
    payload = {"target": target, "message": message}
    try:
        if file_path and os.path.exists(file_path):
            with open(file_path, "rb") as f:
                resp = requests.post(url, headers=headers, data=payload, files={"file": f}, timeout=30)
        else:
            resp = requests.post(url, headers=headers, data=payload, timeout=15)
        print(f"[FONNTE SEND] target={target} status={resp.status_code} body={resp.text[:160]}", flush=True)
    except Exception as exc:
        print(f"[FONNTE ERROR] target={target} err={exc}", flush=True)


def group_id_fallback(raw_sender: str, sender: str) -> str:
    return sender or raw_sender


# ================= HANDLER UTAMA WEBHOOK GRUP KELAS =================
def handle_kas_kelas_webhook(data: dict) -> bool:
    ev = data.get("_ev") if isinstance(data.get("_ev"), dict) else {}
    raw_sender = str(data.get("sender") or "").strip()
    sender = str(
        ev.get("group_id")
        or (raw_sender if "@g.us" in raw_sender else "")
        or ev.get("reply_target")
        or raw_sender
    ).strip()
    reply_target = str(ev.get("reply_target") or group_id_fallback(raw_sender, sender)).strip()
    pesan = str(
        ev.get("text")
        or data.get("message")
        or data.get("pesan")
        or data.get("text")
        or ""
    ).strip()
    is_grp = bool(
        ev.get("is_group")
        or data.get("isgroup")
        or ("@g.us" in sender)
        or ("@g.us" in raw_sender)
    )

    print(
        f"[KAS WEBHOOK IN] is_grp={is_grp} sender={sender} reply_target={reply_target} msg={pesan[:80]!r}",
        flush=True,
    )

    if not pesan:
        return False

    if "cek id grup" in pesan.lower() and is_grp:
        gid_val = sender or raw_sender
        send_fonnte(reply_target, f"🆔 Group ID grup ini adalah:\n`{gid_val}`")
        return True

    if GRUP_KAS_KELAS and sender != GRUP_KAS_KELAS:
        return False

    pengirim_asli = normalize_phone(ev.get("sender_phone") or data.get("member") or sender)
    is_admin = pengirim_asli in ADMIN_NUMBERS
    pesan_lower = pesan.lower()

    # 1. Forward / paste checklist WA ('KAS BULAN DESEMBER 2026 ...')
    if pesan.upper().startswith("KAS BULAN"):
        if not is_admin:
            send_fonnte(reply_target, "⚠️ Hanya Bendahara (Franda, Airin, Viola) yang dapat menginput data kas.")
            return True
        send_fonnte(reply_target, parse_wa_checklist(pesan, actor=pengirim_asli))
        return True

    # 2. Catat / hapus pengeluaran
    if pesan_lower.startswith("keluar "):
        if not is_admin:
            send_fonnte(reply_target, "⚠️ Hanya Bendahara (Franda, Airin, Viola) yang dapat mencatat pengeluaran.")
            return True
        send_fonnte(reply_target, parse_and_add_pengeluaran(pesan, actor=pengirim_asli))
        return True

    if pesan_lower.startswith("hapus keluar "):
        if not is_admin:
            send_fonnte(reply_target, "⚠️ Hanya Bendahara (Franda, Airin, Viola) yang dapat menghapus pengeluaran.")
            return True
        send_fonnte(reply_target, delete_pengeluaran(pesan[13:].strip()))
        return True

    # 3. Update catatan/keterangan mahasiswa
    if pesan_lower.startswith("catatan "):
        if not is_admin:
            send_fonnte(reply_target, "⚠️ Hanya Bendahara (Franda, Airin, Viola) yang dapat mengubah catatan mahasiswa.")
            return True
        body = pesan[8:].strip()
        if "|" not in body:
            send_fonnte(reply_target, "Format: `catatan Nama Mahasiswa | Isi catatan`")
            return True
        mhs_q, note_q = [x.strip() for x in body.split("|", 1)]
        send_fonnte(reply_target, update_student_note(mhs_q, note_q))
        return True

    # 4. Perintah baca & laporan (Semua anggota kelas)
    if pesan_lower == "rekap":
        send_fonnte(reply_target, build_rekap_text())
        return True

    if pesan_lower in ("pengeluaran", "list keluar", "daftar pengeluaran"):
        send_fonnte(reply_target, build_expenses_text())
        return True

    if pesan_lower.startswith("cek "):
        send_fonnte(reply_target, build_cek_mahasiswa(pesan[4:].strip()))
        return True

    if pesan_lower in ("tunggakan", "belum lunas"):
        send_fonnte(reply_target, build_tunggakan_text())
        return True

    if pesan_lower in ("analisa kas", "analisis kas", "laporan ai"):
        send_fonnte(reply_target, build_ai_financial_analysis())
        return True

    if pesan_lower == "excel":
        xlsx_file = generate_excel_report()
        caption = "📊 *Laporan Keuangan Kelas 01SIFE006 (S1 – S8) Terbaru*"
        if PUBLIC_APP_URL:
            caption += f"\n🌐 Lihat online: {PUBLIC_APP_URL}"
        send_fonnte(reply_target, caption, file_path=xlsx_file)
        return True

    if pesan_lower in ("menu", "menu kas", "bantuan", "help"):
        send_fonnte(reply_target, build_menu_text())
        return True

    # 5. Input cepat shorthand Bendahara (1 baris atau multi-baris, mis. 'franda januari 10k')
    if is_admin:
        lines = [ln.strip() for ln in pesan.splitlines() if ln.strip()]
        results = []
        for ln in lines:
            matched_cmd, reply_txt = parse_natural_payment_line(ln, actor=pengirim_asli)
            if matched_cmd:
                results.append(reply_txt)
        if results:
            send_fonnte(reply_target, "\n\n".join(results))
            return True

        # 6. Fallback Gemini AI untuk kalimat bebas Bendahara (diam jika hanya obrolan biasa)
        ai_matched, ai_reply = parse_with_gemini_ai(pesan, actor=pengirim_asli)
        if ai_matched:
            send_fonnte(reply_target, ai_reply)
            return True

    return True
