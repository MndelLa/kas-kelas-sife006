import json
import os
from datetime import datetime, timedelta, timezone
from flask import Flask, jsonify, render_template_string, request, send_file

from kas_kelas_bot import (
    SEMESTERS_META,
    generate_excel_report,
    get_summary_data,
    handle_kas_kelas_webhook,
    init_kas_db,
)

app = Flask(__name__)
WIB = timezone(timedelta(hours=7))

try:
    init_kas_db()
    print("[KAS KELAS] Database siap.", flush=True)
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
  <div class="max-w-6xl mx-auto px-4 py-8">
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
        <p class="text-2xl font-bold text-sky-400 mt-1">Rp {{ "{:,}".format(summary.grand_in) }}</p>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <p class="text-slate-400 text-sm">Total Pengeluaran (S1–S8)</p>
        <p class="text-2xl font-bold text-amber-400 mt-1">Rp {{ "{:,}".format(summary.grand_out) }}</p>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <p class="text-slate-400 text-sm">Sisa Saldo Kas Saat Ini</p>
        <p class="text-2xl font-bold text-emerald-400 mt-1">Rp {{ "{:,}".format(summary.grand_balance) }}</p>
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
            <td class="px-4 py-3 text-right text-sky-300">Rp {{ "{:,}".format(s.kas_masuk) }}</td>
            <td class="px-4 py-3 text-right text-amber-300">Rp {{ "{:,}".format(s.pengeluaran) }}</td>
            <td class="px-4 py-3 text-right font-semibold text-emerald-300">Rp {{ "{:,}".format(s.selisih) }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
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
            <td class="px-4 py-2.5 text-right">Rp {{ "{:,}".format(e.harga_satuan) }}</td>
            <td class="px-4 py-2.5 text-right font-semibold text-amber-300">Rp {{ "{:,}".format(e.total_harga) }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
  </div>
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
