import os
from flask import Flask, jsonify, render_template, request, send_file
from dotenv import load_dotenv
from kas_kelas_bot import (
    generate_excel_report,
    get_summary_data,
    handle_kas_kelas_webhook,
    init_kas_db,
)

load_dotenv()

app = Flask(__name__, template_folder="templates")
init_kas_db()


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "kas-kelas-01sife006"}), 200


@app.route("/api/summary", methods=["GET"])
def api_summary():
    try:
        return jsonify(get_summary_data()), 200
    except Exception as exc:
        return jsonify({"error": str(exc)}), 500


@app.route("/download/excel", methods=["GET"])
def download_excel():
    try:
        out_path = generate_excel_report("/tmp/Laporan_Keuangan_01SIFE006_S1-S8.xlsx")
        return send_file(
            out_path,
            as_attachment=True,
            download_name="Laporan_Keuangan_01SIFE006_S1-S8.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as exc:
        return jsonify({"error": str(exc)}), 500


@app.route("/webhook", methods=["POST"])
def webhook():
    data = request.get_json(force=True, silent=True) or request.form.to_dict()
    try:
        handled = handle_kas_kelas_webhook(data)
        return jsonify({"status": "ok", "handled": handled}), 200
    except Exception as exc:
        print(f"[KAS KELAS WEBHOOK ERROR] {exc}", flush=True)
        return jsonify({"status": "error", "error": str(exc)}), 500


if __name__ == "__main__":
    port = int(os.getenv("PORT", "5000"))
    app.run(host="0.0.0.0", port=port)
