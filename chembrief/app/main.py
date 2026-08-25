"""
ChemBrief - main.py
Servidor Flask: recebe upload de PDF (FDS/SDS), extrai os dados e devolve
um ficheiro Excel (.xlsx) com 5 folhas resumidas.
"""

import os
import uuid
import traceback
from flask import Flask, request, jsonify, send_file, render_template

from core.parser import parse_fds
from core.excel_builder import build_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "..", "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "..", "outputs")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB por ficheiro


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/process", methods=["POST"])
def process():
    if "file" not in request.files:
        return jsonify({"error": "Nenhum ficheiro enviado."}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "Nenhum ficheiro selecionado."}), 400
    if not file.filename.lower().endswith(".pdf"):
        return jsonify({"error": "O ficheiro tem de ser um PDF."}), 400

    job_id = uuid.uuid4().hex[:12]
    in_path = os.path.join(UPLOAD_DIR, f"{job_id}.pdf")
    file.save(in_path)

    try:
        data = parse_fds(in_path)
        nome_produto = (data["header"].get("nome_produto") or "ficha").strip()
        safe_name = "".join(c for c in nome_produto if c.isalnum() or c in (" ", "-", "_")).strip()
        safe_name = safe_name.replace(" ", "_")[:60] or "ficha"
        out_filename = f"ChemBrief_{safe_name}.xlsx"
        out_path = os.path.join(OUTPUT_DIR, f"{job_id}.xlsx")

        build_workbook(data, out_path)

        return jsonify({
            "job_id": job_id,
            "download_filename": out_filename,
            "preview": {
                "nome_produto": data["header"].get("nome_produto"),
                "palavra_sinal": data["header"].get("palavra_sinal"),
                "data_ficha": data["header"].get("data_ficha"),
                "cas_principal": data["header"].get("cas_principal"),
                "n_frases_h": len(data["frases_h"]),
                "n_frases_p": len(data["frases_p"]),
                "n_pictogramas": len(data["pictogramas"]),
                "n_epis": len(data["epis"]),
                "pictogramas": [p["codigo"] for p in data["pictogramas"]],
            },
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Falha ao processar o PDF: {e}"}), 500
    finally:
        if os.path.exists(in_path):
            os.remove(in_path)


@app.route("/api/download/<job_id>")
def download(job_id):
    filename = request.args.get("filename", "ChemBrief.xlsx")
    out_path = os.path.join(OUTPUT_DIR, f"{job_id}.xlsx")
    if not os.path.exists(out_path):
        return jsonify({"error": "Ficheiro não encontrado ou expirado."}), 404
    return send_file(
        out_path,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
