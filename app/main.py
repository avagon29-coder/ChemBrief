# -*- coding: utf-8 -*-
"""
main.py
=======
rotas flask da aplicação chembrief.

fluxo:
  1. get  /            -> mostra a página de upload
  2. post /processar    -> recebe o pdf (upload), extrai os dados (parser.py),
                           injeta-os no modelo excel (excel_builder.py) e
                           devolve o ficheiro .xlsx gerado para download.

tudo é processado em memória (io.bytesio) — nenhum ficheiro temporário é
escrito em disco durante o processamento de um pedido.
"""

import io
import os
import re
import unicodedata
from datetime import datetime

from flask import (
    Flask, flash, redirect, render_template, request, send_file, url_for
)

from app.core import excel_builder, parser

# ---------------------------------------------------------------------------
# configuração
# ---------------------------------------------------------------------------

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATE_XLSX_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "templates", "Folha_Resumo_Model.xlsx"
)

ALLOWED_EXTENSIONS = {".pdf"}
MAX_CONTENT_LENGTH = 25 * 1024 * 1024  # 25 mb


def create_app():
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH
    # chave apenas para mensagens flash; não guarda dados sensíveis.
    app.secret_key = os.environ.get("CHEMBRIEF_SECRET_KEY", "chembrief-dev-key")

    @app.route("/", methods=["GET"])
    def index():
        return render_template("index.html")

    @app.route("/processar", methods=["POST"])
    def processar():
        uploaded_file = request.files.get("ficha_pdf")

        if uploaded_file is None or uploaded_file.filename == "":
            flash("Por favor selecione um ficheiro PDF antes de continuar.")
            return redirect(url_for("index"))

        _, ext = os.path.splitext(uploaded_file.filename)
        if ext.lower() not in ALLOWED_EXTENSIONS:
            flash("Formato inválido. Por favor carregue um ficheiro PDF (.pdf).")
            return redirect(url_for("index"))

        pdf_bytes = uploaded_file.read()
        if not pdf_bytes:
            flash("O ficheiro carregado está vazio.")
            return redirect(url_for("index"))

        try:
            dados = parser.analisar_pdf(pdf_bytes)
        except Exception as exc:  # noqa: ble001 — mostrar erro amigável ao utilizador
            flash(f"Não foi possível ler o PDF: {exc}")
            return redirect(url_for("index"))

        try:
            excel_bytes = excel_builder.build_excel(TEMPLATE_XLSX_PATH, dados)
        except Exception as exc:  # noqa: ble001
            flash(f"Não foi possível gerar o Excel: {exc}")
            return redirect(url_for("index"))

        download_name = _build_output_filename(uploaded_file.filename)

        return send_file(
            io.BytesIO(excel_bytes),
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return app


def _build_output_filename(original_pdf_name: str) -> str:
    """gera um nome de ficheiro de saída legível a partir do nome do pdf
    original, ex: 'chembrief_101203_sds_pt_pt_2026-08-26.xlsx'."""
    base = os.path.splitext(os.path.basename(original_pdf_name))[0]
    base = unicodedata.normalize("NFKD", base).encode("ascii", "ignore").decode("ascii")
    base = re.sub(r"[^A-Za-z0-9_\-]+", "_", base).strip("_")[:60] or "ficha"
    today = datetime.now().strftime("%Y-%m-%d")
    return f"FDS_{base}_{today}.xlsx"


# instância usada pelo gunicorn: `gunicorn app.main:app`
app = create_app()


if __name__ == "__main__":
    # execução local (também acionada pelo start.bat)
    app.run(host="0.0.0.0", port=5000, debug=True)
