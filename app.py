# app.py
# aplicação flask do chembrief.
# recebe um pdf de ficha de dados de segurança (fds), extrai a informação
# relevante e preenche o template de excel "folha_resumo_modelo.xlsx",
# devolvendo o ficheiro final para download. pronta para deploy no render.

import io
import os
import traceback

from flask import Flask, render_template, request, send_file, flash, redirect, url_for

import extractor
import excel_filler

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "chembrief-dev-key")

MAX_CONTENT_LENGTH = 20 * 1024 * 1024  # 20 mb
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

LOGO_PATH = os.path.join(app.root_path, "static", "logo_chembrief.png")


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/process", methods=["POST"])
def process():
    uploaded = request.files.get("fds_pdf")

    if not uploaded or uploaded.filename == "":
        flash("por favor, seleciona um ficheiro pdf antes de continuar.")
        return redirect(url_for("index"))

    if not uploaded.filename.lower().endswith(".pdf"):
        flash("o ficheiro tem de estar em formato pdf.")
        return redirect(url_for("index"))

    try:
        pdf_stream = io.BytesIO(uploaded.read())
        dados = extractor.extract_all(pdf_stream)

        logo = LOGO_PATH if os.path.exists(LOGO_PATH) else None
        excel_buffer = excel_filler.build_excel(dados, logo_path=logo)

        nome_produto = (dados.get("nome_produto") or "produto").strip()
        nome_ficheiro_seguro = "".join(
            c for c in nome_produto if c.isalnum() or c in (" ", "_", "-")
        ).strip().replace(" ", "_") or "produto"

        download_name = f"ChemBrief_{nome_ficheiro_seguro}.xlsx"

        return send_file(
            excel_buffer,
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception:
        # em caso de erro inesperado, não expor o stack trace ao utilizador,
        # mas registá-lo na consola do servidor para diagnóstico.
        print(traceback.format_exc())
        flash("ocorreu um erro ao processar o pdf. verifica se o ficheiro é uma fds válida e tenta novamente.")
        return redirect(url_for("index"))


@app.errorhandler(413)
def too_large(e):
    flash("o ficheiro é demasiado grande (limite de 20 mb).")
    return redirect(url_for("index"))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
