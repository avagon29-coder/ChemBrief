# servidor principal flask preparado para deploy no render

import os
import io
from flask import Flask, render_template, request, send_file
from app.core.parser import parse_fds_pdf
from app.core.excel_builder import generate_chembrief_excel

app = Flask(__name__, template_folder="templates", static_folder="static")

# caminho para o modelo excel na raiz
MODELO_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "Folha Resumo Modelo.xlsx")

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        if "file" not in request.files:
            return "nenhum ficheiro enviado", 400
        
        file = request.files["file"]
        if file.filename == "":
            return "ficheiro invalido", 400

        if file and file.filename.endswith(".pdf"):
            # processa o pdf diretamente da memoria
            pdf_bytes = io.BytesIO(file.read())
            extracted_data = parse_fds_pdf(pdf_bytes)

            # gera o excel preenchido a partir do modelo
            excel_output = generate_chembrief_excel(MODELO_PATH, extracted_data)

            output_filename = f"ChemBrief_{extracted_data.get('produto', 'FDS')}.xlsx"

            return send_file(
                excel_output,
                as_attachment=True,
                download_name=output_filename,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))