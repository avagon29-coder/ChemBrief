# preenche o modelo excel existente mantendo toda a formatacao original

import io
import openpyxl

def generate_chembrief_excel(template_path, extracted_data):
    """
    carrega o modelo excel existente e injeta os dados extraidos do pdf.
    cumpre as exclusoes: nao preenche protecao individual, simbolos nem epi's.
    retorna um buffer bytesio pronto para download.
    """
    wb = openpyxl.load_workbook(template_path)

    # 1. preenchimento da aba "Ficha resumida"
    if "Ficha resumida" in wb.sheetnames:
        ws = wb["Ficha resumida"]

        # cabecalho
        ws["B2"] = extracted_data.get("palavra_sinal", "")
        ws["B3"] = extracted_data.get("produto", "")
        ws["B4"] = extracted_data.get("data_ficha", "")
        ws["B5"] = extracted_data.get("cas", "")

        # listas h e p resumidas
        ws["B7"] = "\n".join(extracted_data.get("frases_h", []))
        ws["B8"] = "\n".join(extracted_data.get("frases_p", []))

        # nota: protecao individual e excluida (deixada intacta ou vazia)

        # primeiros socorros
        socorros = extracted_data.get("primeiros_socorros", {})
        ws["B11"] = f"Inalação: {socorros.get('inalacao', '')}\nPele: {socorros.get('pele', '')}\nOlhos: {socorros.get('olhos', '')}\nIngestão: {socorros.get('ingestao', '')}"

        # combate a incendios
        inc = extracted_data.get("incendios", {})
        ws["B13"] = f"Meios Extinção: {inc.get('meios', '')}\nPerigos: {inc.get('perigos', '')}"

        # derrame
        der = extracted_data.get("derrame", {})
        ws["B15"] = f"Ambientais: {der.get('ambientais', '')}\nLimpeza: {der.get('limpeza', '')}"

        # residuos e manuseamento
        ws["B17"] = extracted_data.get("residuos", "")
        ws["B19"] = extracted_data.get("manuseamento_armazenamento", "")

    # 2. preenchimento da aba "FRASES H"
    if "FRASES H" in wb.sheetnames:
        ws_h = wb["FRASES H"]
        for idx, frase in enumerate(extracted_data.get("frases_h", []), start=2):
            ws_h[f"A{idx}"] = frase

    # 3. preenchimento da aba "FRASES P"
    if "FRASES P" in wb.sheetnames:
        ws_p = wb["FRASES P"]
        for idx, frase in enumerate(extracted_data.get("frases_p", []), start=2):
            ws_p[f"A{idx}"] = frase

    # abas "SÍMBOLOS" e "EPI'S" sao mantidas intactas/vazias conforme requisito

    # guardar ficheiro num buffer de memoria
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output