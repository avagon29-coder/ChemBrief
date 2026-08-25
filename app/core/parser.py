# extrai informacao estruturada de fichas de dados de seguranca (fds) em pdf

import re
import pdfplumber

def parse_fds_pdf(pdf_stream):
    """
    analisa o pdf da fds e extrai os campos necessarios para o excel.
    ignora protecao individual, simbolos/pictogramas e epi's conforme solicitado.
    """
    text = ""
    with pdfplumber.open(pdf_stream) as pdf:
        for page in pdf.pages:
            extracted = page.extract_text()
            if extracted:
                text += extracted + "\n"

    data = {
        "produto": "",
        "palavra_sinal": "",
        "data_ficha": "",
        "cas": "",
        "frases_h": [],
        "frases_p": [],
        "primeiros_socorros": {
            "geral": "",
            "inalacao": "",
            "pele": "",
            "olhos": "",
            "ingestao": ""
        },
        "incendios": {
            "meios": "",
            "perigos": "",
            "recomendacoes": ""
        },
        "derrame": {
            "ambientais": "",
            "limpeza": ""
        },
        "residuos": "",
        "manuseamento_armazenamento": ""
    }

    # extrai nome do produto
    prod_match = re.search(r"(?:Nome comercial|Nome do Produto):\s*(.*)", text, re.IGNORECASE)
    if prod_match:
        data["produto"] = prod_match.group(1).strip()

    # extrai palavra-sinal
    ps_match = re.search(r"Palavra-sinal:\s*(PERIGO|ATENÇÃO|ATENCAO)", text, re.IGNORECASE)
    if ps_match:
        data["palavra_sinal"] = ps_match.group(1).upper()

    # extrai data
    date_match = re.search(r"Data de (?:Revisão|Emissão|Imprensão):\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
    if date_match:
        data["data_ficha"] = date_match.group(1)

    # extrai numeros cas
    cas_matches = re.findall(r"\b\d{2,7}-\d{2}-\d\b", text)
    if cas_matches:
        data["cas"] = ", ".join(list(set(cas_matches)))

    # extrai frases h (seccao 2)
    h_matches = re.findall(r"(H\d{3}[a-zA-Z]?[:\s]+[^\n\.]+)", text)
    data["frases_h"] = list(set(h_matches))

    # extrai frases p (seccao 2 / 3)
    p_matches = re.findall(r"(P\d{3}[a-zA-Z\+\:]*[:\s]+[^\n\.]+)", text)
    data["frases_p"] = list(set(p_matches))

    # extrai medidas de primeiros socorros (seccao 4)
    inal_match = re.search(r"Em caso de inalação:(.*?)(?=Em caso de|Se entrar|4\.|5\.|\Z)", text, re.DOTALL | re.IGNORECASE)
    if inal_match:
        data["primeiros_socorros"]["inalacao"] = inal_match.group(1).strip().replace("\n", " ")

    pele_match = re.search(r"Em caso de contacto com a pele:(.*?)(?=Se entrar|Em caso de|4\.|5\.|\Z)", text, re.DOTALL | re.IGNORECASE)
    if pele_match:
        data["primeiros_socorros"]["pele"] = pele_match.group(1).strip().replace("\n", " ")

    olhos_match = re.search(r"Se entrar em contacto com os olhos:(.*?)(?=Em caso de|4\.|5\.|\Z)", text, re.DOTALL | re.IGNORECASE)
    if olhos_match:
        data["primeiros_socorros"]["olhos"] = olhos_match.group(1).strip().replace("\n", " ")

    ing_match = re.search(r"Em caso de ingestão:(.*?)(?=4\.|5\.|4\.2|\Z)", text, re.DOTALL | re.IGNORECASE)
    if ing_match:
        data["primeiros_socorros"]["ingestao"] = ing_match.group(1).strip().replace("\n", " ")

    # combate a incendios (seccao 5)
    meios_match = re.search(r"Meios adequados de extinção:(.*?)(?=Meios inadequados|5\.2|\Z)", text, re.DOTALL | re.IGNORECASE)
    if meios_match:
        data["incendios"]["meios"] = meios_match.group(1).strip().replace("\n", " ")

    perigos_match = re.search(r"Perigos específicos(.*?)(?=5\.3|\Z)", text, re.DOTALL | re.IGNORECASE)
    if perigos_match:
        data["incendios"]["perigos"] = perigos_match.group(1).strip().replace("\n", " ")

    # combate a derrame (seccao 6)
    amb_match = re.search(r"Precauções a nível ambiental:(.*?)(?=6\.3|\Z)", text, re.DOTALL | re.IGNORECASE)
    if amb_match:
        data["derrame"]["ambientais"] = amb_match.group(1).strip().replace("\n", " ")

    limp_match = re.search(r"Métodos de limpeza:(.*?)(?=6\.4|\Z)", text, re.DOTALL | re.IGNORECASE)
    if limp_match:
        data["derrame"]["limpeza"] = limp_match.group(1).strip().replace("\n", " ")

    # manuseamento e armazenamento (seccao 7)
    manus_match = re.search(r"7\.1 Precauções para um manuseamento seguro(.*?)(?=7\.2|\Z)", text, re.DOTALL | re.IGNORECASE)
    if manus_match:
        data["manuseamento_armazenamento"] = manus_match.group(1).strip().replace("\n", " ")

    # residuos (seccao 13)
    res_match = re.search(r"13\.1 Métodos de tratamento de resíduos(.*?)(?=14\.|\Z)", text, re.DOTALL | re.IGNORECASE)
    if res_match:
        data["residuos"] = res_match.group(1).strip().replace("\n", " ")

    return data