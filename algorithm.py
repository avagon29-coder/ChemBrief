import os
import re
import pandas as pd
import pdfplumber


def extract_fds_data(pdf_path):
    # funcao para extrair o texto de todas as paginas do pd

    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            extracted = page.extract_text()
            if extracted:
                text += extracted + "\n"

    # extração de campos basicos usando expressoes regulares
    nome_match = re.search(
        r"Nome (?:comercial|do Produto):\s*(.*)", text, re.IGNORECASE
    )
    palavra_match = re.search(
        r"Palavra-sinal:\s*(.*)", text, re.IGNORECASE
    )
    data_match = re.search(
        r"Data de Revisão:\s*(.*)", text, re.IGNORECASE
    )
    cas_match = re.search(
        r"N\.º CAS\s*[:\s]\s*([\d-]+)", text, re.IGNORECASE
    )

    nome_produto = nome_match.group(1).strip() if nome_match else "N/A"
    palavra_sinal = palavra_match.group(1).strip() if palavra_match else "N/A"
    data_ficha = data_match.group(1).strip() if data_match else "N/A"
    n_cas = cas_match.group(1).strip() if cas_match else "N/A"

    # captura de frases h (secçao 2)
    frases_h = re.findall(r"(H\d{3}[^\n]*)", text)
    # captura de frases p (secçao 2)
    frases_p = re.findall(r"(P\d{3}[^\n]*)", text)

    # capturar informacoes especificas para a ficha resumida
    # primeiros socorros
    inalacao = (
        re.search(r"Em caso de inalação[^\n]*:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(r"Em caso de inalação[^\n]*:\s*([^\n]*)", text, re.IGNORECASE)
        else "N/A"
    )
    pele = (
        re.search(
            r"Em caso de contacto com a pele:\s*([^\n]*)", text, re.IGNORECASE
        )
        .group(1)
        .strip()
        if re.search(
            r"Em caso de contacto com a pele:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )
    olhos = (
        re.search(
            r"Se entrar em contacto com os olhos:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        .group(1)
        .strip()
        if re.search(
            r"Se entrar em contacto com os olhos:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        else "N/A"
    )
    ingestao = (
        re.search(r"Em caso de ingestão:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(r"Em caso de ingestão:\s*([^\n]*)", text, re.IGNORECASE)
        else "N/A"
    )

    # combate a incendios
    meios_extincao = (
        re.search(
            r"Meios adequados de extinção:\s*([^\n]*)", text, re.IGNORECASE
        )
        .group(1)
        .strip()
        if re.search(
            r"Meios adequados de extinção:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )
    perigos_especiais = (
        re.search(
            r"Perigos específicos para combate a incêndios:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        .group(1)
        .strip()
        if re.search(
            r"Perigos específicos para combate a incêndios:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        else "N/A"
    )

    # derrames
    precaucoes_amb = (
        re.search(
            r"Precauções a nível ambiental:\s*([^\n]*)", text, re.IGNORECASE
        )
        .group(1)
        .strip()
        if re.search(
            r"Precauções a nível ambiental:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )
    metodos_limpeza = (
        re.search(r"Métodos de limpeza:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(r"Métodos de limpeza:\s*([^\n]*)", text, re.IGNORECASE)
        else "N/A"
    )

    # manuseamento e armazenamento
    manuseamento = (
        re.search(
            r"Informação para um manuseamento seguro:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        .group(1)
        .strip()
        if re.search(
            r"Informação para um manuseamento seguro:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        else "N/A"
    )
    armazenamento = (
        re.search(
            r"Requisitos para áreas de armazenagem[^\n]*:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        .group(1)
        .strip()
        if re.search(
            r"Requisitos para áreas de armazenagem[^\n]*:\s*([^\n]*)",
            text,
            re.IGNORECASE,
        )
        else "N/A"
    )

    # epis
    epi_ocular = (
        re.search(r"Proteção ocular/facial:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(
            r"Proteção ocular/facial:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )
    epi_mãos = (
        re.search(r"Proteção da pele/mãos:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(
            r"Proteção da pele/mãos:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )
    epi_corpo = (
        re.search(r"Proteção do corpo:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(r"Proteção do corpo:\s*([^\n]*)", text, re.IGNORECASE)
        else "N/A"
    )
    epi_respiratoria = (
        re.search(r"Proteção respiratória:\s*([^\n]*)", text, re.IGNORECASE)
        .group(1)
        .strip()
        if re.search(
            r"Proteção respiratória:\s*([^\n]*)", text, re.IGNORECASE
        )
        else "N/A"
    )

    return {
        "header": {
            "logo": "ChemBrief",
            "palavra_sinal": palavra_sinal,
            "nome_produto": nome_produto,
            "data_ficha": data_ficha,
            "n_cas": n_cas,
        },
        "frases_h": frases_h,
        "frases_p": frases_p,
        "socorros": {
            "emergencia": "112 / CIAV: +351 800 250 250",
            "inalacao": inalacao,
            "pele": pele,
            "olhos": olhos,
            "ingestao": ingestao,
        },
        "incendios": {
            "meios": meios_extincao,
            "perigos": perigos_especiais,
        },
        "derrames": {
            "ambientais": precaucoes_amb,
            "limpeza": metodos_limpeza,
        },
        "manuseamento": manuseamento,
        "armazenamento": armazenamento,
        "epis": [
            {"Tipo": "Proteção Ocular/Facial", "Descrição": epi_ocular},
            {"Tipo": "Proteção da Pele/Mãos", "Descrição": epi_mãos},
            {"Tipo": "Proteção do Corpo", "Descrição": epi_corpo},
            {"Tipo": "Proteção Respiratória", "Descrição": epi_respiratoria},
        ],
    }


def create_chembrief_excel(data, output_path):
    # criacao do ficheiro excel com as 5 abas especificadas
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        # 1. aba: ficha resumida
        ficha_data = [
            ["Programa / Logo", data["header"]["logo"]],
            ["Nome do Produto Química", data["header"]["nome_produto"]],
            ["Palavra-Sinal", data["header"]["palavra_sinal"]],
            ["Data da Ficha", data["header"]["data_ficha"]],
            ["Nº CAS", data["header"]["n_cas"]],
            ["", ""],
            [
                "ADVERTÊNCIAS DE PERIGO (FRASES H - SECÇÃO 2)",
                "\n".join(data["frases_h"]),
            ],
            [
                "RECOMENDAÇÕES DE PRUDÊNCIA (FRASES P - SECÇÃO 3)",
                "\n".join(data["frases_p"]),
            ],
            ["", ""],
            ["PRIMEIROS SOCORROS", ""],
            ["Emergência", data["socorros"]["emergencia"]],
            ["Inalação", data["socorros"]["inalacao"]],
            ["Pele", data["socorros"]["pele"]],
            ["Olhos", data["socorros"]["olhos"]],
            ["Ingestão", data["socorros"]["ingestao"]],
            ["", ""],
            ["COMBATE A INCÊNDIOS", ""],
            ["Meios de Extinção", data["incendios"]["meios"]],
            ["Perigos Especiais", data["incendios"]["perigos"]],
            ["", ""],
            ["MEDIDAS EM CASO DE DERRAME", ""],
            ["Precauções Ambientais", data["derrames"]["ambientais"]],
            ["Métodos e Limpeza", data["derrames"]["limpeza"]],
            ["", ""],
            ["TRATAMENTO E ELIMINAÇÃO DE RESÍDUOS", "Conforme a Secção 13"],
            ["", ""],
            ["MANUSEAMENTO E ARMAZENAMENTO", ""],
            ["Manuseamento", data["manuseamento"]],
            ["Armazenamento", data["armazenamento"]],
        ]
        df_ficha = pd.DataFrame(ficha_data, columns=["Campo", "Informação"])
        df_ficha.to_excel(writer, sheet_name="Ficha resumida", index=False)

        # 2. aba: frases h
        df_h = pd.DataFrame(data["frases_h"], columns=["Frases H"])
        df_h.to_excel(writer, sheet_name="FRASES H", index=False)

        # 3. aba: frases p
        df_p = pd.DataFrame(data["frases_p"], columns=["Frases P"])
        df_p.to_excel(writer, sheet_name="FRASES P", index=False)

        # 4. aba: símbolos (pictogramas)
        # espaço reservado para insercao manual ou automatica de imagens de pictogramas
        df_simbolos = pd.DataFrame(
            [
                ["Símbolo / Pictograma", "Descrição"],
                ["Corrosivo", "Provoca queimaduras na pele e lesões graves"],
            ]
        )
        df_simbolos.to_excel(
            writer, sheet_name="SÍMBOLOS", index=False, header=False
        )

        # 5. aba: epi's
        df_epis = pd.DataFrame(data["epis"])
        df_epis.to_excel(writer, sheet_name="EPI'S", index=False)


# execucao do script para um ficheiro pdf
pdf_filename = "ficha_tecnica_produto_quimico.pdf"
excel_filename = "ChemBrief_Resumo.xlsx"

if os.path.exists(pdf_filename):
    extracted_info = extract_fds_data(pdf_filename)
    create_chembrief_excel(extracted_info, excel_filename)
    print(f"Ficheiro Excel '{excel_filename}' gerado com sucesso!")