"""
ChemBrief - parser.py
Extrai dados estruturados de uma Ficha de Dados de Segurança (FDS/SDS) em PDF,
seguindo o formato REACH/CLP (16 secções).

A extração é baseada em texto (pdfplumber) + regras (regex) construídas à volta
dos cabeçalhos "SECÇÃO N: ..." que são padronizados pelo Regulamento (CE) 1907/2006.
"""

import re
import pdfplumber

SECTION_TITLES = {
    1: "IDENTIFICAÇÃO DA SUBSTÂNCIA/MISTURA E DA SOCIEDADE/EMPRESA",
    2: "IDENTIFICAÇÃO DOS PERIGOS",
    3: "COMPOSIÇÃO/INFORMAÇÃO SOBRE OS COMPONENTES",
    4: "MEDIDAS DE PRIMEIROS SOCORROS",
    5: "MEDIDAS DE COMBATE A INCÊNDIOS",
    6: "MEDIDAS EM CASO DE FUGA ACIDENTAL",
    7: "MANUSEAMENTO E ARMAZENAGEM",
    8: "CONTROLO DA EXPOSIÇÃO/PROTEÇÃO INDIVIDUAL",
    9: "PROPRIEDADES FÍSICO-QUÍMICAS",
    10: "ESTABILIDADE E REATIVIDADE",
    11: "INFORMAÇÃO TOXICOLÓGICA",
    12: "INFORMAÇÃO ECOLÓGICA",
    13: "CONSIDERAÇÕES RELATIVAS À ELIMINAÇÃO",
    14: "INFORMAÇÕES RELATIVAS AO TRANSPORTE",
    15: "INFORMAÇÃO SOBRE A REGULAMENTAÇÃO",
    16: "OUTRAS INFORMAÇÕES",
}

# Mapeia frases H -> pictograma GHS (aproximação pelas classes de perigo mais comuns)
H_TO_PICTOGRAM = {
    "H200": "GHS01", "H201": "GHS01", "H202": "GHS01", "H203": "GHS01",
    "H220": "GHS02", "H221": "GHS02", "H222": "GHS02", "H223": "GHS02", "H224": "GHS02",
    "H225": "GHS02", "H226": "GHS02", "H228": "GHS02",
    "H270": "GHS03", "H271": "GHS03", "H272": "GHS03",
    "H280": "GHS04", "H281": "GHS04",
    "H290": "GHS05",
    "H314": "GHS05",
    "H318": "GHS05",
    "H302": "GHS07", "H312": "GHS07", "H315": "GHS07", "H319": "GHS07",
    "H332": "GHS07", "H335": "GHS07", "H317": "GHS07", "H336": "GHS07",
    "H304": "GHS08",
    "H340": "GHS08", "H341": "GHS08", "H350": "GHS08", "H351": "GHS08",
    "H360": "GHS08", "H361": "GHS08", "H370": "GHS08", "H371": "GHS08",
    "H372": "GHS08", "H373": "GHS08", "H334": "GHS08",
    "H400": "GHS09", "H410": "GHS09", "H411": "GHS09", "H412": "GHS09", "H413": "GHS09",
    "H300": "GHS06", "H310": "GHS06", "H330": "GHS06",
}

PICTOGRAM_NAMES = {
    "GHS01": "Explosivo",
    "GHS02": "Inflamável",
    "GHS03": "Comburente",
    "GHS04": "Gás sob Pressão",
    "GHS05": "Corrosivo",
    "GHS06": "Tóxico",
    "GHS07": "Nocivo / Irritante",
    "GHS08": "Perigoso para a Saúde",
    "GHS09": "Perigoso para o Ambiente",
}


def extract_text(pdf_path: str) -> str:
    """Extrai todo o texto do PDF, página a página."""
    chunks = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            chunks.append(t)
    return "\n".join(chunks)


def split_sections(text: str) -> dict:
    """Divide o texto completo em blocos por secção (1-16).

    Usa apenas cabeçalhos reais em maiúsculas ("SECÇÃO N:") para evitar
    apanhar referências cruzadas no meio do texto (ex: "ver Secção 8").
    Exige também que os números apareçam em sequência crescente (1..16),
    o que filtra falsos positivos residuais.
    """
    pattern = re.compile(r"SEC[ÇC][ÃA]O\s+(\d{1,2})\s*:\s*")
    candidates = [(int(m.group(1)), m.start(), m.end()) for m in pattern.finditer(text)]

    # mantém apenas números que seguem uma sequência crescente plausível (1..16)
    filtered = []
    expected = 1
    for num, start, end in candidates:
        if num == expected and num <= 16:
            filtered.append((num, start, end))
            expected += 1

    sections = {}
    for i, (num, start, end) in enumerate(filtered):
        content_start = end
        content_end = filtered[i + 1][1] if i + 1 < len(filtered) else len(text)
        sections[num] = text[content_start:content_end].strip()
    return sections


def _find(pattern, text, flags=re.IGNORECASE, group=1, default=""):
    m = re.search(pattern, text, flags)
    return m.group(group).strip() if m else default


FOOTER_PATTERN = re.compile(r"\S+.*?-\s*Ficha de Dados de Segurança\s*P[áa]gina\s*\d+\s*de\s*\d+\s*")


def _clean_block(s: str) -> str:
    """Remove numeração de subsecção redundante e normaliza espaços/linhas."""
    s = re.sub(r"\n{2,}", "\n", s)
    return s.strip()


def _clean_text(s: str) -> str:
    """Remove rodapés de página e normaliza espaços/quebras de linha num texto extraído."""
    if not s:
        return s
    s = FOOTER_PATTERN.sub(" ", s)
    s = re.sub(r"\s*\n\s*", " ", s)
    s = re.sub(r"\s{2,}", " ", s)
    return s.strip()


def parse_header(full_text: str) -> dict:
    nome = _find(r"Nome\s+comercial:\s*(.+)", full_text)
    if not nome:
        nome = _find(r"Nome\s+do\s+Produto:\s*(.+)", full_text)
    data_ficha = _find(r"Data\s+de\s+Revis[ãa]o:\s*([\d/\.\-]+)", full_text)
    codigo = _find(r"C[óo]digo\s+do\s+Produto:\s*(\S+)", full_text)
    versao = _find(r"Vers[ãa]o:\s*([^\n]+)", full_text)
    return {
        "nome_produto": nome,
        "codigo_produto": codigo,
        "data_ficha": data_ficha,
        "versao": versao,
    }


def parse_signal_word(sec2: str) -> str:
    return _find(r"Palavra[- ]sinal:\s*([A-ZÀ-Ú]+)", sec2)


def parse_h_phrases(full_text: str, sec2: str) -> list:
    """Extrai as frases H da secção 2 (rótulo) e completa com o texto integral (secção 16)."""
    codes_in_order = []
    seen = set()
    for m in re.finditer(r"\bH(\d{3})\b", sec2):
        code = "H" + m.group(1)
        if code not in seen:
            seen.add(code)
            codes_in_order.append(code)

    # Texto integral de cada frase H (normalmente na secção 16, mas cai-se
    # para qualquer ocorrência "H314: texto" em todo o documento).
    full_texts = {}
    for m in re.finditer(r"\bH(\d{3})\s*[:\-]\s*([^\n]+)", full_text):
        code = "H" + m.group(1)
        phrase = m.group(2).strip().rstrip(".")
        if code not in full_texts:
            full_texts[code] = phrase

    rows = []
    for code in codes_in_order:
        rows.append({
            "codigo": code,
            "descricao": full_texts.get(code, ""),
            "pictograma": H_TO_PICTOGRAM.get(code, ""),
        })
    return rows


def parse_p_phrases(sec2: str) -> list:
    """Extrai as frases/recomendações P (secção 2.2)."""
    rows = []
    # Formato: • P260: texto   ou combinadas • P301+P330+P331: texto
    # (uma linha de continuação sem "•" à frente pertence à mesma frase)
    for m in re.finditer(
        r"[•]\s*((?:P\d{3}\+?)+)\s*[:\-]\s*([^\n]+(?:\n(?!\s*[•]|Componentes|SEC[ÇC][ÃA]O)[^\n]+)*)",
        sec2,
    ):
        codigo = m.group(1).strip()
        descricao = re.sub(r"\s+", " ", m.group(2)).strip()
        rows.append({"codigo": codigo, "descricao": descricao})
    return rows


def parse_pictograms(h_rows: list) -> list:
    """Deduz os pictogramas GHS aplicáveis a partir das frases H identificadas."""
    seen = {}
    for row in h_rows:
        pic = row["pictograma"]
        if pic and pic not in seen:
            seen[pic] = {
                "codigo": pic,
                "nome": PICTOGRAM_NAMES.get(pic, pic),
                "frases_h_associadas": [row["codigo"]],
            }
        elif pic:
            seen[pic]["frases_h_associadas"].append(row["codigo"])
    return list(seen.values())


def parse_epis(sec8: str) -> list:
    """Extrai o equipamento de proteção individual (secção 8.2)."""
    stop_words = r"Prote[çc][ãa]o|Controlo|NOVACLEAN|SEC[ÇC][ÃA]O"
    epi_map = [
        ("Proteção ocular/facial", rf"Prote[çc][ãa]o\s+ocular/facial:\s*([^\n]+(?:\n(?!\s*(?:{stop_words}))[^\n]+)*)"),
        ("Proteção da pele/mãos", rf"Prote[çc][ãa]o\s+da\s+pele/m[ãa]os:\s*([^\n]+(?:\n(?!\s*(?:{stop_words}))[^\n]+)*)"),
        ("Proteção do corpo", rf"Prote[çc][ãa]o\s+do\s+corpo:\s*([^\n]+(?:\n(?!\s*(?:{stop_words}))[^\n]+)*)"),
        ("Proteção respiratória", rf"Prote[çc][ãa]o\s+respirat[óo]ria:\s*([^\n]+(?:\n(?!\s*(?:{stop_words}))[^\n]+)*)"),
    ]
    rows = []
    for label, pattern in epi_map:
        val = _find(pattern, sec8)
        if val:
            # remove qualquer bullet seguinte que tenha escapado (defesa extra)
            val = re.split(r"\s*•\s*Prote[çc][ãa]o", val)[0]
            rows.append({"tipo": label, "descricao": re.sub(r"\s+", " ", val).strip()})
    return rows


def parse_first_aid(sec4: str) -> dict:
    return {
        "inalacao": _clean_text(_find(r"Em\s+caso\s+de\s+inala[çc][ãa]o[^:]*:\s*([^\n]+(?:\n(?!Em\s+caso|Se\s+entrar|4\.2|4\.3)[^\n]+)*)", sec4)),
        "pele": _clean_text(_find(r"Em\s+caso\s+de\s+contacto\s+com\s+a\s+pele:\s*([^\n]+(?:\n(?!Se\s+entrar|Em\s+caso|4\.2|4\.3)[^\n]+)*)", sec4)),
        "olhos": _clean_text(_find(r"(?:Se\s+entrar\s+em\s+contacto\s+com\s+os\s+olhos|Em\s+caso\s+de\s+contacto\s+com\s+os\s+olhos):\s*([^\n]+(?:\n(?!Em\s+caso|4\.2|4\.3)[^\n]+)*)", sec4)),
        "ingestao": _clean_text(_find(r"Em\s+caso\s+de\s+ingest[ãa]o:\s*([^\n]+(?:\n(?!4\.2|4\.3)[^\n]+)*)", sec4)),
    }


def parse_fire_fighting(sec5: str) -> dict:
    return {
        "meios_extincao": _clean_text(_find(r"Meios\s+adequados\s+de\s+extin[çc][ãa]o:\s*([^\n]+(?:\n(?!Meios\s+inadequados|5\.2)[^\n]+)*)", sec5)),
        "perigos_especiais": _clean_text(_find(r"Perigos\s+espec[íi]ficos\s+para\s+combate\s+a\s+inc[êe]ndios:\s*([^\n]+(?:\n(?!5\.3)[^\n]+)*)", sec5)),
        "recomendacoes": _clean_text(_find(r"Equipamento\s+especial\s+de\s+prote[çc][ãa]o\s+a\s+utilizar:\s*([^\n]+(?:\n(?!Informa[çc][õo]es)[^\n]+)*)", sec5)),
    }


def parse_spill(sec6: str) -> dict:
    return {
        "precaucoes_ambientais": _clean_text(_find(r"Precau[çc][õo]es\s+a\s+n[íi]vel\s+ambiental:\s*([^\n]+(?:\n(?!6\.3)[^\n]+)*)", sec6)),
        "confinamento_limpeza": _clean_text(_find(r"M[ée]todos\s+de\s+limpeza:\s*([^\n]+(?:\n(?!6\.4)[^\n]+)*)", sec6)),
    }


def parse_waste(sec13: str) -> str:
    return _clean_text(_find(r"Produto/Res[íi]duos:\s*([^\n]+(?:\n(?!C[óo]digo\s+do\s+Cat[áa]logo|Embalagens)[^\n]+)*)", sec13))


def parse_handling_storage(sec7: str) -> dict:
    return {
        "manuseamento": _clean_text(_find(r"Informa[çc][ãa]o\s+para\s+um\s+manuseamento\s+seguro:\s*([^\n]+(?:\n(?!Orienta[çc][ãa]o|Medidas)[^\n]+)*)", sec7)),
        "armazenagem": _clean_text(_find(r"Requisitos\s+para\s+[áa]reas\s+de\s+armazenagem\s+e\s+recipientes:\s*([^\n]+(?:\n(?!Informa[çc][õo]es\s+suplementares|Temperatura)[^\n]+)*)", sec7)),
    }


def parse_cas_numbers(sec3: str) -> list:
    """Extrai a lista de números CAS presentes na tabela de composição."""
    return re.findall(r"\b(\d{2,7}-\d{2}-\d)\b", sec3)


def parse_fds(pdf_path: str) -> dict:
    """Ponto de entrada principal: recebe o caminho de um PDF e devolve um dict estruturado."""
    full_text = extract_text(pdf_path)
    sections = split_sections(full_text)

    sec2 = sections.get(2, "")
    sec3 = sections.get(3, "")
    sec4 = sections.get(4, "")
    sec5 = sections.get(5, "")
    sec6 = sections.get(6, "")
    sec7 = sections.get(7, "")
    sec8 = sections.get(8, "")
    sec13 = sections.get(13, "")

    header = parse_header(full_text)
    h_rows = parse_h_phrases(full_text, sec2)
    p_rows = parse_p_phrases(sec2)
    pictograms = parse_pictograms(h_rows)
    epis = parse_epis(sec8)
    cas_list = parse_cas_numbers(sec3)

    data = {
        "header": {
            **header,
            "palavra_sinal": parse_signal_word(sec2),
            "cas_principal": cas_list[0] if cas_list else "",
            "cas_todos": cas_list,
        },
        "frases_h": h_rows,
        "frases_p": p_rows,
        "pictogramas": pictograms,
        "epis": epis,
        "primeiros_socorros": parse_first_aid(sec4),
        "combate_incendios": parse_fire_fighting(sec5),
        "derrame": parse_spill(sec6),
        "residuos": parse_waste(sec13),
        "manuseamento_armazenagem": parse_handling_storage(sec7),
        "raw_sections": sections,
    }
    return data


if __name__ == "__main__":
    import sys
    import json
    path = sys.argv[1] if len(sys.argv) > 1 else "/mnt/user-data/uploads/ficha_tecnica_produto_quimico.pdf"
    result = parse_fds(path)
    result.pop("raw_sections", None)
    print(json.dumps(result, indent=2, ensure_ascii=False))
