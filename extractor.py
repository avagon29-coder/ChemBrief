# extractor.py
# lê o texto de uma ficha de dados de segurança (fds) em pdf e extrai
# os campos necessários para preencher o template de excel do chembrief.
# a extração é baseada em regex ancoradas na estrutura-padrão das fds
# portuguesas segundo o regulamento (ce) n.º 1907/2006 (reach) / clp.
# como o formato pode variar ligeiramente entre fornecedores, todos os
# campos têm fallback para string vazia em vez de rebentar o processo.

import re
import pdfplumber


# ---------------------------------------------------------------------
# leitura do pdf
# ---------------------------------------------------------------------

def read_pdf_text(file_stream):
    """extrai todo o texto de um pdf (file-like object) numa única string."""
    text_parts = []
    with pdfplumber.open(file_stream) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            text_parts.append(page_text)
    return "\n".join(text_parts)


# ---------------------------------------------------------------------
# funções auxiliares de limpeza
# ---------------------------------------------------------------------

# remove as linhas de rodapé tipo "NOME DO PRODUTO - Ficha de Dados de
# Segurança Página X de Y" que o pdfplumber intercala no meio do texto.
_FOOTER_RE = re.compile(r"[^\n]*Ficha de Dados de Segurança\s*Página\s*\d+\s*de\s*\d+[^\n]*")


def _clean(text):
    if not text:
        return ""
    text = _FOOTER_RE.sub(" ", text)
    text = text.replace("•", " ").replace("\u2022", " ")
    text = re.sub(r"\s*\n\s*", " ", text)   # junta quebras de linha
    text = re.sub(r"\s{2,}", " ", text)     # colapsa espaços repetidos
    return text.strip(" .;") + "." if text.strip() else ""


def _find(pattern, text, group=1, flags=re.IGNORECASE | re.DOTALL):
    m = re.search(pattern, text, flags)
    return m.group(group).strip() if m else ""


# ---------------------------------------------------------------------
# campos do cabeçalho
# ---------------------------------------------------------------------

def extract_nome_produto(text):
    nome = _find(r"Nome comercial:\s*(.+?)(?:\(|\n)", text)
    if not nome:
        nome = _find(r"Nome do Produto:\s*(.+?)\n", text)
    return nome.strip()


def extract_data_revisao(text):
    return _find(r"Data de Revisão:\s*([\d/.\-]+)", text)


def extract_palavra_sinal(text):
    sinal = _find(r"Palavra[\-\s]?sinal:\s*([A-ZÀ-Ö À-Ú]+)", text)
    return sinal.strip().upper()


def extract_cas_numbers(text):
    """procura a tabela da secção 3 e devolve todos os n.º cas encontrados,
    separados por vírgula, sem duplicados e mantendo a ordem de aparição."""
    sec3 = _find(r"SECÇÃO 3[:.](.+?)SECÇÃO 4", text)
    source = sec3 if sec3 else text
    cas_list = re.findall(r"\b\d{2,7}-\d{2}-\d\b", source)
    seen = []
    for cas in cas_list:
        if cas not in seen:
            seen.append(cas)
    return ", ".join(seen)


# ---------------------------------------------------------------------
# secção 2 — frases h e p
# ---------------------------------------------------------------------

def extract_frases_h_rotulo(text):
    """frases h tal como aparecem no rótulo (secção 2.2) — as que
    efetivamente constam da etiqueta do produto."""
    bloco = _find(r"Advertências de perigo \(Frases H\):(.+?)Recomendações de prudência", text)
    return _parse_code_text_pairs(bloco, r"H\d{3}(?:\+H\d{3})*")


def extract_frases_h_classificacao(text):
    """frases h da classificação completa (secção 2.1) — usada na folha
    'frases h' do excel, que pode incluir códigos adicionais face ao rótulo."""
    bloco = _find(r"Classificação de acordo com o Regulamento.*?\[CLP\]:(.+?)2\.2", text)
    return _parse_code_text_pairs(bloco, r"H\d{3}(?:\+H\d{3})*", separator="—")


def extract_frases_p(text):
    bloco = _find(r"Recomendações de prudência \(Frases P\):(.+?)Componentes determinantes", text)
    return _parse_code_text_pairs(bloco, r"P\d{3}(?:\+P\d{3})*")


def _parse_code_text_pairs(bloco, code_pattern, separator=":"):
    """recebe um bloco de texto marcado por bullets ('• ...') em que cada
    bullet contém um código (ex: H314 ou P301+P330+P331) seguido de ':' e a
    respetiva descrição, e devolve uma lista de tuplos (codigo, texto).
    cada bullet é tratado isoladamente para evitar que códigos compostos
    (ex: P301+P330+P331) sejam repartidos incorretamente."""
    if not bloco:
        return []
    fragments = re.split(r"[•\u2022]", bloco)
    results = []
    for frag in fragments:
        frag = frag.strip()
        if not frag:
            continue
        m = re.search(r"(" + code_pattern + r")\s*:\s*(.+)", frag, re.DOTALL)
        if m:
            code = m.group(1).strip()
            desc = _clean(m.group(2))
            if code and desc:
                results.append((code, desc))
    return results


# ---------------------------------------------------------------------
# secção 4 — primeiros socorros
# ---------------------------------------------------------------------

def extract_primeiros_socorros(text):
    sec4 = _find(r"SECÇÃO 4[:.](.+?)SECÇÃO 5", text)
    campos = {
        "recomendacao_geral": _find(r"Recomendação geral:\s*(.+?)Em caso de inalação", sec4),
        "inalacao": _find(r"Em caso de inalação[^:]*:\s*(.+?)Em caso de contacto com a pele", sec4),
        "pele": _find(r"Em caso de contacto com a pele:\s*(.+?)Se entrar em contacto com os olhos", sec4),
        "olhos": _find(r"Se entrar em contacto com os olhos:\s*(.+?)Em caso de ingestão", sec4),
        "ingestao": _find(r"Em caso de ingestão:\s*(.+?)(?:4\.2|$)", sec4),
        "sintomas": _find(r"4\.2[^\n]*\n?(.+?)(?:4\.3|$)", sec4),
        "indicacoes_medicas": _find(r"4\.3[^\n]*\n?(.+?)$", sec4),
    }
    return {k: _clean(v) for k, v in campos.items()}


# ---------------------------------------------------------------------
# secção 5 — combate a incêndios
# ---------------------------------------------------------------------

def extract_combate_incendios(text):
    sec5 = _find(r"SECÇÃO 5[:.](.+?)SECÇÃO 6", text)

    adequados = _find(r"Meios adequados de extinção:\s*(.+?)Meios inadequados", sec5)
    inadequados = _find(r"Meios inadequados de extinção:\s*(.+?)(?:5\.2|$)", sec5)
    meios = _clean(adequados)
    if inadequados:
        meios = (meios + " Meios inadequados: " + _clean(inadequados)).strip()

    perigos = _clean(_find(r"Perigos específicos para combate a incêndios:\s*(.+?)(?:5\.3|$)", sec5))

    equipamento = _find(r"Equipamento especial de proteção a utilizar:\s*(.+?)Informações adicionais", sec5)
    info_adic = _find(r"Informações adicionais:\s*(.+?)$", sec5)
    recomendacoes = _clean(equipamento)
    if info_adic:
        recomendacoes = (recomendacoes + " " + _clean(info_adic)).strip()

    return {
        "meios_extincao": meios,
        "perigos_especiais": perigos,
        "recomendacoes": recomendacoes,
    }


# ---------------------------------------------------------------------
# secção 6 — fuga acidental / derrame
# ---------------------------------------------------------------------

def extract_derrame(text):
    sec6 = _find(r"SECÇÃO 6[:.](.+?)SECÇÃO 7", text)
    ambientais = _find(r"Precauções a nível ambiental:\s*(.+?)6\.3", sec6)
    limpeza = _find(r"Métodos de limpeza:\s*(.+?)(?:6\.4|$)", sec6)
    return {
        "precaucoes_ambientais": _clean(ambientais),
        "metodos_limpeza": _clean(limpeza),
    }


# ---------------------------------------------------------------------
# secção 7 — manuseamento e armazenagem
# ---------------------------------------------------------------------

def extract_manuseamento_armazenamento(text):
    sec7 = _find(r"SECÇÃO 7[:.](.+?)SECÇÃO 8", text)
    manuseamento = _find(r"7\.1[^\n]*\n?(.+?)7\.2", sec7)
    armazenamento = _find(r"7\.2[^\n]*\n?(.+?)(?:7\.3|$)", sec7)
    return {
        "manuseamento": _clean(manuseamento),
        "armazenamento": _clean(armazenamento),
    }


# ---------------------------------------------------------------------
# secção 13 — eliminação de resíduos
# ---------------------------------------------------------------------

def extract_residuos(text):
    sec13 = _find(r"SECÇÃO 13[:.](.+?)SECÇÃO 14", text)
    conteudo = _find(r"13\.1[^\n]*\n?(.+?)$", sec13)
    return _clean(conteudo)


# ---------------------------------------------------------------------
# função principal — reúne tudo num único dicionário
# ---------------------------------------------------------------------

def extract_all(file_stream):
    text = read_pdf_text(file_stream)

    dados = {
        "nome_produto": extract_nome_produto(text),
        "data_revisao": extract_data_revisao(text),
        "palavra_sinal": extract_palavra_sinal(text),
        "cas_numbers": extract_cas_numbers(text),
        "frases_h_rotulo": extract_frases_h_rotulo(text),
        "frases_h_classificacao": extract_frases_h_classificacao(text),
        "frases_p": extract_frases_p(text),
        "primeiros_socorros": extract_primeiros_socorros(text),
        "combate_incendios": extract_combate_incendios(text),
        "derrame": extract_derrame(text),
        "manuseamento_armazenamento": extract_manuseamento_armazenamento(text),
        "residuos": extract_residuos(text),
    }
    return dados
