"""
módulo de extração (parsing) de fichas de dados de segurança (fds / sds) em pdf.

lê o pdf enviado pelo utilizador, normaliza o texto (remove cabeçalhos e
rodapés repetidos, quebras de linha inconsistentes, etc.) e devolve um
dicionário estruturado, pronto a ser injetado na "ficha resumida" pelo
módulo app/core/excel_builder.py.

este módulo não sabe nada sobre excel — a sua única responsabilidade é ler
o pdf e devolver dados limpos.
"""

import io
import re
import unicodedata
from collections import Counter
from datetime import date

import pdfplumber

# --------------------------------------------------------------------------
# constantes
# --------------------------------------------------------------------------

TEXTO_FRASES_NAO_ENCONTRADAS = "Não foram encontradas."

# palavras-chave (normalizadas, sem acentos e em minúsculas) que indicam que
# uma categoria de proteção individual não é necessária, não é aplicável ou
# não tem informação disponível na fds do fornecedor
_PALAVRAS_CHAVE_NA = [
    "nao necessario",
    "nao aplicavel",
    "dados nao disponiveis",
    "nao se requer",
    "nao e necessario",
    "nao recomendado",
]

# quando o texto contém uma destas expressões, considera-se que existe uma
# condição/exceção associada e, por isso, não se trata de um "n/a" puro
# (ex: "não necessário, exceto em caso de formação de aerossóis" mantém-se
# como instrução válida, com o respetivo pictograma)
_PALAVRAS_EXCECAO = ["exceto", "excepto", "salvo", "a menos que"]

# paragens universais usadas em todas as extrações de campo: o início de uma
# nova sub-secção numerada (ex: "5.2 perigos especiais...") ou de uma nova
# secção principal (ex: "secção 6:") marcam sempre o fim do campo anterior
_PARAGEM_SUBSECCAO = r"\n\s*\d{1,2}\.\d{1,2}\s+[A-ZÀ-ÚÇ]"
_PARAGEM_SECCAO_PRINCIPAL = r"SEC[ÇC][ÃA]O\s*\d{1,2}\s*[:\-]"

_PADRAO_CAS = re.compile(r"\b\d{2,7}-\d{2}-\d\b")
_PADRAO_DATA = r"(\d{1,2}[\./]\d{1,2}[\./]\d{2,4})"


# --------------------------------------------------------------------------
# utilitários de texto
# --------------------------------------------------------------------------

def _normalizar(texto):
    """remove a acentuação e converte para minúsculas, para comparação de palavras-chave."""
    if not texto:
        return ""
    sem_acentos = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    return sem_acentos.lower().strip()


def _esta_nao_aplicavel(texto):
    """
    determina se o texto extraído de uma categoria de proteção individual
    corresponde a uma situação de "não aplicável" / "não necessário" / "sem
    informação", tendo em conta eventuais exceções/condições no próprio texto.
    """
    normalizado = _normalizar(texto)
    if not normalizado:
        return True
    tem_palavra_chave = any(chave in normalizado for chave in _PALAVRAS_CHAVE_NA)
    tem_excecao = any(_normalizar(excecao) in normalizado for excecao in _PALAVRAS_EXCECAO)
    return tem_palavra_chave and not tem_excecao


def _rotulo(frase):
    """
    constrói o padrão de início de um campo (ex: "nome do produto").
    exige o ':' final (ou '.:') para não confundir o rótulo do campo com um
    título de sub-secção que repete as mesmas palavras sem dois-pontos (ex:
    "6.1 precauções individuais, equipamento..." vs "precauções individuais :").
    tolerante a quebras de linha entre as palavras do rótulo, muito comuns em
    pdfs com colunas estreitas.
    """
    palavras = frase.split(" ")
    corpo = r"\s+".join(re.escape(palavra) for palavra in palavras)
    return corpo + r"\s*\.?\s*:"


def _rotulo_fim(frase):
    """
    rótulo usado apenas como fronteira de fim de um campo: não exige ':',
    apenas a sequência de palavras (também tolerante a quebras de linha).
    """
    palavras = frase.split(" ")
    return r"\s+".join(re.escape(palavra) for palavra in palavras)


def _extrair_valor(texto, rotulo_inicio, rotulos_fim=()):
    """
    extrai o valor a seguir a um rótulo de início, até à primeira das
    fronteiras de fim indicadas (ou até às paragens universais de
    sub-secção/secção). devolve none se o rótulo de início não existir.
    """
    if not texto:
        return None
    encontrado = re.search(rotulo_inicio, texto, re.IGNORECASE | re.DOTALL)
    if not encontrado:
        return None

    resto = texto[encontrado.end():]
    fim = len(resto)
    todas_paragens = list(rotulos_fim) + [_PARAGEM_SUBSECCAO, _PARAGEM_SECCAO_PRINCIPAL]
    for paragem in todas_paragens:
        proximo = re.search(paragem, resto, re.IGNORECASE | re.DOTALL)
        if proximo:
            fim = min(fim, proximo.start())

    valor = resto[:fim].lstrip(":").strip()
    valor = re.sub(r"[ \t]*\n[ \t]*", "\n", valor)  # normaliza quebras de linha
    valor = re.sub(r"\n{2,}", "\n", valor).strip()
    return valor or None


# --------------------------------------------------------------------------
# leitura do pdf e limpeza de cabeçalhos/rodapés
# --------------------------------------------------------------------------

def _extrair_paginas(caminho_ou_bytes):
    """devolve uma lista com o texto de cada página do pdf."""
    if isinstance(caminho_ou_bytes, bytes):
        caminho_ou_bytes = io.BytesIO(caminho_ou_bytes)
    paginas = []
    with pdfplumber.open(caminho_ou_bytes) as pdf:
        for pagina in pdf.pages:
            paginas.append(pagina.extract_text() or "")
    return paginas


def _remover_cabecalhos_e_rodapes(paginas):
    """
    remove linhas repetidas em muitas páginas (cabeçalhos/rodapés fixos do
    fabricante, ex: nome da empresa, disclaimer) e linhas de paginação no
    formato "página x de y", muito comuns em fichas de dados de segurança.
    a deteção é genérica (baseada em frequência), não depende do fabricante.
    """
    if not paginas:
        return paginas

    contagem = Counter()
    for pagina in paginas:
        linhas_unicas = {linha.strip() for linha in pagina.split("\n") if linha.strip()}
        for linha in linhas_unicas:
            contagem[linha] += 1

    limiar = max(2, len(paginas) // 2)
    linhas_ruido = {linha for linha, ocorrencias in contagem.items() if ocorrencias >= limiar}

    paginas_limpas = []
    for pagina in paginas:
        linhas = [
            linha for linha in pagina.split("\n")
            if linha.strip() not in linhas_ruido
            and not re.match(r"^.*P[áa]gina\s*\d+\s*de\s*\d+\s*$", linha.strip(), re.IGNORECASE)
        ]
        paginas_limpas.append("\n".join(linhas))
    return paginas_limpas


def extrair_texto(caminho_ou_bytes):
    """extrai e limpa o texto completo do pdf, pronto para ser dividido em secções."""
    paginas = _extrair_paginas(caminho_ou_bytes)
    paginas = _remover_cabecalhos_e_rodapes(paginas)
    return "\n".join(paginas)


def dividir_em_seccoes(texto):
    """divide o texto do pdf nas secções numeradas normalizadas da fds (secções 1 a 16)."""
    seccoes = {}
    padrao = re.compile(
        r"SEC[ÇC][ÃA]O\s*(\d{1,2})\s*[:\-]\s*(.*?)(?=SEC[ÇC][ÃA]O\s*\d{1,2}\s*[:\-]|\Z)",
        re.IGNORECASE | re.DOTALL,
    )
    for match in padrao.finditer(texto):
        seccoes[int(match.group(1))] = match.group(2)
    return seccoes


# --------------------------------------------------------------------------
# conversão de datas
# --------------------------------------------------------------------------

def _converter_data(texto_data):
    """converte uma data em formato dd.mm.aaaa (ou dd/mm/aaaa) para um objeto date."""
    if not texto_data:
        return None
    correspondencia = re.search(_PADRAO_DATA, texto_data)
    if not correspondencia:
        return None
    dia, mes, ano = re.split(r"[\./]", correspondencia.group(1))
    ano = int(ano)
    if ano < 100:
        ano += 2000
    try:
        return date(ano, int(mes), int(dia))
    except ValueError:
        return None


def extrair_data_fornecedor(texto_completo):
    """
    devolve a data da ficha de dados de segurança do fornecedor, dando
    preferência à data de impressão e recorrendo à data de revisão quando a
    primeira não existir. estas datas aparecem no cabeçalho da fds, muitas
    vezes sem dois-pontos (ex: "data de revisão 06.05.2026").
    """
    correspondencia = re.search(
        _rotulo_fim("Data de impressão") + r"\s*" + _PADRAO_DATA, texto_completo, re.IGNORECASE
    )
    if correspondencia:
        return _converter_data(correspondencia.group(1))

    correspondencia = re.search(
        _rotulo_fim("Data de revisão") + r"\s*" + _PADRAO_DATA, texto_completo, re.IGNORECASE
    )
    if correspondencia:
        return _converter_data(correspondencia.group(1))
    return None


# --------------------------------------------------------------------------
# extração por secção
# --------------------------------------------------------------------------

def extrair_nome_produto(seccoes):
    """secção 1 — nome do produto químico."""
    return _extrair_valor(
        seccoes.get(1, ""),
        _rotulo("Nome do produto"),
        [_rotulo_fim("Referência do Produto")],
    )


def extrair_numero_cas(seccoes, texto_completo):
    """
    secção 3 (composição) — número(s) cas. procura primeiro na secção 3;
    se não encontrar nada aí (ex: composição apresentada apenas em tabela
    de imagem, ou produto sem componentes perigosos), procura no documento
    completo como alternativa.
    """
    numeros = _PADRAO_CAS.findall(seccoes.get(3, ""))
    if not numeros:
        numeros = _PADRAO_CAS.findall(texto_completo)
    if not numeros:
        return None
    vistos = list(dict.fromkeys(numeros))  # remove duplicados mantendo a ordem
    return ", ".join(vistos)


def extrair_palavra_sinal(seccoes):
    """secção 2 — palavra-sinal (ex: "perigo", "atenção"). "n/a" se não existir."""
    texto = seccoes.get(2, "")
    if re.search(r"sem palavra-sinal", texto, re.IGNORECASE):
        return "N/A"
    return _extrair_valor(texto, _rotulo("Palavra-sinal"))


def extrair_frases_h(seccoes):
    """secção 2 — advertências de perigo (códigos h)."""
    texto = seccoes.get(2, "")
    if re.search(r"sem\s+.dvert[êe]ncia", texto, re.IGNORECASE):
        return TEXTO_FRASES_NAO_ENCONTRADAS
    codigos = re.findall(r"\bH\d{3}[a-z]{0,3}\b", texto)
    if not codigos:
        return TEXTO_FRASES_NAO_ENCONTRADAS
    return ", ".join(dict.fromkeys(codigos))


def extrair_frases_p(seccoes):
    """secção 2/3 — recomendações de prudência (códigos p)."""
    texto = seccoes.get(2, "") + "\n" + seccoes.get(3, "")
    if re.search(r"sem\s+recomenda[çc][ãa]o\s+de\s+prud[êe]ncia", texto, re.IGNORECASE):
        return TEXTO_FRASES_NAO_ENCONTRADAS
    codigos = re.findall(r"\bP\d{3}[a-z]{0,3}(?:\+P\d{3}[a-z]{0,3})*\b", texto)
    if not codigos:
        return TEXTO_FRASES_NAO_ENCONTRADAS
    return ", ".join(dict.fromkeys(codigos))


def extrair_epi(seccoes):
    """
    secção 8 — controlo da exposição / proteção individual.
    devolve um dicionário com o texto extraído e a indicação "não aplicável"
    para cada categoria (ocular/facial, mãos, respiratória), mais o texto
    de recomendações do controlo da exposição ambiental (sem pictograma).
    """
    texto = seccoes.get(8, "")

    texto_ocular = _extrair_valor(
        texto,
        r"Prote[çc][ãa]o\s+ocular\s*/?\s*facial\s*\.?\s*:",
        [_rotulo_fim("Proteção das mãos")],
    )
    texto_maos = _extrair_valor(
        texto,
        r"Prote[çc][ãa]o\s+das\s+m[ãa]os.*?Materiais\s*\.?\s*:",
        [r"Pausa", r"Espessura", r"[ÍI]ndice", r"Fabricante", _rotulo_fim("Proteção respiratória")],
    )
    texto_respiratoria = _extrair_valor(
        texto,
        _rotulo("Proteção respiratória"),
        [_rotulo_fim("Controlo da exposição ambiental")],
    )
    texto_ambiental = _extrair_valor(
        texto,
        r"Controlo\s+da\s+exposi[çc][ãa]o\s+ambiental.*?Recomenda[çc][õo]es\s*\.?\s*:",
    )

    return {
        "ocular_facial": {"texto": texto_ocular, "nao_aplicavel": _esta_nao_aplicavel(texto_ocular)},
        "maos": {"texto": texto_maos, "nao_aplicavel": _esta_nao_aplicavel(texto_maos)},
        "respiratoria": {"texto": texto_respiratoria, "nao_aplicavel": _esta_nao_aplicavel(texto_respiratoria)},
        "controlo_ambiental": {"texto": texto_ambiental},
    }


import re

def extrair_primeiros_socorros(seccoes):
    """Extrai as medidas de primeiros socorros da secção 4."""
    texto = seccoes.get(4, "")
    if not texto:
        return {"inalacao": None, "pele": None, "olhos": None, "ingestao": None}

    # 1. Isolamos a sub-secção 4.1
    m_41 = re.search(r"4\.1\s+Descri[çc][ãa]o\s+das\s+medidas\s+de\s+emerg[êe]ncia", texto, re.IGNORECASE)
    m_42 = re.search(r"4\.2\s+", texto, re.IGNORECASE)

    inicio = m_41.end() if m_41 else 0
    fim = m_42.start() if m_42 else len(texto)
    trecho_41 = texto[inicio:fim]

    # 2. Split pelos delimitadores principais do PDF (notar que o PDF usa "Em caso de contato com :")
    padrao_delimitadores = r"(Se\s+inalado\s*:|Em\s+caso\s+de\s+contac?to\s+com\s*:|Se\s+ingerido\s*:)"
    partes = re.split(padrao_delimitadores, trecho_41, flags=re.IGNORECASE)

    resultado = {"inalacao": None, "pele": None, "olhos": None, "ingestao": None}
    ocorrencia_contacto = 0

    i = 1
    while i < len(partes):
        delim = partes[i].strip().lower()
        val = partes[i + 1].strip() if i + 1 < len(partes) else ""

        # Unificar espaços e quebras de linha
        val = re.sub(r"\s+", " ", val)

        # Limpar rótulos secundários repetidos ("No caso dum contacto com a pele:", etc.)
        val = re.sub(
            r"^(?:Ap[óo]s\s+inala[çc][ãa]o|No\s+caso\s+dum\s+contac?to\s+com\s+a\s+pele|Em\s+caso\s+de\s+contac?to\s+com\s+a\s+pele|Ap[óo]s\s+contac?to\s+com\s+os?\s+olhos?|Em\s+caso\s+de\s+contac?to\s+com\s+o[s]?\s+olho[s]?|Ap[óo]s\s+ingest[ãa]o|Se\s+ingerido)\s*\.?\s*:\s*",
            "",
            val,
            flags=re.IGNORECASE,
        )

        if "inalado" in delim:
            resultado["inalacao"] = val.strip() or None
        elif "ingerido" in delim:
            resultado["ingestao"] = val.strip() or None
        elif "contato" in delim or "contacto" in delim:
            # A 1ª ocorrência de "contato com :" no PDF é Pele, a 2ª é Olhos
            if ocorrencia_contacto == 0:
                resultado["pele"] = val.strip() or None
                ocorrencia_contacto += 1
            else:
                resultado["olhos"] = val.strip() or None

        i += 2

    return resultado

import re

def extrair_combate_incendios(seccoes):
    """Extrai as medidas de combate a incêndios tratando a disposição por colunas do PDF."""
    texto = seccoes.get(5, "")
    if not texto:
        return {
            "meios_adequados": None,
            "agentes_inadequados": None,
            "perigos_especificos": None,
            "produtos_perigosos": None,
            "equipamentos_protecao": None,
            "informacoes_adicionais": None,
        }

    # 1. Isolar a Secção 5
    m_s5 = re.search(r"SEC[ÇC][ÃA]O\s+5:?\s*Medidas\s+de\s+combate\s+a\s+inc[êe]ndios", texto, re.IGNORECASE)
    m_s6 = re.search(r"SEC[ÇC][ÃA]O\s+6:?", texto, re.IGNORECASE)

    inicio = m_s5.end() if m_s5 else 0
    fim = m_s6.start() if m_s6 else len(texto)
    trecho_s5 = texto[inicio:fim]

    # 2. Rótulos da coluna esquerda a filtrar (ajustados para pegar palavras soltas da tabela)
    padroes_rotulos_esquerda = [
        r"^meios\s+adequados(?:\s+de)?$",
        r"^extin[çc][ãa]o$",
        r"^agentes\s+de\s+extin[çc][ãa]o$",
        r"^inadequados$",
        r"^perigos\s+espec[íi]ficos(?:\s+no)?$",
        r"^combate\s+a\s+inc[êe]ndios?$",
        r"^produtos\s+perigosos(?:\s+da)?(?:\s*:)?$",
        r"^combust[ãa]o$",
        r"^equipamentos?\s+especiais$",
        r"^para\s+prote[çc][ãa]o\s+das$",
        r"^pessoas\s+envolvidas\s+no$",
        r"^informa[çc][õo]es\s+adicionais$"
    ]
    regex_esq = re.compile("|".join(padroes_rotulos_esquerda), re.IGNORECASE)

    # 3. Mapeamento de captura (lookahead ajustado para delimitar exatamente no início de 'Produtos perigosos')
    padroes_campos = {
        "meios_adequados": r"Meios\s+adequados\s+de[\s\S]*?:\s*(.*?)(?=Agentes\s+de\s+extin[çc][ãa]o|Perigos\s+espec[íi]ficos|Produtos\s+perigosos|Equipamentos?\s+especiais|Informa[çc][õo]es\s+adicionais|SEC[ÇC][ÃA]O|$)",
        "agentes_inadequados": r"Agentes\s+de\s+extin[çc][ãa]o[\s\S]*?:\s*(.*?)(?=Perigos\s+espec[íi]ficos|Produtos\s+perigosos|Equipamentos?\s+especiais|Informa[çc][õo]es\s+adicionais|SEC[ÇC][ÃA]O|$)",
        "perigos_especificos": r"Perigos\s+espec[íi]ficos[\s\S]*?:\s*(.*?)(?=Produtos\s+perigosos|Equipamentos?\s+especiais|Informa[çc][õo]es\s+adicionais|SEC[ÇC][ÃA]O|$)",
        "produtos_perigosos": r"Produtos\s+perigosos[\s\S]*?:\s*(.*?)(?=Equipamentos?\s+especiais|Informa[çc][õo]es\s+adicionais|SEC[ÇC][ÃA]O|$)",
        "equipamentos_protecao": r"Equipamentos?\s+especiais[\s\S]*?:\s*(.*?)(?=Informa[çc][õo]es\s+adicionais|SEC[ÇC][ÃA]O|$)",
        "informacoes_adicionais": r"Informa[çc][õo]es\s+adicionais[\s\S]*?:\s*(.*?)(?=SEC[ÇC][ÃA]O|$)"
    }

    resultado = {}

    for chave, padrao in padroes_campos.items():
        match = re.search(padrao, trecho_s5, re.IGNORECASE | re.DOTALL)
        if match:
            val = match.group(1).strip()
            # Remover sub-numerações 5.1, 5.2, 5.3
            val = re.sub(r"5\.[1-9]\s+[^\n:]*", "", val, flags=re.IGNORECASE)
            
            # Limpar lixo da coluna esquerda e títulos que vazaram
            linhas_filtradas = []
            for linha in val.split("\n"):
                linha_clean = linha.strip()
                if not regex_esq.match(linha_clean):
                    linhas_filtradas.append(linha_clean)
            
            texto_final = " ".join(linhas_filtradas)
            texto_final = re.sub(r"\s+", " ", texto_final).strip()
            
            # Limpeza cirúrgica para o ruído do cabeçalho colado e erro gramatical de extração
            if chave == "equipamentos_protecao":
                texto_final = re.sub(r"\s*combate\s+a\s+inc[êe]ndio\.?$", "", texto_final, flags=re.IGNORECASE).strip()
                texto_final = re.sub(r"prote[çc][ãa]o\s+das\s+individual", "proteção individual", texto_final, flags=re.IGNORECASE)

            # Padronização de maiúscula/ponto final para respostas curtas ("não" -> "Não.")
            if texto_final.lower() in ["nao", "não"]:
                texto_final = "Não."
            elif texto_final and not texto_final.endswith("."):
                texto_final += "."

            resultado[chave] = texto_final if texto_final else None
        else:
            resultado[chave] = None

    return resultado

def extrair_fuga_acidental(seccoes):
    """secção 6 — medidas a tomar em caso de fuga acidental."""
    texto = seccoes.get(6, "")
    rotulos = {
        "precaucoes_individuais": _rotulo("Precauções individuais"),
        "precaucoes_ambientais": _rotulo("Precauções ambientais"),
        "confinamento_limpeza": _rotulo("Métodos de limpeza"),
    }
    todos = list(rotulos.values())
    return {chave: _extrair_valor(texto, padrao, todos) for chave, padrao in rotulos.items()}


def extrair_residuos(seccoes):
    """secção 13 — tratamento e eliminação de resíduos."""
    texto = seccoes.get(13, "")
    return _extrair_valor(
        texto,
        r"M[ée]todos\s+de\s+tratamento\s+de\s+res[íi]duos\s*(?:\n|\s)*Produto\s*\.?\s*:",
    )

def extrair_manuseamento_armazenamento(seccoes):
    """Secção 7 – manuseamento e armazenagem."""
    texto = seccoes.get(7, "")
    if not texto:
        return {
            "medidas_higiene": None,
            "condicoes_armazenamento": None,
            "armazenamento": None,
        }

    # 1. Extração de Medidas de Higiene (Secção 7.1)
    higiene = _extrair_valor(texto, _rotulo("Medidas de higiene"))

    # 2. Extração de Armazenamento (Secção 7.2)
    armazenamento = None

    # Tenta capturar o valor após os dois pontos na subsecção 7.2
    match_72 = re.search(
        r"7\.2\s+Condi[çc][õo]es\s+de\s+armazenagem[^\n:]*[\s\S]*?:\s*([^\n]+)",
        texto,
        re.IGNORECASE,
    )

    if match_72:
        armazenamento = match_72.group(1).strip()
    else:
        # Fallback para rótulos diretos
        match_alt = re.search(
            r"(?:armazenagem|condi[çc][õo]es)\s*:\s*([^\n]+)",
            texto,
            re.IGNORECASE,
        )
        if match_alt:
            armazenamento = match_alt.group(1).strip()

    # Limpeza final do texto
    if armazenamento:
        armazenamento = re.sub(r"\s+", " ", armazenamento).strip()
        if not armazenamento.endswith("."):
            armazenamento += "."

    return {
        "medidas_higiene": higiene,
        "condicoes_armazenamento": armazenamento,
        "armazenamento": armazenamento,
    }


# --------------------------------------------------------------------------
# ponto de entrada
# --------------------------------------------------------------------------

def analisar_pdf(caminho_ou_bytes):
    """
    função principal do parser: lê a fds em pdf e devolve um dicionário
    estruturado, pronto a ser injetado na ficha resumo (ver
    app/core/excel_builder.py -> construir_ficha_resumo).
    """
    texto_completo = extrair_texto(caminho_ou_bytes)
    seccoes = dividir_em_seccoes(texto_completo)

    return {
        "nome_produto": extrair_nome_produto(seccoes),
        "numero_cas": extrair_numero_cas(seccoes, texto_completo),
        "palavra_sinal": extrair_palavra_sinal(seccoes),
        "frases_h": extrair_frases_h(seccoes),
        "frases_p": extrair_frases_p(seccoes),
        "data_fornecedor": extrair_data_fornecedor(texto_completo),
        "epi": extrair_epi(seccoes),
        "primeiros_socorros": extrair_primeiros_socorros(seccoes),
        "combate_incendios": extrair_combate_incendios(seccoes),
        "fuga_acidental": extrair_fuga_acidental(seccoes),
        "residuos": extrair_residuos(seccoes),
        "manuseamento_armazenamento": extrair_manuseamento_armazenamento(seccoes),
    }


# --------------------------------------------------------------------------
# aliases de compatibilidade
# --------------------------------------------------------------------------

parse_fds_pdf = analisar_pdf
extract_all = analisar_pdf
