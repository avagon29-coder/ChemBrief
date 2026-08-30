"""
módulo de construção (preenchimento) da ficha resumo em excel, a partir dos
dados extraídos do pdf pelo módulo app/core/parser.py.

o modelo excel (folha_resumo_model.xlsx) tem apenas duas abas:
  - "ficha resumida": preenchida integralmente e automaticamente por este
    módulo, a partir dos dados extraídos da fds.
  - "rotulagem": preenchida manualmente pelo utilizador. este módulo nunca
    lê, altera ou grava nada nesta aba — é copiada tal e qual do modelo.
"""

import io
import shutil
from datetime import date
from pathlib import Path

import openpyxl

# --------------------------------------------------------------------------
# constantes
# --------------------------------------------------------------------------

CAMINHO_MODELO_PADRAO = Path(__file__).resolve().parent.parent / "templates" / "Folha_Resumo_Model.xlsx"

NOME_ABA_FICHA = "Ficha resumida"
NOME_ABA_ROTULAGEM = "Rotulagem"  # esta aba nunca é tocada por este módulo

TEXTO_NAO_ENCONTRADO = "não foi encontrado"
TEXTO_FRASES_NAO_ENCONTRADAS = "Não foram encontradas."
FORMATO_DATA = "DD/MM/YYYY"

# colunas (índice 0-based do anchor da imagem, tal como o openpyxl as devolve)
# onde estão ancorados os pictogramas de cada categoria de proteção individual.
# a proteção ocular/facial tem dois pictogramas (óculos + proteção facial);
# as mãos e a proteção respiratória têm um pictograma cada. o controlo da
# exposição ambiental (coluna m) não tem pictograma associado.
COLUNAS_IMAGEM_OCULAR_FACIAL = {0, 3}  # colunas a e d
COLUNAS_IMAGEM_MAOS = {6}              # coluna g
COLUNAS_IMAGEM_RESPIRATORIA = {9}      # coluna j


# --------------------------------------------------------------------------
# utilitários
# --------------------------------------------------------------------------

def _valor_ou_padrao(valor, padrao=TEXTO_NAO_ENCONTRADO):
    """devolve o valor extraído (limpo) ou o texto padrão quando o campo está vazio."""
    if valor is None:
        return padrao
    texto = str(valor).strip()
    return texto if texto else padrao


def _escrever_data(ws, celula, valor_data):
    """escreve uma data numa célula, aplicando o formato dd/mm/aaaa."""
    if isinstance(valor_data, date):
        ws[celula] = valor_data
        ws[celula].number_format = FORMATO_DATA
    else:
        ws[celula] = _valor_ou_padrao(valor_data)


def _remover_imagens_por_coluna(ws, colunas):
    """remove da aba as imagens (pictogramas) ancoradas nas colunas indicadas."""
    imagens_mantidas = []
    for imagem in ws._images:
        coluna_ancora = imagem.anchor._from.col
        if coluna_ancora in colunas:
            continue  # imagem não é adicionada à lista mantida -> é removida
        imagens_mantidas.append(imagem)
    ws._images = imagens_mantidas


# --------------------------------------------------------------------------
# secção de proteção individual (epi's)
# --------------------------------------------------------------------------

def _preencher_epi(ws, dados_epi):
    """
    preenche a secção "proteção individual" da ficha resumida.

    para cada categoria (ocular/facial, mãos, proteção respiratória): se o
    texto extraído do pdf indicar que a proteção não é necessária, não é
    aplicável ou não há informação disponível, remove o(s) pictograma(s)
    correspondente(s) e escreve "n/a" na célula. caso contrário, escreve o
    texto da instrução extraída da fds.

    o controlo da exposição ambiental não tem pictograma associado, pelo que
    apenas se escreve o texto (ou o texto padrão, se não for encontrado).
    """
    dados_epi = dados_epi or {}

    categorias = (
        ("ocular_facial", "A43", COLUNAS_IMAGEM_OCULAR_FACIAL),
        ("maos", "G43", COLUNAS_IMAGEM_MAOS),
        ("respiratoria", "J43", COLUNAS_IMAGEM_RESPIRATORIA),
    )

    for chave, celula, colunas_imagem in categorias:
        info = dados_epi.get(chave, {}) or {}
        texto = info.get("texto")
        nao_aplicavel = info.get("nao_aplicavel", not texto)

        if nao_aplicavel:
            ws[celula] = "N/A"
            _remover_imagens_por_coluna(ws, colunas_imagem)
        else:
            ws[celula] = texto

    controlo_ambiental = dados_epi.get("controlo_ambiental", {}) or {}
    ws["M34"] = _valor_ou_padrao(controlo_ambiental.get("texto"))


# --------------------------------------------------------------------------
# construção da ficha resumo
# --------------------------------------------------------------------------

def build_excel(caminho_modelo_ou_dados, dados=None):
    """
    gera o ficheiro excel em memória (bytes) a partir do modelo e dos dados extraídos.
    aceita a ordem de argumentos (caminho_modelo, dados) ou (dados, caminho_modelo).
    """
    if isinstance(caminho_modelo_ou_dados, dict):
        dados_dict = caminho_modelo_ou_dados
        modelo_path = dados if isinstance(dados, (str, Path)) else None
    else:
        modelo_path = caminho_modelo_ou_dados
        dados_dict = dados or {}

    modelo = Path(modelo_path) if modelo_path and Path(modelo_path).exists() else CAMINHO_MODELO_PADRAO
    wb = openpyxl.load_workbook(modelo)
    ws = wb[NOME_ABA_FICHA]  # a aba "rotulagem" não é tocada

    # data de criação da ficha resumo (cabeçalho, célula n2)
    _escrever_data(ws, "N2", date.today())

    # secção 1 — identificação do produto
    ws["D3"] = _valor_ou_padrao(dados_dict.get("nome_produto"))
    ws["B6"] = _valor_ou_padrao(dados_dict.get("numero_cas"))

    # secção 2 — identificação dos perigos
    ws["N4"] = _valor_ou_padrao(dados_dict.get("palavra_sinal"), "N/A")
    ws["A9"] = _valor_ou_padrao(dados_dict.get("frases_h"), TEXTO_FRASES_NAO_ENCONTRADAS)
    ws["I9"] = _valor_ou_padrao(dados_dict.get("frases_p"), TEXTO_FRASES_NAO_ENCONTRADAS)

    # data da ficha de dados de segurança do fornecedor (impressão/revisão)
    _escrever_data(ws, "J5", dados_dict.get("data_fornecedor"))

    # secção 8 — proteção individual (epi's), incluindo lógica dos pictogramas
    _preencher_epi(ws, dados_dict.get("epi"))

    # secção 4 — primeiros socorros
    primeiros_socorros = dados_dict.get("primeiros_socorros", {}) or {}
    
    ws["C52"] = _valor_ou_padrao(primeiros_socorros.get("inalacao"))
    ws["C56"] = _valor_ou_padrao(primeiros_socorros.get("ingestao"))
    ws["C60"] = _valor_ou_padrao(primeiros_socorros.get("pele"))
    ws["C64"] = _valor_ou_padrao(primeiros_socorros.get("olhos"))

    # Secção 5 — Medidas de combate a incêndios
    combate_incendios = dados_dict.get("combate_incendios", {}) or {}
    ws["C71"] = _valor_ou_padrao(combate_incendios.get("meios_adequados"))
    ws["I71"] = _valor_ou_padrao(combate_incendios.get("agentes_inadequados"))
    ws["C79"] = _valor_ou_padrao(combate_incendios.get("perigos_especificos"))
    ws["I79"] = _valor_ou_padrao(combate_incendios.get("produtos_perigosos"))
    ws["C88"] = _valor_ou_padrao(combate_incendios.get("equipamentos_protecao"))
    ws["I88"] = _valor_ou_padrao(combate_incendios.get("informacoes_adicionais"))

    # secção 6 — medidas a tomar em caso de fuga acidental
    fuga_acidental = dados_dict.get("fuga_acidental", {}) or {}
    ws["A98"] = _valor_ou_padrao(fuga_acidental.get("precaucoes_individuais"))
    ws["F98"] = _valor_ou_padrao(fuga_acidental.get("precaucoes_ambientais"))
    ws["K98"] = _valor_ou_padrao(fuga_acidental.get("confinamento_limpeza"))

    # secção 13 — tratamento e eliminação de resíduos
    ws["A109"] = _valor_ou_padrao(dados_dict.get("residuos"))

    # secção 7 — manuseamento (medidas de higiene) e armazenamento (condições)
    manuseamento_armazenamento = dados_dict.get("manuseamento_armazenamento", {}) or {}
    ws["C120"] = _valor_ou_padrao(manuseamento_armazenamento.get("medidas_higiene"))
    ws["A128"] = _valor_ou_padrao(manuseamento_armazenamento.get("condicoes_armazenamento"))

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def construir_ficha_resumo(dados, caminho_saida, caminho_modelo=None):
    """
    gera a ficha resumo em excel a partir dos dados extraídos do pdf (ver
    app/core/parser.py -> analisar_pdf).

    copia o ficheiro modelo (que já contém as duas abas "ficha resumida" e
    "rotulagem") para o caminho de saída, e preenche apenas a aba "ficha
    resumida" — a aba "rotulagem" permanece exatamente como está no modelo,
    para preenchimento manual posterior pelo utilizador.
    """
    dados = dados or {}
    modelo = Path(caminho_modelo) if caminho_modelo else CAMINHO_MODELO_PADRAO
    shutil.copyfile(modelo, caminho_saida)

    wb = openpyxl.load_workbook(caminho_saida)
    ws = wb[NOME_ABA_FICHA]  # a aba "rotulagem" (wb[nome_aba_rotulagem]) não é tocada

    # data de criação da ficha resumo (cabeçalho, célula n2)
    _escrever_data(ws, "N2", date.today())

    # secção 1 — identificação do produto
    ws["D3"] = _valor_ou_padrao(dados.get("nome_produto"))
    ws["B6"] = _valor_ou_padrao(dados.get("numero_cas"))

    # secção 2 — identificação dos perigos
    ws["N4"] = _valor_ou_padrao(dados.get("palavra_sinal"), "N/A")
    ws["A9"] = _valor_ou_padrao(dados.get("frases_h"), TEXTO_FRASES_NAO_ENCONTRADAS)
    ws["I9"] = _valor_ou_padrao(dados.get("frases_p"), TEXTO_FRASES_NAO_ENCONTRADAS)

    # data da ficha de dados de segurança do fornecedor (impressão/revisão)
    _escrever_data(ws, "J5", dados.get("data_fornecedor"))

    # secção 8 — proteção individual (epi's), incluindo lógica dos pictogramas
    _preencher_epi(ws, dados.get("epi"))

    # secção 4 — primeiros socorros
    primeiros_socorros = dados.get("primeiros_socorros", {}) or {}

    ws["C52"] = _valor_ou_padrao(primeiros_socorros.get("inalacao"))
    ws["C57"] = _valor_ou_padrao(primeiros_socorros.get("ingestao"))
    ws["C61"] = _valor_ou_padrao(primeiros_socorros.get("pele"))
    ws["C65"] = _valor_ou_padrao(primeiros_socorros.get("olhos"))

    # Secção 5 — Medidas de combate a incêndios
    combate_incendios = dados.get("combate_incendios", {}) or {}
    ws["C71"] = _valor_ou_padrao(combate_incendios.get("meios_adequados"))
    ws["I71"] = _valor_ou_padrao(combate_incendios.get("agentes_inadequados"))
    ws["C79"] = _valor_ou_padrao(combate_incendios.get("perigos_especificos"))
    ws["I79"] = _valor_ou_padrao(combate_incendios.get("produtos_perigosos"))
    ws["C88"] = _valor_ou_padrao(combate_incendios.get("equipamentos_protecao"))
    ws["I88"] = _valor_ou_padrao(combate_incendios.get("informacoes_adicionais"))

    # secção 6 — medidas a tomar em caso de fuga acidental
    fuga_acidental = dados.get("fuga_acidental", {}) or {}
    ws["A98"] = _valor_ou_padrao(fuga_acidental.get("precaucoes_individuais"))
    ws["F98"] = _valor_ou_padrao(fuga_acidental.get("precaucoes_ambientais"))
    ws["K98"] = _valor_ou_padrao(fuga_acidental.get("confinamento_limpeza"))

    # secção 13 — tratamento e eliminação de resíduos
    ws["A109"] = _valor_ou_padrao(dados.get("residuos"))

    # secção 7 — manuseamento (medidas de higiene) e armazenamento (condições)
    manuseamento_armazenamento = dados.get("manuseamento_armazenamento", {}) or {}
    ws["C120"] = _valor_ou_padrao(manuseamento_armazenamento.get("medidas_higiene"))
    ws["A128"] = _valor_ou_padrao(manuseamento_armazenamento.get("condicoes_armazenamento"))

    wb.save(caminho_saida)
    return caminho_saida


def gerar_ficha_resumo_a_partir_do_pdf(caminho_pdf, caminho_saida, caminho_modelo=None):
    """
    função de conveniência que combina a extração do pdf (parser.py) com a
    construção da ficha resumo em excel, para ser chamada diretamente pela
    rota flask que trata o upload da fds.
    """
    from app.core.parser import analisar_pdf  # importação tardia, evita ciclos

    dados = analisar_pdf(caminho_pdf)
    return construir_ficha_resumo(dados, caminho_saida, caminho_modelo=caminho_modelo)


# --------------------------------------------------------------------------
# aliases de compatibilidade
# --------------------------------------------------------------------------

gerar_excel = build_excel
construir_excel = build_excel
