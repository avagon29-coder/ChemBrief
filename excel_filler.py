# excel_filler.py
# carrega o template "folha_resumo_modelo.xlsx" e preenche as células
# com os dados extraídos da fds, devolvendo o ficheiro final em memória
# (io.bytesio) para ser enviado ao utilizador sem escrever em disco.

import io
import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

TEMPLATE_PATH = "Folha_Resumo_Modelo.xlsx"

# cor de texto a preto puro para todo o conteúdo escrito pelo chembrief
# (os títulos do template mantêm a cor/estilo originais, não lhes tocamos).
_BLACK = "FF000000"
_FONT_LABEL = Font(name="Calibri", size=11, bold=True, color=_BLACK)   # rótulos/mini-títulos
_FONT_VALUE = Font(name="Calibri", size=11, bold=False, color=_BLACK)  # texto normal

# rótulos usados nos 10 pares de células (label / conteúdo) da secção
# "primeiros socorros" (linhas 35 a 54 da folha "ficha resumida").
# só preenchemos os pares para os quais existe informação extraída;
# os pares extra ficam em branco para uso manual, se necessário.
_PRIMEIROS_SOCORROS_LABELS = [
    ("RECOMENDAÇÃO GERAL:", "recomendacao_geral"),
    ("INALAÇÃO:", "inalacao"),
    ("PELE:", "pele"),
    ("OLHOS:", "olhos"),
    ("INGESTÃO:", "ingestao"),
    ("SINTOMAS E EFEITOS:", "sintomas"),
    ("INDICAÇÕES MÉDICAS URGENTES:", "indicacoes_medicas"),
]

_WRAP_TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)


def _set(ws, coord, value, alignment=None, font=None):
    """escreve um valor numa célula (mesmo que faça parte de um intervalo
    de células unidas) sem partir o merge, e opcionalmente aplica
    alinhamento e tipo de letra (cor/negrito)."""
    cell = ws[coord]
    cell.value = value
    if alignment is not None:
        cell.alignment = alignment
    if font is not None:
        cell.font = font


def _set_label_plus_content(ws, coord, label, content, alignment=None):
    """escreve numa única célula um rótulo a negrito seguido do conteúdo
    a preto e sem negrito, usando texto rico (rich text) — usado nas
    células que já trazem o rótulo embutido no template (ex: 'MANUSEAMENTO:')."""
    label_font = InlineFont(rFont="Calibri", sz=11, b=True, color=_BLACK)
    content_font = InlineFont(rFont="Calibri", sz=11, b=False, color=_BLACK)
    rich = CellRichText(
        TextBlock(label_font, label + " "),
        TextBlock(content_font, content),
    )
    cell = ws[coord]
    cell.value = rich
    if alignment is not None:
        cell.alignment = alignment


def _frases_paragraphs(pairs):
    """formata uma lista de tuplos (codigo, texto) como parágrafos
    separados (uma frase por parágrafo, com linha em branco entre elas),
    prontos a colocar numa única célula com wrap_text ativo."""
    if not pairs:
        return ""
    return "\n\n".join(f"{codigo}: {texto}" for codigo, texto in pairs)


def fill_ficha_resumida(ws, dados):
    hoje = datetime.date.today().strftime("%d/%m/%Y")

    # cabeçalho — texto a preto, sem negrito (não são títulos, são valores)
    _set(ws, "D3", dados.get("nome_produto") or "N/D",
         alignment=Alignment(horizontal="center", vertical="center"), font=_FONT_VALUE)
    _set(ws, "M4", dados.get("palavra_sinal") or "N/D", font=_FONT_VALUE)
    _set(ws, "J5", dados.get("data_revisao") or "N/D", font=_FONT_VALUE)
    _set(ws, "B6", dados.get("cas_numbers") or "N/D", font=_FONT_VALUE)
    _set(ws, "M2", hoje, font=_FONT_VALUE)  # data de geração do relatório chembrief

    # advertências de perigo / recomendações de prudência — um parágrafo por frase
    _set(ws, "A9", _frases_paragraphs(dados.get("frases_h_rotulo")), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)
    _set(ws, "H9", _frases_paragraphs(dados.get("frases_p")), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)

    # primeiros socorros (10 pares disponíveis, linhas 35-54, 2 linhas por par)
    ps = dados.get("primeiros_socorros", {})
    start_row = 35
    for i, (label, key) in enumerate(_PRIMEIROS_SOCORROS_LABELS):
        row = start_row + (i * 2)
        conteudo = ps.get(key, "")
        if not conteudo:
            continue
        _set(ws, f"A{row}", label,
             alignment=Alignment(horizontal="left", vertical="center", wrap_text=True), font=_FONT_LABEL)
        _set(ws, f"C{row}", conteudo, alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)

    # combate a incêndios
    ci = dados.get("combate_incendios", {})
    _set(ws, "C57", ci.get("meios_extincao", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)
    _set(ws, "C59", ci.get("perigos_especiais", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)
    _set(ws, "C61", ci.get("recomendacoes", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)

    # derrame
    dr = dados.get("derrame", {})
    _set(ws, "A66", dr.get("precaucoes_ambientais", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)
    _set(ws, "H66", dr.get("metodos_limpeza", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)

    # tratamento e eliminação de resíduos
    _set(ws, "A77", dados.get("residuos", ""), alignment=_WRAP_TOP_LEFT, font=_FONT_VALUE)

    # manuseamento e armazenamento — rótulo a negrito + conteúdo normal, tudo a preto
    ma = dados.get("manuseamento_armazenamento", {})
    _set_label_plus_content(ws, "A87", "MANUSEAMENTO:", ma.get("manuseamento", ""),
                             alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))
    _set_label_plus_content(ws, "A95", "ARMAZENAMENTO:", ma.get("armazenamento", ""),
                             alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))


def fill_frases_sheet(ws, pairs):
    """limpa as linhas de dados existentes (a partir da linha 2) e escreve
    os pares (codigo, texto) extraídos, mantendo o cabeçalho da linha 1.
    o texto vai a preto e sem negrito (não é título)."""
    max_existing = ws.max_row
    for row in range(2, max_existing + 1):
        ws[f"A{row}"] = None
        ws[f"B{row}"] = None
    for i, (codigo, texto) in enumerate(pairs):
        row = 2 + i
        ws[f"A{row}"] = codigo
        ws[f"A{row}"].font = _FONT_LABEL
        ws[f"B{row}"] = texto
        ws[f"B{row}"].font = _FONT_VALUE
        ws[f"B{row}"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)


def build_excel(dados, logo_path=None):
    """gera o ficheiro excel final em memória a partir do template e dos
    dados extraídos da fds. devolve um io.bytesio pronto para download."""
    wb = load_workbook(TEMPLATE_PATH)

    ficha = wb["Ficha resumida"]
    fill_ficha_resumida(ficha, dados)

    fill_frases_sheet(wb["FRASES H"], dados.get("frases_h_classificacao", []))
    fill_frases_sheet(wb["FRASES P"], dados.get("frases_p", []))

    # nota: as folhas "símbolos" e "epi's" não são preenchidas por decisão
    # de âmbito do projeto (ver instruções do utilizador).

    if logo_path:
        try:
            from openpyxl.drawing.image import Image as XLImage
            img = XLImage(logo_path)
            img.width = 90
            img.height = 89
            ficha["A1"].value = None
            ficha.add_image(img, "A1")
        except Exception:
            # se a imagem falhar por qualquer razão, o resto do ficheiro
            # continua a ser gerado normalmente.
            pass

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer
