"""
ChemBrief - excel_builder.py
Constrói o ficheiro Excel de saída (5 folhas) a partir dos dados estruturados
devolvidos por parser.parse_fds().
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
import os

FONT_NAME = "Arial"

COLOR_DANGER = "C00000"      # PERIGO
COLOR_WARNING = "E36C0A"     # ATENÇÃO
COLOR_HEADER_BG = "1F3864"
COLOR_HEADER_FG = "FFFFFF"
COLOR_SECTION_BG = "D9E1F2"
COLOR_SUBTLE = "F2F2F2"

THIN = Side(style="thin", color="B7B7B7")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _title_font(size=14, color=COLOR_HEADER_FG, bold=True):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color)


def _label_font(size=10, bold=True, color="000000"):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color)


def _body_font(size=10, bold=False, color="000000"):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color)


def _fill(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _wrap(cell):
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")


def _set_col_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _section_header(ws, row, col_span, text, fill=COLOR_SECTION_BG):
    cell = ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_span)
    cell.font = _label_font(size=11, bold=True)
    cell.fill = _fill(fill)
    _wrap(cell)
    ws.row_dimensions[row].height = 18
    return row + 1


def _kv_row(ws, row, label, value, col_span=4, label_width_cols=1):
    lbl = ws.cell(row=row, column=1, value=label)
    lbl.font = _label_font()
    lbl.fill = _fill(COLOR_SUBTLE)
    _wrap(lbl)

    val = ws.cell(row=row, column=1 + label_width_cols, value=value or "—")
    if col_span - label_width_cols > 1:
        ws.merge_cells(
            start_row=row, start_column=1 + label_width_cols,
            end_row=row, end_column=col_span,
        )
    val.font = _body_font()
    _wrap(val)
    ws.row_dimensions[row].height = max(16, 14 * (1 + (len(value or "") // 90)))
    return row + 1


def _logo_placeholder(ws, row=1, col=1):
    """
    Insere o texto/logotipo ChemBrief no cabeçalho.
    Se existir um ficheiro de logo em app/static/img/logo.png, insere a imagem;
    caso contrário, escreve o nome estilizado como texto.
    """
    logo_path = os.path.join(os.path.dirname(__file__), "..", "static", "img", "logo.png")
    if os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.height = 40
            img.width = 140
            ws.add_image(img, f"{get_column_letter(col)}{row}")
            return
        except Exception:
            pass
    cell = ws.cell(row=row, column=col, value="ChemBrief")
    cell.font = Font(name=FONT_NAME, size=18, bold=True, color=COLOR_HEADER_FG)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)


def build_ficha_resumida(wb: Workbook, data: dict):
    ws = wb.active
    ws.title = "Ficha resumida"
    _set_col_widths(ws, [26, 34, 26, 34])

    header = data["header"]
    palavra = (header.get("palavra_sinal") or "").upper()
    signal_color = COLOR_DANGER if palavra == "PERIGO" else (COLOR_WARNING if palavra == "ATENÇÃO" else "808080")

    # --- Cabeçalho ---
    ws.row_dimensions[1].height = 34
    for c in range(1, 5):
        ws.cell(row=1, column=c).fill = _fill(COLOR_HEADER_BG)
    _logo_placeholder(ws, row=1, col=1)

    ws.merge_cells("C1:D1")
    signal_cell = ws.cell(row=1, column=3, value=f"⚠ {palavra or 'N/D'}")
    signal_cell.font = Font(name=FONT_NAME, size=16, bold=True, color="FFFFFF")
    signal_cell.fill = _fill(signal_color)
    signal_cell.alignment = Alignment(horizontal="center", vertical="center")

    row = 3
    row = _kv_row(ws, row, "Nome do Produto", header.get("nome_produto"))
    row = _kv_row(ws, row, "Data da Ficha", header.get("data_ficha"))
    row = _kv_row(ws, row, "Nº CAS (principal)", header.get("cas_principal"))
    row = _kv_row(ws, row, "Nº CAS (todos os componentes)", ", ".join(header.get("cas_todos", [])))
    row = _kv_row(ws, row, "Código do Produto", header.get("codigo_produto"))
    row += 1

    # --- Advertências de perigo (Frases H) ---
    row = _section_header(ws, row, 4, "ADVERTÊNCIAS DE PERIGO (FRASES H — SECÇÃO 2)")
    for h in data["frases_h"]:
        row = _kv_row(ws, row, h["codigo"], h["descricao"])
    if not data["frases_h"]:
        row = _kv_row(ws, row, "—", "Nenhuma frase H identificada")
    row += 1

    # --- Recomendações de prudência (Frases P) ---
    row = _section_header(ws, row, 4, "RECOMENDAÇÕES DE PRUDÊNCIA (FRASES P — SECÇÃO 2)")
    for p in data["frases_p"]:
        row = _kv_row(ws, row, p["codigo"], p["descricao"])
    if not data["frases_p"]:
        row = _kv_row(ws, row, "—", "Nenhuma frase P identificada")
    row += 1

    # --- Proteção individual (EPIs) ---
    row = _section_header(ws, row, 4, "PROTEÇÃO INDIVIDUAL (EPI's — SECÇÃO 8)")
    for e in data["epis"]:
        row = _kv_row(ws, row, e["tipo"], e["descricao"])
    if not data["epis"]:
        row = _kv_row(ws, row, "—", "Não especificado na ficha")
    row += 1

    # --- Primeiros socorros / Emergência ---
    row = _section_header(ws, row, 4, "PRIMEIROS SOCORROS  |  EMERGÊNCIA: 112")
    fa = data["primeiros_socorros"]
    row = _kv_row(ws, row, "Inalação", fa.get("inalacao"))
    row = _kv_row(ws, row, "Pele", fa.get("pele"))
    row = _kv_row(ws, row, "Olhos", fa.get("olhos"))
    row = _kv_row(ws, row, "Ingestão", fa.get("ingestao"))
    row += 1

    # --- Combate a incêndios ---
    row = _section_header(ws, row, 4, "MEDIDAS DE COMBATE A INCÊNDIOS (SECÇÃO 5)")
    fi = data["combate_incendios"]
    row = _kv_row(ws, row, "Meios de Extinção", fi.get("meios_extincao"))
    row = _kv_row(ws, row, "Perigos Especiais", fi.get("perigos_especiais"))
    row = _kv_row(ws, row, "Recomendações", fi.get("recomendacoes"))
    row += 1

    # --- Derrame ---
    row = _section_header(ws, row, 4, "MEDIDAS EM CASO DE DERRAME (SECÇÃO 6)")
    sp = data["derrame"]
    row = _kv_row(ws, row, "Precauções Ambientais", sp.get("precaucoes_ambientais"))
    row = _kv_row(ws, row, "Confinamento e Limpeza", sp.get("confinamento_limpeza"))
    row += 1

    # --- Tratamento e eliminação de resíduos ---
    row = _section_header(ws, row, 4, "TRATAMENTO E ELIMINAÇÃO DE RESÍDUOS (SECÇÃO 13)")
    row = _kv_row(ws, row, "Eliminação", data.get("residuos"))
    row += 1

    # --- Manuseamento e armazenagem ---
    row = _section_header(ws, row, 4, "REGRAS DE MANUSEAMENTO E ARMAZENAGEM (SECÇÃO 7)")
    ma = data["manuseamento_armazenagem"]
    row = _kv_row(ws, row, "Manuseamento", ma.get("manuseamento"))
    row = _kv_row(ws, row, "Armazenagem", ma.get("armazenagem"))

    ws.freeze_panes = "A2"
    return ws


def build_frases_h(wb: Workbook, data: dict):
    ws = wb.create_sheet("FRASES H")
    _set_col_widths(ws, [12, 60, 16])
    headers = ["Código", "Descrição", "Pictograma associado"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = _title_font(size=11)
        c.fill = _fill(COLOR_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    row = 2
    for h in data["frases_h"]:
        ws.cell(row=row, column=1, value=h["codigo"]).font = _label_font()
        desc_cell = ws.cell(row=row, column=2, value=h["descricao"])
        desc_cell.font = _body_font()
        _wrap(desc_cell)
        ws.cell(row=row, column=3, value=h["pictograma"]).font = _body_font()
        for c in range(1, 4):
            ws.cell(row=row, column=c).border = BORDER_ALL
        row += 1
    ws.freeze_panes = "A2"
    return ws


def build_frases_p(wb: Workbook, data: dict):
    ws = wb.create_sheet("FRASES P")
    _set_col_widths(ws, [18, 70])
    headers = ["Código", "Descrição"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = _title_font(size=11)
        c.fill = _fill(COLOR_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    row = 2
    for p in data["frases_p"]:
        ws.cell(row=row, column=1, value=p["codigo"]).font = _label_font()
        desc_cell = ws.cell(row=row, column=2, value=p["descricao"])
        desc_cell.font = _body_font()
        _wrap(desc_cell)
        for c in range(1, 3):
            ws.cell(row=row, column=c).border = BORDER_ALL
        row += 1
    ws.freeze_panes = "A2"
    return ws


def build_simbolos(wb: Workbook, data: dict):
    ws = wb.create_sheet("SÍMBOLOS")
    _set_col_widths(ws, [14, 30, 50])
    headers = ["Código GHS", "Nome do Pictograma", "Frases H associadas"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = _title_font(size=11)
        c.fill = _fill(COLOR_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    row = 2
    img_dir = os.path.join(os.path.dirname(__file__), "..", "static", "img", "pictograms")
    for p in data["pictogramas"]:
        ws.cell(row=row, column=1, value=p["codigo"]).font = _label_font()
        ws.cell(row=row, column=2, value=p["nome"]).font = _body_font()
        assoc_cell = ws.cell(row=row, column=3, value=", ".join(p["frases_h_associadas"]))
        assoc_cell.font = _body_font()
        _wrap(assoc_cell)

        # tenta inserir a imagem do pictograma, se existir localmente
        img_path = os.path.join(img_dir, f"{p['codigo']}.png")
        if os.path.exists(img_path):
            try:
                img = XLImage(img_path)
                img.height = 40
                img.width = 40
                ws.add_image(img, f"D{row}")
            except Exception:
                pass

        for c in range(1, 4):
            ws.cell(row=row, column=c).border = BORDER_ALL
        ws.row_dimensions[row].height = 32
        row += 1

    if not data["pictogramas"]:
        ws.cell(row=2, column=1, value="Nenhum pictograma identificado a partir das frases H.")
    ws.freeze_panes = "A2"
    return ws


def build_epis(wb: Workbook, data: dict):
    ws = wb.create_sheet("EPI'S")
    _set_col_widths(ws, [26, 70])
    headers = ["Tipo de Proteção", "Descrição / Especificação"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = _title_font(size=11)
        c.fill = _fill(COLOR_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    row = 2
    for e in data["epis"]:
        ws.cell(row=row, column=1, value=e["tipo"]).font = _label_font()
        desc_cell = ws.cell(row=row, column=2, value=e["descricao"])
        desc_cell.font = _body_font()
        _wrap(desc_cell)
        for c in range(1, 3):
            ws.cell(row=row, column=c).border = BORDER_ALL
        row += 1
    if not data["epis"]:
        ws.cell(row=2, column=1, value="Nenhum EPI especificado na ficha.")
    ws.freeze_panes = "A2"
    return ws


def build_workbook(data: dict, output_path: str) -> str:
    """Constrói o workbook completo (5 folhas) e grava em output_path."""
    wb = Workbook()
    build_ficha_resumida(wb, data)
    build_frases_h(wb, data)
    build_frases_p(wb, data)
    build_simbolos(wb, data)
    build_epis(wb, data)
    wb.save(output_path)
    return output_path
