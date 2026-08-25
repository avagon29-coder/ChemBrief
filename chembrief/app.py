import io
import re
from pathlib import Path
from typing import BinaryIO

import pdfplumber
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment


BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "Folha Resumo Modelo.xlsx"

LOGO_CANDIDATES = [
    BASE_DIR / "logo_chembrief.png",
    BASE_DIR / "logo.png",
    BASE_DIR / "biblioteca" / "logo_chembrief.png",
]

MAX_FILE_SIZE_MB = 25


st.set_page_config(
    page_title="ChemBrief",
    page_icon="🧪",
    layout="wide",
)


def clean_text(value: str) -> str:
    """normaliza o texto extraído do pdf."""
    if not value:
        return ""
    value = re.sub(r"\s*\n\s*", " ", value)
    value = re.sub(r"\s{2,}", " ", value)
    return value.strip()


def find_first(pattern: str, text: str, flags=re.IGNORECASE) -> str:
    """devolve a primeira ocorrência de uma expressão regular."""
    match = re.search(pattern, text, flags)
    return clean_text(match.group(1)) if match else ""


def extract_pdf_text(pdf_file: BinaryIO) -> str:
    """extrai o texto completo do pdf sem criar ficheiros temporários."""
    pdf_file.seek(0)
    chunks = []
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            if page_text:
                chunks.append(page_text)
    return "\n".join(chunks)


def split_sections(text: str) -> dict[int, str]:
    """divide a fds nas suas secções regulamentares."""
    pattern = re.compile(r"SEC[ÇC][ÃA]O\s+(\d{1,2})\s*:\s*", re.IGNORECASE)
    matches = list(pattern.finditer(text))
    sections = {}

    for index, match in enumerate(matches):
        number = int(match.group(1))
        if not 1 <= number <= 16:
            continue
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        sections[number] = text[start:end].strip()

    return sections


def parse_header(text: str, section_2: str, section_3: str) -> dict:
    """extrai os dados principais da fds."""
    product_name = find_first(
        r"Nome\s+(?:comercial|do\s+Produto)\s*:\s*(.+)", text
    )
    if not product_name:
        product_name = find_first(
            r"Nome\s+(?:do\s+produto|comercial)\s*[:\-]\s*(.+)", text
        )

    return {
        "nome_produto": product_name,
        "data_ficha": find_first(
            r"Data\s+de\s+Revis[ãa]o\s*:\s*([\d/\.\-]+)", text
        ),
        "palavra_sinal": find_first(
            r"Palavra[-\s]sinal\s*:\s*([A-ZÀ-Ú]+)", section_2
        ),
        "codigo_produto": find_first(
            r"C[óo]digo\s+(?:do\s+Produto|produto)\s*:\s*(\S+)", text
        ),
        "cas_todos": list(dict.fromkeys(
            re.findall(r"\b\d{2,7}-\d{2}-\d\b", section_3)
        )),
    }


def parse_h_phrases(section_2: str, full_text: str) -> list[dict]:
    """extrai as frases h da secção 2."""
    codes = list(dict.fromkeys(
        match.group(0) for match in re.finditer(r"\bH\d{3}\b", section_2)
    ))

    descriptions = {}
    for match in re.finditer(
        r"\b(H\d{3})\s*[:\-]\s*([^\n]+)", full_text, re.IGNORECASE
    ):
        descriptions.setdefault(
            match.group(1).upper(), clean_text(match.group(2))
        )

    return [
        {"codigo": code, "descricao": descriptions.get(code, "")}
        for code in codes
    ]


def parse_p_phrases(section_2: str) -> list[dict]:
    """extrai as frases p da secção 2."""
    pattern = re.compile(
        r"(?:•\s*)?((?:P\d{3})(?:\+P\d{3})*)\s*[:\-]\s*"
        r"([^\n]+(?:\n(?!\s*(?:•\s*)?P\d{3})[^\n]+)*)",
        re.IGNORECASE,
    )

    return [
        {
            "codigo": match.group(1).strip(),
            "descricao": clean_text(match.group(2)),
        }
        for match in pattern.finditer(section_2)
    ]


def parse_first_aid(section_4: str) -> dict:
    """extrai os dados de primeiros socorros."""
    return {
        "inalacao": find_first(
            r"Em\s+caso\s+de\s+inala[çc][ãa]o[^:]*:\s*"
            r"([^\n]+(?:\n(?!Em\s+caso|Se\s+entrar|4\.[23])[^\n]+)*)",
            section_4,
        ),
        "pele": find_first(
            r"Em\s+caso\s+de\s+contacto\s+com\s+a\s+pele\s*:\s*"
            r"([^\n]+(?:\n(?!Se\s+entrar|Em\s+caso|4\.[23])[^\n]+)*)",
            section_4,
        ),
        "olhos": find_first(
            r"(?:Se\s+entrar\s+em\s+contacto\s+com\s+os\s+olhos|"
            r"Em\s+caso\s+de\s+contacto\s+com\s+os\s+olhos)\s*:\s*"
            r"([^\n]+(?:\n(?!Em\s+caso|4\.[23])[^\n]+)*)",
            section_4,
        ),
        "ingestao": find_first(
            r"Em\s+caso\s+de\s+ingest[ãa]o\s*:\s*"
            r"([^\n]+(?:\n(?!4\.[23])[^\n]+)*)",
            section_4,
        ),
    }


def parse_fire_fighting(section_5: str) -> dict:
    """extrai os dados de combate a incêndios."""
    return {
        "meios_extincao": find_first(
            r"Meios\s+adequados\s+de\s+extin[çc][ãa]o\s*:\s*"
            r"([^\n]+(?:\n(?!Meios\s+inadequados|5\.2)[^\n]+)*)",
            section_5,
        ),
        "perigos_especiais": find_first(
            r"Perigos\s+espec[íi]ficos\s+para\s+combate\s+a\s+"
            r"inc[êe]ndios\s*:\s*([^\n]+(?:\n(?!5\.3)[^\n]+)*)",
            section_5,
        ),
        "recomendacoes": find_first(
            r"Equipamento\s+especial\s+de\s+prote[çc][ãa]o\s+"
            r"a\s+utilizar\s*:\s*([^\n]+(?:\n(?!Informa[çc][õo]es)[^\n]+)*)",
            section_5,
        ),
    }


def parse_spill(section_6: str) -> dict:
    """extrai os dados relativos a derrames."""
    return {
        "precaucoes_ambientais": find_first(
            r"Precau[çc][õo]es\s+a\s+n[íi]vel\s+ambiental\s*:\s*"
            r"([^\n]+(?:\n(?!6\.3)[^\n]+)*)",
            section_6,
        ),
        "confinamento_limpeza": find_first(
            r"M[ée]todos\s+de\s+limpeza\s*:\s*"
            r"([^\n]+(?:\n(?!6\.4)[^\n]+)*)",
            section_6,
        ),
    }


def parse_waste(section_13: str) -> str:
    """extrai a informação de tratamento e eliminação."""
    return find_first(
        r"Produto/Res[íi]duos\s*:\s*"
        r"([^\n]+(?:\n(?!C[óo]digo\s+do\s+Cat[áa]logo|Embalagens)[^\n]+)*)",
        section_13,
    )


def parse_handling_storage(section_7: str) -> dict:
    """extrai manuseamento e armazenamento."""
    return {
        "manuseamento": find_first(
            r"Informa[çc][ãa]o\s+para\s+um\s+manuseamento\s+"
            r"seguro\s*:\s*([^\n]+(?:\n(?!Orienta[çc][ãa]o|Medidas)[^\n]+)*)",
            section_7,
        ),
        "armazenamento": find_first(
            r"Requisitos\s+para\s+[áa]reas\s+de\s+armazenagem"
            r"(?:\s+e\s+recipientes)?\s*:\s*"
            r"([^\n]+(?:\n(?!Informa[çc][õo]es\s+suplementares|"
            r"Temperatura)[^\n]+)*)",
            section_7,
        ),
    }


def extract_fds_data(pdf_bytes: bytes) -> dict:
    """processa uma fds diretamente a partir da memória."""
    full_text = extract_pdf_text(io.BytesIO(pdf_bytes))
    sections = split_sections(full_text)

    section_2 = sections.get(2, "")
    section_3 = sections.get(3, "")
    section_4 = sections.get(4, "")
    section_5 = sections.get(5, "")
    section_6 = sections.get(6, "")
    section_7 = sections.get(7, "")
    section_13 = sections.get(13, "")

    return {
        "header": parse_header(full_text, section_2, section_3),
        "frases_h": parse_h_phrases(section_2, full_text),
        "frases_p": parse_p_phrases(section_2),
        "primeiros_socorros": parse_first_aid(section_4),
        "combate_incendios": parse_fire_fighting(section_5),
        "derrame": parse_spill(section_6),
        "residuos": parse_waste(section_13),
        "manuseamento_armazenamento": parse_handling_storage(section_7),
    }


def set_cell_text(worksheet, cell_coordinate, value):
    # verificar se a celula faz parte de um intervalo unido
    cell = worksheet[cell_coordinate]
    
    if type(cell).__name__ == 'MergedCell':
        # localizar a celula principal (canto superior esquerdo) do intervalo unido
        for merged_range in worksheet.merged_cells.ranges:
            if cell_coordinate in merged_range:
                top_left_cell = worksheet.cell(row=merged_range.min_row, column=merged_range.min_col)
                top_left_cell.value = value or ""
                return
    
    # atribuição normal caso nao seja uma merged cell secundaria
    cell.value = value or ""


def fill_ficha_resumida(workbook, data: dict) -> None:
    """preenche apenas as áreas permitidas da ficha resumida."""
    worksheet = workbook["Ficha resumida"]
    header = data["header"]

    set_cell_text(worksheet, "D3", header.get("nome_produto", ""))
    set_cell_text(worksheet, "M4", header.get("palavra_sinal", ""))
    set_cell_text(worksheet, "J5", header.get("data_ficha", ""))
    set_cell_text(worksheet, "B6", ", ".join(header.get("cas_todos", [])))

    h_lines = [
        f'{item["codigo"]}: {item["descricao"]}'.strip()
        for item in data.get("frases_h", [])
    ]
    set_cell_text(worksheet, "A9", "\n".join(h_lines))

    p_lines = [
        f'{item["codigo"]}: {item["descricao"]}'.strip()
        for item in data.get("frases_p", [])
    ]
    set_cell_text(worksheet, "H9", "\n".join(p_lines))

    first_aid = data["primeiros_socorros"]
    for row, label, value in [
        (35, "Inalação", first_aid.get("inalacao", "")),
        (37, "Contacto com a pele", first_aid.get("pele", "")),
        (39, "Contacto com os olhos", first_aid.get("olhos", "")),
        (41, "Ingestão", first_aid.get("ingestao", "")),
    ]:
        set_cell_text(worksheet, f"A{row}", label)
        set_cell_text(worksheet, f"C{row}", value)

    fire = data["combate_incendios"]
    set_cell_text(worksheet, "C57", fire.get("meios_extincao", ""))
    set_cell_text(worksheet, "C59", fire.get("perigos_especiais", ""))
    set_cell_text(worksheet, "C61", fire.get("recomendacoes", ""))

    spill = data["derrame"]
    set_cell_text(worksheet, "A66", spill.get("precaucoes_ambientais", ""))
    set_cell_text(worksheet, "H66", spill.get("confinamento_limpeza", ""))

    set_cell_text(worksheet, "A77", data.get("residuos", ""))

    handling = data["manuseamento_armazenamento"]
    set_cell_text(worksheet, "A87", "MANUSEAMENTO:")
    set_cell_text(worksheet, "A88", handling.get("manuseamento", ""))
    set_cell_text(worksheet, "A95", "ARMAZENAMENTO:")
    set_cell_text(worksheet, "A96", handling.get("armazenamento", ""))


def fill_phrase_sheet(workbook, sheet_name: str, rows: list[dict]) -> None:
    """preenche uma folha de frases preservando a estrutura do template."""
    worksheet = workbook[sheet_name]

    for row_index, item in enumerate(rows, start=2):
        worksheet.cell(row=row_index, column=1, value=item["codigo"])
        worksheet.cell(row=row_index, column=2, value=item["descricao"])
        worksheet.cell(row=row_index, column=2).alignment = Alignment(
            vertical="top",
            wrap_text=True,
        )


def build_excel(data: dict) -> bytes:
    """carrega o template e devolve o excel preenchido em memória."""
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(
            f"template não encontrado: {TEMPLATE_PATH.name}"
        )

    workbook = load_workbook(
        io.BytesIO(TEMPLATE_PATH.read_bytes()),
        data_only=False,
    )

    fill_ficha_resumida(workbook, data)
    fill_phrase_sheet(workbook, "FRASES H", data["frases_h"])
    fill_phrase_sheet(workbook, "FRASES P", data["frases_p"])

    # as áreas de proteção individual, símbolos/pictogramas e epi's
    # não são extraídas nem preenchidas pelo chembrief

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


def find_logo() -> Path | None:
    """procura o logótipo nas localizações suportadas."""
    return next((path for path in LOGO_CANDIDATES if path.exists()), None)


def render_header() -> None:
    """renderiza o cabeçalho da aplicação."""
    logo = find_logo()
    if logo:
        st.image(str(logo), width=190)

    st.title("ChemBrief")
    st.caption(
        "transformação automática de fichas de dados de segurança "
        "em resumos excel."
    )


def render_footer() -> None:
    """renderiza o rodapé da aplicação."""
    st.markdown("---")
    st.markdown(
        """
        <div style="
            text-align:center;
            color:#777;
            font-size:0.85rem;
            padding:1rem 0 0.5rem 0;
        ">
            Vitória Gonçalves - SHE Summer Trainee - Factory of Avanca - Nestlé (2026)
        </div>
        """,
        unsafe_allow_html=True,
    )


def main() -> None:
    """executa a aplicação."""
    render_header()

    st.markdown("### carregar ficha de dados de segurança")

    uploaded_file = st.file_uploader(
        "seleciona uma FDS em formato PDF",
        type=["pdf"],
        help="o ficheiro será processado diretamente em memória.",
    )

    if uploaded_file is not None:
        size_mb = uploaded_file.size / (1024 * 1024)
        if size_mb > MAX_FILE_SIZE_MB:
            st.error(f"o ficheiro excede o limite de {MAX_FILE_SIZE_MB} mb.")
            render_footer()
            return
        st.success(f"ficheiro carregado: {uploaded_file.name}")

    process_button = st.button(
        "processar FDS",
        type="primary",
        use_container_width=True,
        disabled=uploaded_file is None,
    )

    if process_button and uploaded_file is not None:
        try:
            with st.spinner("a extrair informação da FDS..."):
                data = extract_fds_data(uploaded_file.getvalue())

            with st.spinner("a preencher o modelo excel..."):
                excel_bytes = build_excel(data)

            product_name = data["header"].get("nome_produto") or "FDS"
            safe_name = re.sub(r"[^A-Za-z0-9À-ÿ _-]", "", product_name).strip()
            safe_name = re.sub(r"\s+", "_", safe_name)
            filename = f"ChemBrief_{safe_name[:60] or 'FDS'}.xlsx"

            st.success("processamento concluído com sucesso.")

            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric(
                    "produto",
                    data["header"].get("nome_produto") or "não identificado",
                )
            with col2:
                st.metric("frases h", len(data["frases_h"]))
            with col3:
                st.metric("frases p", len(data["frases_p"]))

            st.download_button(
                "descarregar excel preenchido",
                data=excel_bytes,
                file_name=filename,
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                type="primary",
                use_container_width=True,
            )

        except Exception as error:
            st.error("ocorreu um erro durante o processamento da FDS.")
            st.exception(error)

    render_footer()


if __name__ == "__main__":
    main()
