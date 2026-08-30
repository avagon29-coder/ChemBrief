# ChemBrief

Ferramenta interna para converter Fichas de Dados de Segurança (FDS/SDS) em
PDF num ficheiro Excel normalizado de 5 abas, a partir do modelo
`Folha Resumo Modelo.xlsx`.

Desenvolvida no âmbito do estágio em SHE (Safety, Health and Environment) na
fábrica de Avanca da Nestlé (2026).

---

## 1. O que faz

1. Recebe uma FDS em PDF (upload na página web).
2. Lê o texto do PDF em memória (`pdfplumber`) e identifica as secções
   normalizadas (1–16) da FDS.
3. Extrai os campos relevantes (ver secção 3) e injeta-os no modelo Excel
   `Folha Resumo Modelo.xlsx`, preservando 100% das cores, tipos de letra,
   limites e estrutura das 5 abas: `Ficha resumida`, `FRASES H`, `FRASES P`,
   `SÍMBOLOS` e `EPI'S`.
4. Devolve o `.xlsx` gerado para download — nada é escrito em disco durante
   o processamento (tudo corre em `io.BytesIO`).

## 2. Estrutura do projeto

```
chembrief/
├── app/
│   ├── core/
│   │   ├── parser.py          # extração dos dados do PDF via pdfplumber
│   │   └── excel_builder.py   # injeção dos dados no modelo openpyxl
│   ├── static/{css,img}/      # UI/UX
│   ├── templates/index.html   # interface web
│   └── main.py                # rotas e app Flask
├── Folha Resumo Modelo.xlsx   # modelo base (NÃO apagar/mover)
├── requirements.txt
├── Procfile                   # deploy no Render (gunicorn)
├── start.bat                  # arranque local (Windows, 1 clique)
└── README.md
```

## 3. Campos extraídos (e onde vão parar)

| Campo | Secção da FDS | Célula/aba de destino |
|---|---|---|
| Data da Ficha (data de impressão) | Cabeçalho | `Ficha resumida!J5` |
| Nome do Produto | Secção 1 | `Ficha resumida!D3` |
| Palavra-sinal | Secção 2 | `Ficha resumida!M4` |
| Nº CAS | Secção 3 (ou 1) | `Ficha resumida!B6` |
| Advertências de perigo (Frases H) | Secção 2 | `Ficha resumida!A9` + aba `FRASES H` |
| Recomendações de prudência (Frases P) | Secção 2/3 | `Ficha resumida!H9` + aba `FRASES P` |
| Primeiros socorros (inalação/pele/olhos/ingestão) | Secção 4 | `Ficha resumida!C35,C37,C39,C41` |
| Combate a incêndios | Secção 5 | `Ficha resumida!C57,C59,C61` |
| Fuga acidental / derrame | Secção 6 | `Ficha resumida!A66,H66` |
| Manuseamento e armazenamento | Secção 7 | `Ficha resumida!A87,A95` |
| Tratamento de resíduos | Secção 13 | `Ficha resumida!A77` |

O mapeamento completo está centralizado em `CELL_MAP` /
`FIRST_AID_ROWS` no início de `app/core/excel_builder.py` — ajusta ali se o
modelo Excel mudar de estrutura no futuro.

**Nunca preenchidos** (exclusão de negócio deliberada, ver secção 8):
Proteção Individual (Secção 8), aba `SÍMBOLOS`, aba `EPI'S`.

**Dado não encontrado:** a célula recebe sempre o texto exato
`"não foi encontrado"` (nunca "preencher manualmente").

## 4. Correr localmente

### Windows (recomendado)
Duplo clique em `start.bat`. O script cria o ambiente virtual (na primeira
vez), instala as dependências, arranca o servidor Flask e abre o browser em
`http://localhost:5000`.

### Manual (qualquer SO)
```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python -m flask --app app.main run --debug
```

## 5. Deploy no Render

O projeto já inclui `requirements.txt` e `Procfile` prontos:

1. Cria um novo **Web Service** no Render, apontando para este repositório.
2. Build Command: `pip install -r requirements.txt`
3. Start Command: já definido no `Procfile` (`gunicorn app.main:app`).
4. Garante que `Folha Resumo Modelo.xlsx` está na raiz do repositório (é
   carregado em tempo de execução a cada pedido — não precisa de base de
   dados nem storage persistente).

## 6. Escolhas técnicas

- **Flask, não Streamlit** — controlo total sobre o layout/UX pedido e
  deploy simples como serviço web "normal" no Render.
- **Processamento 100% em memória** (`io.BytesIO`) — sem ficheiros
  temporários em disco, mais seguro e mais simples de fazer *deploy* em
  ambientes com sistema de ficheiros efémero (como o Render).
- **openpyxl sobre o modelo existente** — nunca se cria um Excel do zero;
  carrega-se sempre `Folha Resumo Modelo.xlsx` e escreve-se apenas nas
  células-alvo, preservando toda a formatação original.
- **Extração por âncoras de texto, não por coordenadas fixas** — como o
  texto extraído de um PDF por `pdfplumber` não tem uma grelha fixa (o
  layout varia por FDS), o `parser.py` procura frases-âncora conhecidas de
  cada secção (ex: "Se inalado", "Meios adequados de extinção") em vez de
  depender de posições de página, tornando a extração mais tolerante a
  pequenas variações de formatação entre fornecedores.
- **Remoção genérica de cabeçalho/rodapé** — linhas que se repetem em mais
  de metade das páginas do PDF (ex: nome do fornecedor, "Página X de Y")
  são detetadas automaticamente e descartadas antes da extração, sem
  depender de um fornecedor específico.

## 7. Limitações conhecidas

- FDS digitalizadas como imagem (sem texto pesquisável) não são suportadas
  — o `pdfplumber` só lê texto real do PDF, não faz OCR.
- Pictogramas de perigo (Secção 8) são deliberadamente ignorados — decisão
  de negócio, ver secção 3 acima.
- FDS com uma estrutura de secções muito não-convencional podem resultar em
  mais campos assinalados como `"não foi encontrado"`; nesse caso, ajusta
  as listas de âncoras em `app/core/parser.py` (estão organizadas por
  secção, com comentários).

---
Vitória Gonçalves - SHE Summer Trainee - Factory of Avanca - Nestlé (2026)
