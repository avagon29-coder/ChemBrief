# ChemBrief

Transforma fichas de dados de segurança (FDS/SDS, formato REACH/CLP) em PDF
num resumo Excel de 5 folhas, pronto para consulta rápida.

## Stack
- **Backend:** Python (Flask, pdfplumber, openpyxl)
- **Frontend:** HTML + CSS + JS puro (sem frameworks)

## Como funciona
1. O utilizador carrega um PDF de FDS na página web.
2. `app/core/parser.py` extrai o texto do PDF e localiza as 16 secções
   regulamentares (`SECÇÃO 1:` … `SECÇÃO 16:`), aplicando expressões
   regulares para retirar: palavra-sinal, frases H e P, EPI's, primeiros
   socorros, combate a incêndios, medidas em caso de derrame, eliminação de
   resíduos e regras de manuseamento/armazenagem.
3. `app/core/excel_builder.py` recebe esses dados e constrói o `.xlsx` com
   as folhas: **Ficha resumida**, **FRASES H**, **FRASES P**, **SÍMBOLOS**,
   **EPI'S**.
4. O ficheiro fica disponível para download imediato.

## Instalar e correr localmente

```bash
cd chembrief
python3 -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate
pip install -r requirements.txt

cd app
python3 main.py
```

Abrir http://127.0.0.1:5000 no browser.

## Estrutura do projeto

```
chembrief/
├── app/
│   ├── core/
│   │   ├── __init__.py
│   │   ├── parser.py          # extrai dados do pdf
│   │   └── excel_builder.py   # injecta dados no modelo excel
│   ├── static/
│   │   ├── css/
│   │   │   └── style.css
│   │   ├── img/
│   │   │   └── logo.png
│   │   └── js/
│   │       └── script.js
│   ├── templates/
│   │   └── index.html         # interface web html
│   └── main.py                # servidor flask
├── Folha Resumo Modelo.xlsx   # modelo base do excel na raiz
├── requirements.txt
├── Procfile                   # necessário para o render
└── README.md
```

## Pontos importantes / limitações atuais

- **O parser foi construído e testado com a estrutura da ficha de exemplo
  fornecida** (formato REACH/CLP a 16 secções, cabeçalhos `SECÇÃO N:`).
  Fichas de outros fornecedores costumam seguir a mesma estrutura
  regulamentar, mas pequenas variações de redação (títulos ligeiramente
  diferentes, ordem alternativa) podem falhar a extração de algum campo —
  nesse caso, esse campo fica em branco ("—") em vez de inventar dados.
- **Pictogramas GHS**: como o texto do PDF normalmente não contém as
  imagens dos pictogramas (só o texto das frases H), o ChemBrief **deduzia**
  os pictogramas aplicáveis a partir dos códigos H identificados (ex: H314
  → corrosivo). Isto cobriria a maioria dos casos mas é uma aproximação, não
  uma leitura direta da imagem impressa na ficha.
- **Nº CAS**: uma mistura não tem um único CAS — a ficha resumida mostra o
  CAS do primeiro componente listado na tabela de composição (Secção 3) e
  também a lista completa de CAS de todos os componentes.
- **PDFs digitalizados (imagem, sem texto selecionável)** não são
  suportados nesta versão — o `pdfplumber` só lê texto real do PDF. Se
  precisares de suportar fichas escaneadas, adiciona OCR (ex: `pytesseract`)
  antes da extração.
- Ficheiros com mais de 25 MB são rejeitados (ajustável em `main.py`,
  `MAX_CONTENT_LENGTH`).

## Próximos passos sugeridos
- Testar com fichas de segurança de outros fornecedores para robustecer os
  regex do parser.
- Adicionar as imagens reais dos 9 pictogramas GHS em
  `app/static/img/pictograms/` (GHS01.png … GHS09.png) para que apareçam
  visualmente na folha "SÍMBOLOS".
- Suporte a processamento em lote (vários PDFs de uma vez).
