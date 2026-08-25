# ChemBrief 

> **Gerador Automático de Fichas Resumo de Segurança Química (FDS)**
> https://chembrief.onrender.com/

O **ChemBrief** é uma aplicação web em Flask desenvolvida para automatizar e otimizar o processo de extração de dados de Fichas de Dados de Segurança (FDS/MSDS) em formato PDF, injetando as informações diretamente num modelo normalizado em Excel (`.xlsx`).

Este projeto foi desenvolvido por **Vitória Gonçalves** no âmbito do estágio em **SHE (Safety, Health and Environment)** na fábrica de Avanca da **Nestlé** (2026).

---

## Funcionalidades

* **Extração Automática:** Leitura inteligente de PDFs de FDS (identificação de Palavras-sinal, Nº CAS, Frases H e P, Medidas de Primeiros Socorros, Combate a Incêndios, Derrame, Resíduos e Manuseamento).
* **Integração com Modelo Standard:** Preenchimento direto do ficheiro `Folha Resumo Modelo.xlsx`, preservando todos os estilos, cores e formatações originais da empresa.
* **Processamento em Memória:** Geração e download do ficheiro Excel via *stream* de memória sem necessidade de guardar ficheiros temporários no servidor.
* **Escopo e Decisão Técnica de Negócio:** Exclusão deliberada das secções de Proteção Individual, Símbolos/Pictogramas e EPIs. Como a maioria das FDS apresenta os pictogramas exclusivamente em formato de imagem (sem texto descritivo associado), a implementação de OCR ou extração de imagens introduziria uma margem de erro elevada. Optou-se por garantir 100% de precisão nos dados extraídos, mantendo a estrutura do modelo Excel pronta para o processo sem comprometer a integridade da informação.

---

## Tecnologias Utilizadas

* **Linguagem:** Python 3.12+
* **Framework Web:** Flask
* **Processamento de PDF:** `pdfplumber`
* **Manipulação de Excel:** `openpyxl`
* **Servidor de Produção:** Gunicorn
* **Hospedagem / Deploy:** Render

---

## Estrutura do Projeto

```text
chembrief/
├── app/
│   ├── core/
│   │   ├── __init__.py
│   │   ├── parser.py          # Leitura e parsing do PDF
│   │   └── excel_builder.py   # Injeção de dados no modelo Excel
│   ├── static/
│   │   ├── css/
│   │   │   └── style.css      # Estilos da interface
│   │   └── img/
│   │       └── logo.png       # Logótipo da aplicação
│   ├── templates/
│   │   └── index.html         # Interface web
│   ├── __init__.py
│   └── main.py                # Ponto de entrada da aplicação Flask
├── Folha Resumo Modelo.xlsx   # Modelo base em Excel
├── requirements.txt           # Dependências do projeto
├── Procfile                   # Comando de arranque para o Render
└── README.md

```

---

## Como Executar Localmente

**1. Clonar o repositório:**

```bash
git clone https://github.com/o-teu-utilizador/chembrief.git
cd chembrief

```

**2. Criar e ativar um ambiente virtual:**

```bash
python -m venv venv
# No Windows:
venv\Scripts\activate
# No Linux/Mac:
source venv/bin/activate

```

**3. Instalar as dependências:**

```bash
pip install -r requirements.txt

```

**4. Executar a aplicação:**

```bash
python app/main.py

```

Aceda a `[http://127.0.0.1:5000](http://127.0.0.1:5000)` no seu navegador.

---

## Autoria e Créditos

Desenvolvido por **Vitória Gonçalves**

* **Função:** SHE Summer Trainee
* **Local:** Factory of Avanca - Nestlé
* **Ano:** 2026
