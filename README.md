# ChemBrief

Web app em **Flask** que recebe o PDF de uma Ficha de Dados de Segurança (FDS)
e devolve automaticamente uma cópia preenchida do template `Folha_Resumo_Modelo.xlsx`,
com as folhas:

- **Ficha resumida** — cabeçalho (produto, palavra-sinal, data, nº CAS), frases H e P,
  primeiros socorros, combate a incêndios, derrame, tratamento de resíduos e
  regras de manuseamento/armazenamento.
- **FRASES H** — lista completa código + descrição.
- **FRASES P** — lista completa código + descrição.

As folhas **SÍMBOLOS** e **EPI'S**, e a secção "Proteção Individual", ficam
propositadamente **por preencher** (fora do âmbito deste projeto).

## Estrutura do projeto

```
chembrief/
├── app.py                     # rotas flask (upload, processamento, download)
├── extractor.py                # extração de texto do pdf e parsing por regex
├── excel_filler.py             # preenchimento do template excel (openpyxl)
├── Folha_Resumo_Modelo.xlsx    # template original (NÃO apagar/mover)
├── requirements.txt
├── Procfile                    # comando de arranque para o render
├── templates/
│   └── index.html
└── static/
    ├── style.css
    └── logo_chembrief.png
```

## Como correr localmente

```bash
python -m venv venv
source venv/bin/activate        # no windows: venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Depois abre `http://localhost:5000` no browser.

## Deploy no Render

1. Faz push deste projeto (com o `Folha_Resumo_Modelo.xlsx` e o `logo_chembrief.png`
   incluídos) para um repositório no GitHub.
2. No Render, cria um novo **Web Service** apontado para esse repositório.
3. Configurações:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app` (já definido no `Procfile`)
   - **Runtime:** Python 3
4. (Opcional) Define a variável de ambiente `SECRET_KEY` com um valor aleatório.
5. Faz deploy — o Render atribui um URL público automaticamente.

## Notas importantes

- A extração é feita por expressões regulares ancoradas na estrutura-padrão
  das FDS portuguesas (CLP/REACH, secções 1 a 16). FDS de fornecedores com
  formatação muito diferente do padrão podem exigir ajustes nas regex em
  `extractor.py`.
- O ficheiro final é gerado inteiramente em memória (`io.BytesIO`), sem
  gravar nada em disco no servidor — seguro para o Render (sistema de
  ficheiros efémero).
- Recomenda-se sempre uma revisão manual da ficha gerada antes de uso oficial.
