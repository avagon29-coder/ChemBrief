# ChemBrief

Web app em Streamlit para extrair informação de FDS em PDF e preencher o template Excel existente.

## executar localmente

```bash
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## deployment

No Streamlit Community Cloud, selecionar `app.py` como ficheiro principal.

O template `Folha Resumo Modelo.xlsx` deve permanecer na raiz do projeto.

O processamento não recolhe nem preenche Proteção Individual, Símbolos/Pictogramas ou EPI's.
