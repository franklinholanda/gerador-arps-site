# Gerador de ARPs (FastAPI)

Gera automaticamente Atas de Registro de Preços a partir de um **modelo DOCX** e de uma **proposta atualizada DOCX**.
Copia a **tabela de itens integral** da proposta (formatação incluída) e cola no lugar da tag `{{TABELA_ITENS}}` do modelo.

## Rodar local
```bash
pip install -r requirements.txt
uvicorn app:app --reload
# abra http://127.0.0.1:8000
```

## Deploy no Render (Free)
- Build Command: `pip install -r requirements.txt`
- Start Command: `uvicorn app:app --host 0.0.0.0 --port $PORT`
