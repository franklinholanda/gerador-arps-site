import io
import re
import zipfile
from copy import deepcopy
from datetime import datetime

import requests
from fastapi import FastAPI, Request, UploadFile, Form
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from docx import Document
from docx.table import Table
from docx.oxml.ns import qn

app = FastAPI(title="Gerador de ARPs")
templates = Jinja2Templates(directory="templates")
app.mount("/static", StaticFiles(directory="static"), name="static")

MESES = {1:"janeiro",2:"fevereiro",3:"março",4:"abril",5:"maio",6:"junho",7:"julho",
         8:"agosto",9:"setembro",10:"outubro",11:"novembro",12:"dezembro"}

RE_CNPJ = re.compile(r"\b\d{2}\.?\d{3}\.?\d{3}/\d{4}-\d{2}\b", re.I)
HDR_KEYS = ["cód","codigo","código","item","itens","descr","descrição","discrim","especific","especificação",
            "marca","fabricante","modelo","unid","un.","unidade","quant","qtd","qtde","unit","unitário",
            "unitario","p. unitário","p. unitario","total","p. total","p.total"]

def strip_accents_lower(s: str) -> str:
    import unicodedata
    s = s or ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.lower().strip()

def header_score(text: str) -> int:
    t = strip_accents_lower(text.replace("\n", " "))
    return sum(1 for k in HDR_KEYS if k in t)

def data_extenso(d: str) -> str:
    dt = datetime.strptime(d, "%d/%m/%Y")
    return f"{dt.day} de {MESES[dt.month]} de {dt.year}"

def normaliza_cnpj(cnpj: str) -> str:
    d = re.sub(r"\D", "", cnpj or "")
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    return cnpj or ""

def substituir_tags_documento(doc: Document, tags: dict):
    def rep(p):
        for r in p.runs:
            txt = r.text
            for k, v in tags.items():
                txt = txt.replace("{{"+k+"}}", str(v))
            r.text = txt
    for p in doc.paragraphs:
        rep(p)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    rep(p)

def inserir_tabela_no_lugar_da_tag(doc: Document, tabela_src: Table, placeholder="{{TABELA_ITENS}}") -> bool:
    alvo_par = None
    for p in doc.paragraphs:
        if placeholder in p.text:
            alvo_par = p
            break
    if alvo_par is None:
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if placeholder in p.text:
                            alvo_par = p
                            break
                    if alvo_par: break
                if alvo_par: break
            if alvo_par: break
    if alvo_par is None:
        return False
    alvo_par.text = ""
    tbl_xml = deepcopy(tabela_src._tbl)
    alvo_par._p.addnext(tbl_xml)
    parent = alvo_par._p.getparent()
    parent.remove(alvo_par._p)
    return True

def iter_blocks(doc: Document):
    body = doc._element.body
    for el in body.iterchildren():
        if el.tag == qn('w:p'):
            for p in doc.paragraphs:
                if p._p is el:
                    yield ('p', p); break
        elif el.tag == qn('w:tbl'):
            for t in doc.tables:
                if t._tbl is el:
                    yield ('t', t); break

def detectar_tabela_itens(table: Table) -> bool:
    if not table.rows:
        return False
    l0 = " | ".join(c.text for c in table.rows[0].cells)
    score0 = header_score(l0)
    if score0 >= 5 and len(table.rows[0].cells) >= 5:
        return True
    if len(table.rows) > 1:
        l01 = (l0 + " | " + " | ".join(c.text for c in table.rows[1].cells))
        if header_score(l01) >= 5 and len(table.rows[0].cells) >= 5:
            return True
    return False

def extrair_fornecedores_e_tabelas_from_docx_bytes(docx_bytes: bytes):
    buf = io.BytesIO(docx_bytes)
    doc = Document(buf)
    fornecedores = []
    atual = None
    for kind, obj in iter_blocks(doc):
        if kind == 'p':
            txt = (obj.text or "").strip()
            if not txt: continue
            m_emp = re.search(r"^\s*(EMPRESA|PROPONENTE)\s*:\s*(.+)$", txt, re.I)
            if m_emp:
                if atual and atual.get("tabela") is not None:
                    fornecedores.append(atual)
                empresa = m_emp.group(2).strip()
                atual = {"empresa": empresa, "cnpj": "", "tabela": None}
                continue
            if atual and not atual.get("cnpj"):
                mcn = RE_CNPJ.search(txt)
                if mcn:
                    atual["cnpj"] = normaliza_cnpj(mcn.group(0))
                    continue
        elif kind == 't':
            if atual and detectar_tabela_itens(obj) and atual.get("tabela") is None:
                atual["tabela"] = obj
    if atual and atual.get("tabela") is not None:
        fornecedores.append(atual)
    validos = [f for f in fornecedores if f.get("tabela") is not None]
    vistos = set(); finais = []
    for f in validos:
        chave = f["cnpj"] or f["empresa"]
        if chave not in vistos:
            finais.append(f); vistos.add(chave)
    return finais

def consulta_endereco_brasilapi(cnpj: str) -> str:
    d = re.sub(r"\D","", cnpj or "")
    if len(d) != 14:
        return ""
    try:
        r = requests.get(f"https://brasilapi.com.br/api/cnpj/v1/{d}", timeout=8)
        if r.status_code == 200:
            j = r.json()
            logradouro = j.get("logradouro") or ""
            numero = j.get("numero") or "S/N"
            bairro = j.get("bairro") or ""
            municipio = j.get("municipio") or ""
            uf = j.get("uf") or ""
            cep = j.get("cep") or ""
            if cep and "-" not in cep and len(cep)==8:
                cep = f"{cep[:5]}-{cep[5:]}"
            partes = [p for p in [logradouro, f"{numero}", bairro] if p]
            corpo = ", ".join(partes)
            cauda = " / ".join([x for x in [municipio, uf] if x])
            end = corpo
            if cauda: end += (" - " if end else "") + cauda
            if cep: end += f" - CEP {cep}"
            return end
    except Exception:
        pass
    return ""

@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/gerar", response_class=StreamingResponse)
async def gerar(
    modelo_arp: UploadFile,
    proposta_atualizada: UploadFile,
    ano: int = Form(...),
    numero_inicial: int = Form(...),
    data_assinatura: str = Form(...)
):
    modelo_bytes = await modelo_arp.read()
    proposta_bytes = await proposta_atualizada.read()

    fornecedores = extrair_fornecedores_e_tabelas_from_docx_bytes(proposta_bytes)
    if not fornecedores:
        return HTMLResponse("<h3>Nenhuma tabela de itens encontrada na proposta.</h3>", status_code=400)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, f in enumerate(fornecedores):
            empresa = (f["empresa"] or "").strip()
            cnpj = (f["cnpj"] or "").strip()
            tabela_src = f["tabela"]

            doc = Document(io.BytesIO(modelo_bytes))
            num_arp = f"{(numero_inicial+i):05d}/{ano}"
            data_ext = data_extenso(data_assinatura)
            endereco = consulta_endereco_brasilapi(cnpj) if cnpj else ""

            tags = {
                "NUM_ARP": num_arp,
                "EMPRESA": empresa or (f"CNPJ {cnpj}" if cnpj else "EMPRESA NÃO IDENTIFICADA"),
                "CNPJ": cnpj,
                "ENDERECO": endereco,
                "DATA_EXTENSO": data_ext
            }
            substituir_tags_documento(doc, tags)

            ok = inserir_tabela_no_lugar_da_tag(doc, tabela_src, "{{TABELA_ITENS}}")
            if not ok:
                return HTMLResponse("<h3>Tag {{TABELA_ITENS}} não encontrada no MODELO_ARP.docx.</h3>", status_code=400)

            out_buf = io.BytesIO()
            doc.save(out_buf); out_buf.seek(0)
            safe_name = re.sub(r'[\\/*?:"<>|]', "_", (empresa or cnpj or f"ARP_{i+1}"))
            zname = f"ARP {num_arp.replace('/', '-') } - {safe_name}.docx"
            zf.writestr(zname, out_buf.read())

    zip_buf.seek(0)
    filename = f"ARPs_{ano}_{numero_inicial:05d}.zip"
    headers = {"Content-Disposition": f'attachment; filename=\"{filename}\""}
    return StreamingResponse(zip_buf, media_type="application/zip", headers=headers)
