"""Sistema Financeiro (Python) - grava direto na planilha do OneDrive via Microsoft Graph.
Execute:  pip install -r requirements.txt  &&  uvicorn app:app --host 0.0.0.0 --port 8000
"""
import os, datetime as dt, msal, requests
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

load_dotenv()
CLIENT_ID, FILE_ID = os.environ["CLIENT_ID"], os.environ["FILE_ID"]
G = "https://graph.microsoft.com/v1.0"
SCOPES = ["Files.ReadWrite"]
CACHE = "token_cache.json"

cache = msal.SerializableTokenCache()
if os.path.exists(CACHE):
    cache.deserialize(open(CACHE).read())
msal_app = msal.PublicClientApplication(CLIENT_ID, authority="https://login.microsoftonline.com/consumers", token_cache=cache)

def token():
    acc = msal_app.get_accounts()
    r = msal_app.acquire_token_silent(SCOPES, account=acc[0]) if acc else None
    if not r:  # primeiro acesso: login por código no terminal
        flow = msal_app.initiate_device_flow(SCOPES)
        print(flow["message"])
        r = msal_app.acquire_token_by_device_flow(flow)
    open(CACHE, "w").write(cache.serialize())
    return r["access_token"]

def graph(method, path, **kw):
    r = requests.request(method, f"{G}/me/drive/items/{FILE_ID}/workbook{path}",
                         headers={"Authorization": f"Bearer {token()}"}, timeout=60, **kw)
    if not r.ok:
        raise HTTPException(r.status_code, r.text)
    return r.json() if r.content else {}

def serial(d: str):  # 'AAAA-MM-DD' -> número de série do Excel
    return (dt.date.fromisoformat(d) - dt.date(1899, 12, 30)).days

app = FastAPI(title="Financeiro")

class Lancamento(BaseModel):
    data: str; descricao: str; natureza: str; categoria: str
    valor: float; vencimento: str; pagamento: str | None = None
    tipo: str = ""; classificacao: str = ""; forma: str = "À vista"
    parcelas: int = 1; conta: str = ""

class Orcamento(BaseModel):
    categoria: str; valor: float

@app.get("/api/cadastros")
def cadastros():
    v = graph("GET", "/worksheets/Cadastros/range(address='A4:M200')?$select=values")["values"]
    col = lambda i: [r[i] for r in v if r[i] != ""]
    return {"categorias": [{"nome": r[0], "orcamento": r[1] or 0} for r in v if r[0] != ""],
            "tipos": col(2), "classificacoes": col(4), "naturezas": col(6), "formas": col(12)}

@app.post("/api/lancamentos")
def novo(l: Lancamento):
    linha = [serial(l.data), l.descricao, l.natureza, l.categoria, l.tipo, l.classificacao,
             serial(l.vencimento), serial(l.pagamento) if l.pagamento else "", l.valor]
    graph("POST", "/tables/Lancamentos/rows/add", json={"index": None, "values": [linha]})
    # colunas J..O são fórmulas; P (forma), Q (parcelas) e U (conta) são preenchidas após criar a linha
    n = graph("GET", "/tables/Lancamentos/rows/count")["value"]
    r = n + 4
    ws = "/worksheets/Lançamentos"
    graph("PATCH", f"{ws}/range(address='P{r}:Q{r}')", json={"values": [[l.forma, l.parcelas]]})
    if l.conta:
        graph("PATCH", f"{ws}/range(address='U{r}')", json={"values": [[l.conta]]})
    return {"ok": True, "linha": r}

@app.post("/api/pagamento/{linha}")
def pagar(linha: int):
    hoje = (dt.date.today() - dt.date(1899, 12, 30)).days
    graph("PATCH", f"/worksheets/Lançamentos/range(address='H{linha}')", json={"values": [[hoje]]})
    return {"ok": True}

@app.put("/api/orcamento")
def orcamento(o: Orcamento):
    """Altera o orçamento mensal da categoria (Cadastros!B). Lançamentos e Dashboard recalculam sozinhos."""
    cats = graph("GET", "/worksheets/Cadastros/range(address='A4:A200')?$select=values")["values"]
    for i, (c,) in enumerate(cats):
        if c == o.categoria:
            graph("PATCH", f"/worksheets/Cadastros/range(address='B{i+4}')", json={"values": [[o.valor]]})
            return {"ok": True}
    raise HTTPException(404, "Categoria não encontrada")

@app.get("/api/dashboard")
def dashboard():
    d = graph("GET", "/worksheets/Dashboard/range(address='A111:H136')?$select=values")["values"]
    k = d[2]
    return {"orcamento_mes": k[1], "gasto_mes": k[2], "saldo_mes": k[3], "pct_mes": k[4],
            "orcamento_ano": k[5], "gasto_ano": k[6], "pct_ano": k[7], "alerta": d[3][0],
            "categorias": [dict(zip(["categoria","orc_mes","gasto_mes","saldo","pct_mes","orc_ano","gasto_ano","pct_ano"], r))
                           for r in d[6:] if r[0] not in ("", "Sem orçamento cadastrado")]}

@app.get("/")
def home():
    return FileResponse("static/index.html")
app.mount("/static", StaticFiles(directory="static"), name="static")
