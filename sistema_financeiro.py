"""Sistema Financeiro Pessoal - Streamlit + SQLite.
Executar:  pip install streamlit pandas plotly openpyxl
           streamlit run sistema_financeiro.py
"""
import sqlite3
from datetime import date
import pandas as pd
import plotly.express as px
import streamlit as st

DB = "financeiro.db"
JUROS_MES = 0.025  # 2,5% ao mês (aba Cadastros)
LIMITE_CARTAO = 9501.0
st.set_page_config(page_title="Sistema Financeiro", page_icon="💠", layout="wide")
st.markdown("""<style>
.stApp{background:#0B1220;color:#E2E8F0}
h1,h2,h3{color:#67E8F9}
div[data-testid=stMetric]{background:#111827;border:1px solid #22D3EE55;border-radius:12px;padding:12px}
div[data-testid=stMetricValue]{color:#22D3EE}
.stButton>button{background:#0891B2;color:white;border:0;border-radius:8px}
</style>""", unsafe_allow_html=True)

CATEGORIAS = ["Emprestimos","Moradia","Veiculos","Financiamentos","Despesas Obrigatorias","Despesas Ocasionais",
 "Despesa Familiar","Salario","13 Salario","Plr","Fatura de Cartão Nubank","Despesas diversas Cartão Cred.",
 "Vestimentas","Alimentação/Passeio","Outras Saidas","Outras Entradas","Treiler Joana"]
TIPOS = ["Renda Fixa","Renda Variável"]
CLASSES = ["Passivo Circulante","Passivo Não Circulante"]
FORMAS = ["À vista","Cartão Nubank","Fiado"]
CONTAS = ["CAIXA","NUBANK"]

def con():
    return _con()

def _con():
    c = sqlite3.connect(DB)
    c.execute("""CREATE TABLE IF NOT EXISTS lanc(id INTEGER PRIMARY KEY AUTOINCREMENT,data TEXT,descricao TEXT,
      natureza TEXT,categoria TEXT,tipo TEXT,classe TEXT,vencimento TEXT,pagamento TEXT,valor REAL,
      forma TEXT,parcelas INTEGER,conta TEXT)""")
    return c

def lista(nome, padrao):
    with con() as c:
        c.execute("CREATE TABLE IF NOT EXISTS cad(lista TEXT, item TEXT)")
        r = [x[0] for x in c.execute("SELECT item FROM cad WHERE lista=? ORDER BY rowid",(nome,))]
    return r or padrao
CATEGORIAS = lista("Categorias", CATEGORIAS); TIPOS = lista("Tipos", TIPOS)
CLASSES = lista("Classes", CLASSES); FORMAS = lista("Formas", FORMAS)

def tabela(nome, padrao):
    with con() as c:
        try: return pd.read_sql(f"SELECT * FROM {nome}", c)
        except Exception: return padrao

def salvar_tabela(nome, d):
    with con() as c: d.to_sql(nome, c, if_exists="replace", index=False)

def carregar():
    with con() as c:
        df = pd.read_sql("SELECT * FROM lanc", c)
    for col in ["data","vencimento","pagamento"]:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    hoje = pd.Timestamp(date.today())
    atraso = (hoje - df["vencimento"]).dt.days.clip(lower=0).where(df["pagamento"].isna(), 0).fillna(0)
    df["dias_atraso"] = atraso
    df["juros"] = (df["valor"] * JUROS_MES / 30 * atraso).where(df["natureza"] == "Despesa", 0).round(2)
    df["total"] = df["valor"] + df["juros"]
    def status(r):
        if pd.notna(r.pagamento): return "Pago"
        if pd.isna(r.vencimento): return "Em aberto"
        if r.vencimento < hoje: return "Atrasado"
        if (r.vencimento - hoje).days <= 7: return "Vence em 7 dias"
        return "Em aberto"
    df["status"] = df.apply(status, axis=1) if len(df) else []
    df["ano"] = df["data"].dt.year; df["mes"] = df["data"].dt.month
    return df

def brl(v): return f"R$ {v:,.2f}".replace(",","X").replace(".",",").replace("X",".")

st.title("💠 SISTEMA FINANCEIRO")
df = carregar()
with st.sidebar:
    st.header("Filtros")
    MESES = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]
    anos = sorted(set(df["ano"].dropna().astype(int)) | {date.today().year}) if len(df) else [date.today().year]
    ano = st.selectbox("Ano", ["Todos"]+anos, index=anos.index(date.today().year)+1)
    mes_nome = st.selectbox("Mês", ["Todos"]+MESES)
    mes = "Todos" if mes_nome == "Todos" else MESES.index(mes_nome)+1
    cats = sorted({c.strip() for c in CATEGORIAS} | ({c.strip() for c in df["categoria"].dropna()} if len(df) else set()))
    cat = st.selectbox("Categoria", ["Todos"]+cats)
    st.divider()
    up = st.file_uploader("Importar planilha (.xlsx)", type="xlsx")
if up and st.button("📥 Importar aba Lançamentos"):
    x = pd.read_excel(up, sheet_name="Lançamentos", header=3)

    m = {
        "Data Lançamento":"data",
        "Descrição":"descricao",
        "Natureza":"natureza",
        "Categoria":"categoria",
        "Tipo de Despesa":"tipo",
        "Classificação":"classe",
        "Vencimento":"vencimento",
        "Data Pagamento":"pagamento",
        "Valor":"valor",
        "Forma de Pagamento":"forma",
        "Parcelas":"parcelas",
        "Origem/Destino da Conta":"conta"
    }

    x = x[list(m)].rename(columns=m).dropna(subset=["descricao"])

    for col in ["data","vencimento","pagamento"]:
        x[col] = pd.to_datetime(
            x[col], errors="coerce"
        ).dt.strftime("%Y-%m-%d")

    with con() as c:
        c.execute("DELETE FROM lanc")
        x.to_sql("lanc", c, if_exists="append", index=False)

    st.success(
        f"Banco zerado e {len(x)} lançamentos importados."
    )
    st.rerun()

if st.button("🗑 Zerar Banco de Dados"):
    with con() as c:
        c.execute("DELETE FROM lanc")
    st.success("Todos os lançamentos foram apagados.")
    st.rerun()

f = df.copy()
if len(f):
    if ano != "Todos": f = f[f["ano"] == ano]
    if mes != "Todos": f = f[f["mes"] == mes]
    if cat != "Todos": f = f[f["categoria"].str.strip() == cat]

abas = st.tabs(["📊 Dashboard","➕ Novo Lançamento","📋 Lançamentos","💳 Cartão Nubank","🏦 Contas","⏰ Vencimentos","🏖 Férias","⚙ Cadastros"])

with abas[0]:
    import plotly.graph_objects as go
    CORES = ["#22D3EE","#A78BFA","#34D399","#F472B6","#FBBF24","#60A5FA"]
    def estilo(fig, h=240, titulo=""):
        fig.update_layout(template="plotly_dark", height=h, margin=dict(l=8,r=8,t=38,b=8),
            title=dict(text=titulo, font=dict(size=13, color="#67E8F9")),
            paper_bgcolor="#111827", plot_bgcolor="#111827", font=dict(size=10),
            legend=dict(orientation="h", y=-0.15, font=dict(size=9)), colorway=CORES)
        fig.update_xaxes(gridcolor="#1E293B"); fig.update_yaxes(gridcolor="#1E293B")
        return fig
    def mostrar(col, fig): col.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    d = f[f.natureza=="Despesa"] if len(f) else f
    rec = f.loc[f.natureza=="Receita","total"].sum() if len(f) else 0
    des = d["total"].sum() if len(f) else 0
    eco = rec-des
    atras = f[f.status=="Atrasado"] if len(f) else f
    v7 = f[f.status=="Vence em 7 dias"] if len(f) else f
    cart = df[(df.forma=="Cartão Nubank") & df.pagamento.isna()] if len(df) else df
    uso = (cart["valor"].sum()/LIMITE_CARTAO) if len(cart) else 0

    c = st.columns(6)
    c[0].metric("Receitas", brl(rec)); c[1].metric("Despesas", brl(des))
    c[2].metric("Economia", brl(eco), delta=f"{eco/rec:.1%}" if rec else None)
    c[3].metric("Juros pagos", brl(f["juros"].sum() if len(f) else 0))
    c[4].metric("Em atraso", len(atras), delta=brl(atras["total"].sum()) if len(atras) else None, delta_color="inverse")
    c[5].metric("Uso do cartão", f"{uso:.0%}")

    st.markdown("#### 🔔 Avisos")
    av = []
    if eco < 0: av.append(("error", f"Despesas maiores que receitas em {brl(-eco)}."))
    if len(atras): av.append(("error", f"{len(atras)} conta(s) em atraso somando {brl(atras['total'].sum())}."))
    if len(v7): av.append(("warning", f"{len(v7)} conta(s) vencem em até 7 dias: {brl(v7['total'].sum())}."))
    if uso >= .8: av.append(("warning", f"Cartão Nubank com {uso:.0%} do limite usado."))
    if len(f) and f["juros"].sum() > 0: av.append(("warning", f"Você já pagou/deve {brl(f['juros'].sum())} em juros por atraso."))
    if len(d) and des > 0:
        tc = d.groupby("categoria")["total"].sum().nlargest(1)
        if tc.iloc[0]/des > .3: av.append(("info", f"A categoria '{tc.index[0].strip()}' concentra {tc.iloc[0]/des:.0%} das despesas."))
    if len(df) and df.pagamento.notna().any() and (df.pagamento.notna() & df.conta.isna()).any():
        av.append(("info", f"{int((df.pagamento.notna() & df.conta.isna()).sum())} lançamento(s) pagos sem conta bancária informada."))
    if not av: av.append(("success", "Sem alertas. Tudo em ordem."))
    ac = st.columns(min(len(av), 3))
    for k,(tp,msg) in enumerate(av):
        getattr(ac[k % len(ac)], tp)(msg)

    if len(f):
        g = f.groupby(["mes","natureza"])["total"].sum().reset_index()
        r1 = st.columns(3)
        mostrar(r1[0], estilo(px.bar(g, x="mes", y="total", color="natureza", barmode="group",
            color_discrete_map={"Receita":"#34D399","Despesa":"#F472B6"}), titulo="Receitas x Despesas"))
        m = g.pivot(index="mes", columns="natureza", values="total").fillna(0)
        m["eco"] = m.get("Receita",0) - m.get("Despesa",0); m["acum"] = m["eco"].cumsum()
        fa = go.Figure(go.Scatter(x=m.index, y=m["acum"], fill="tozeroy", line=dict(color="#22D3EE", width=2)))
        mostrar(r1[1], estilo(fa, titulo="Economia acumulada"))
        top = d.groupby("categoria")["total"].sum().nlargest(8).reset_index(); top["categoria"] = top["categoria"].str.strip()
        mostrar(r1[2], estilo(px.bar(top.iloc[::-1], x="total", y="categoria", orientation="h",
            color_discrete_sequence=["#22D3EE"]), titulo="Top categorias"))

        r2 = st.columns(4)
        for col,(campo,tit) in zip(r2,[("status","Por status"),("classe","Classificação"),("tipo","Tipo de despesa"),("forma","Forma de pagamento")]):
            x = d.groupby(campo)["total"].sum().reset_index()
            if len(x): mostrar(col, estilo(px.pie(x, names=campo, values="total", hole=.6), h=230, titulo=tit))

        r3 = st.columns(4)
        gg = go.Figure(go.Indicator(mode="gauge+number", value=min(uso,1.5)*100, number=dict(suffix="%"),
            gauge=dict(axis=dict(range=[0,100]), bar=dict(color="#A78BFA"),
                steps=[dict(range=[0,60],color="#064E3B"),dict(range=[60,80],color="#78350F"),dict(range=[80,100],color="#7F1D1D")])))
        mostrar(r3[0], estilo(gg, h=230, titulo="Limite do cartão"))
        gp = go.Figure(go.Indicator(mode="gauge+number", value=(des/rec*100) if rec else 0, number=dict(suffix="%"),
            gauge=dict(axis=dict(range=[0,150]), bar=dict(color="#F472B6"),
                steps=[dict(range=[0,80],color="#064E3B"),dict(range=[80,100],color="#78350F"),dict(range=[100,150],color="#7F1D1D")])))
        mostrar(r3[1], estilo(gp, h=230, titulo="Despesa / Receita"))
        ab = d[d.pagamento.isna()].dropna(subset=["vencimento"]).copy()
        if len(ab):
            ab["sem"] = ab["vencimento"].dt.to_period("W").dt.start_time
            w = ab.groupby("sem")["total"].sum().reset_index()
            mostrar(r3[2], estilo(px.bar(w, x="sem", y="total", color_discrete_sequence=["#FBBF24"]), h=230, titulo="A pagar por semana"))
        dd = d.groupby("data")["total"].sum().reset_index()
        mostrar(r3[3], estilo(px.line(dd, x="data", y="total", color_discrete_sequence=["#F472B6"]), h=230, titulo="Gasto diário"))
    else:
        st.info("Sem dados. Importe a planilha na barra lateral ou crie um lançamento.")

with abas[1]:
    st.subheader("Novo lançamento")
    with st.form("novo", clear_on_submit=True):
        a, b, c3 = st.columns(3)
        d = a.date_input("Data do lançamento", date.today())
        desc = b.text_input("Descrição *")
        nat = c3.selectbox("Natureza *", ["Despesa","Receita"])
        cat2 = a.selectbox("Categoria *", CATEGORIAS)
        val = b.number_input("Valor (R$) *", min_value=0.0, step=0.01)
        forma = c3.selectbox("Forma de pagamento *", FORMAS)
        parc = a.number_input("Parcelas", 1, 60, 1)
        venc = b.date_input("Vencimento", date.today())
        pago = c3.checkbox("Já pago?")
        dpag = a.date_input("Data do pagamento", date.today())
        tipo = b.selectbox("Tipo de despesa", TIPOS); cls = c3.selectbox("Classificação", CLASSES)
        conta = a.selectbox("Conta bancária", ["—"]+CONTAS)
        if st.form_submit_button("💾 Salvar lançamento"):
            if not desc or val <= 0: st.error("Preencha descrição e valor.")
            else:
                with con() as c:
                    c.execute("INSERT INTO lanc(data,descricao,natureza,categoria,tipo,classe,vencimento,pagamento,valor,forma,parcelas,conta) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                      (str(d),desc,nat,cat2,tipo if nat=="Despesa" else None,cls if nat=="Despesa" else None,str(venc),str(dpag) if pago else None,val,forma,int(parc),None if conta=="—" else conta))
                st.success("Lançamento salvo!"); st.rerun()

with abas[2]:
    st.subheader("Lançamentos")
    q = st.text_input("🔎 Buscar descrição")
    v = f[f.descricao.str.contains(q, case=False, na=False)] if (q and len(f)) else f
    st.dataframe(v.drop(columns=["ano","mes"], errors="ignore"), use_container_width=True, hide_index=True)
    ab = df[df.pagamento.isna()] if len(df) else df
    if len(ab):
        sel = st.selectbox("Registrar pagamento de:", ab["id"], format_func=lambda i: f"#{i} - {ab.set_index('id').loc[i,'descricao']} ({brl(ab.set_index('id').loc[i,'total'])})")
        if st.button("✅ Registrar pagamento hoje"):
            with con() as c: c.execute("UPDATE lanc SET pagamento=? WHERE id=?", (str(date.today()), int(sel)))
            st.rerun()
    ex = st.selectbox("Excluir lançamento:", df["id"] if len(df) else [])
    if len(df) and st.button("🗑 Excluir"):
        with con() as c: c.execute("DELETE FROM lanc WHERE id=?", (int(ex),))
        st.rerun()
    st.download_button("⬇ Exportar CSV", f.to_csv(index=False).encode(), "lancamentos.csv")

with abas[3]:
    st.subheader("Cartão Nubank")
    cart = df[(df.forma=="Cartão Nubank")] if len(df) else df
    usado = cart[cart.pagamento.isna()]["valor"].sum() if len(cart) else 0
    c = st.columns(4)
    c[0].metric("Limite total", brl(LIMITE_CARTAO)); c[1].metric("Utilizado", brl(usado))
    c[2].metric("Disponível", brl(LIMITE_CARTAO-usado)); c[3].metric("% do limite", f"{usado/LIMITE_CARTAO:.1%}")
    st.progress(min(usado/LIMITE_CARTAO, 1.0))
    if len(cart):
        cart = cart.assign(fatura=cart["vencimento"].dt.to_period("M").astype(str))
        fa = cart.groupby("fatura")["valor"].sum().reset_index()
        st.plotly_chart(px.bar(fa, x="fatura", y="valor", template="plotly_dark", title="Faturas", color_discrete_sequence=["#A78BFA"]), use_container_width=True)
        st.dataframe(cart[["data","descricao","categoria","valor","parcelas","vencimento","status"]], use_container_width=True, hide_index=True)

with abas[4]:
    st.subheader("Contas bancárias (fluxo realizado)")
    pg = df[df.pagamento.notna() & df.conta.notna()] if len(df) else df
    if len(pg):
        r = pg.assign(ent=pg.valor.where(pg.natureza=="Receita",0), sai=pg.valor.where(pg.natureza=="Despesa",0)).groupby("conta")[["ent","sai"]].sum()
        r["líquido"] = r.ent-r.sai
        r.loc["Consolidado"] = r.sum()
        st.dataframe(r.rename(columns={"ent":"Entradas","sai":"Saídas"}).map(brl), use_container_width=True)
    else: st.info("Nenhum lançamento pago com conta informada.")
    st.caption(f"Pagos sem conta: {int((df.pagamento.notna() & df.conta.isna()).sum()) if len(df) else 0}")

with abas[5]:
    st.subheader("Próximos vencimentos (não pagos)")
    p = df[df.pagamento.isna() & (df.natureza=="Despesa")].sort_values("vencimento") if len(df) else df
    if len(p):
        st.dataframe(p[["vencimento","descricao","total","status"]].style.apply(
            lambda s: ["background-color:#7F1D1D" if x=="Atrasado" else "background-color:#78350F" if x=="Vence em 7 dias" else "" for x in s], subset=["status"]),
            use_container_width=True, hide_index=True)
        st.metric("Total a pagar", brl(p.total.sum()))

with abas[6]:
    st.subheader("🏖 Férias - planejamento da viagem")
    a, b, c3, d4 = st.columns(4)
    destino = a.text_input("Destino", "Caldas Novas - GO")
    ida = b.date_input("Data de ida", date(2027,1,25)); volta = c3.date_input("Data de volta", date(2027,1,31))
    adultos = d4.number_input("Adultos", 0, 20, 2); criancas = d4.number_input("Crianças", 0, 20, 2)
    st.caption(f"Noites: {(volta-ida).days}")
    st.markdown("**Rendimentos que vou receber**")
    rend = st.data_editor(tabela("f_rend", pd.DataFrame({"Fonte":["Férias (1/3)","Outros"],"Data":["2027-01-26"]*2,"Valor":[4494.02,1500.0],"Obs":["ferias","APIP"]})), num_rows="dynamic", use_container_width=True, key="rend")
    st.markdown("**Cotações de hotéis / pousadas**")
    hot = st.data_editor(tabela("f_hotel", pd.DataFrame({"Hotel":["Lagoa Ecotawes"],"Fonte":["APP Booking"],"Noites":[6],"Diária":[636.96],"Escolhido":[True],"Obs":["Meia pensão"]})), num_rows="dynamic", use_container_width=True, key="hot")
    st.markdown("**Passeios e outros gastos**")
    gas = st.data_editor(tabela("f_gasto", pd.DataFrame({"Tipo":["Passeios","Outros"],"Descrição":["Passeios e saídas","Outros gastos"],"Valor":[1220.0,644.0]})), num_rows="dynamic", use_container_width=True, key="gas")
    if st.button("💾 Salvar planejamento"):
        salvar_tabela("f_rend", rend); salvar_tabela("f_hotel", hot); salvar_tabela("f_gasto", gas); st.success("Salvo!")
    tr = rend["Valor"].fillna(0).sum()
    hosp = (hot[hot["Escolhido"]==True]["Noites"].fillna(0)*hot[hot["Escolhido"]==True]["Diária"].fillna(0)).sum()
    tg = hosp + gas["Valor"].fillna(0).sum()
    m = st.columns(4)
    m[0].metric("Rendimentos", brl(tr)); m[1].metric("Total de gastos", brl(tg))
    m[2].metric("Saldo", brl(tr-tg)); m[3].metric("% comprometido", f"{tg/tr:.1%}" if tr else "0%")
    st.success("Dentro do orçamento") if tr>=tg else st.error("Acima do orçamento")

with abas[7]:
    st.subheader("⚙ Cadastros (listas dos menus)")
    cols = st.columns(4)
    for col,(nome,padrao) in zip(cols,[("Categorias",CATEGORIAS),("Tipos",TIPOS),("Classes",CLASSES),("Formas",FORMAS)]):
        with col:
            ed = st.data_editor(pd.DataFrame({nome:padrao}), num_rows="dynamic", use_container_width=True, key="cad"+nome)
            if st.button(f"Salvar {nome}", key="b"+nome):
                with con() as c:
                    c.execute("DELETE FROM cad WHERE lista=?",(nome,))
                    c.executemany("INSERT INTO cad VALUES(?,?)",[(nome,x) for x in ed[nome].dropna()])
                st.rerun()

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
