"""Sistema Financeiro Pessoal - Streamlit + SQLite.
Executar:  pip install streamlit pandas plotly openpyxl
           streamlit run sistema_financeiro.py
"""
import sqlite3
from datetime import date
import pandas as pd
import plotly.express as px
import streamlit as st
import os
from pathlib import Path

DB = "financeiro.db"
JUROS_MES = 0.025  # 2,5% ao mês (aba Cadastros)
LIMITE_CARTAO = 9501.0
st.set_page_config(page_title="Sistema Financeiro", page_icon="💠", layout="wide")
if st.session_state.pop("_limpar_form_novo", False):
    valores_iniciais = {
        "novo_data": date.today(),
        "novo_desc": "",
        "novo_natureza": "Despesa",
        "novo_categoria": CATEGORIAS[0],
        "novo_valor": 0.0,
        "novo_forma": FORMAS[0],
        "novo_parcelas": 1,
        "novo_vencimento": date.today(),
        "novo_pago": False,
        "novo_data_pagamento": date.today(),
        "novo_tipo": TIPOS[0],
        "novo_classe": CLASSES[0],
        "novo_conta": "—",
    }
    for chave, valor in valores_iniciais.items():
        st.session_state[chave] = valor
st.markdown("""
<style>
.stApp {
    background: #F2F4F7;
    color: #1F2937;
}
html, body, .stApp, .stApp * {
    font-family: "Arial", Arial, sans-serif !important;
    font-size: 14px !important;
}
h1, h2, h3 {
    color: #0066B3;
}
div[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid #CCDCEB;
    border-radius: 14px;
    padding: 14px;
    box-shadow: 0 2px 8px #003B8214;
}
div[data-testid="stMetricValue"] {
    color: #0066B3;
}
.stButton > button {
    background: #F28C28;
    color: #FFFFFF;
    border: 0;
    border-radius: 8px;
    font-weight: 600;
}
.stButton > button:hover {
    background: #DA7415;
    color: #FFFFFF;
}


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

def con():
    return _con()

def _con():
    c = sqlite3.connect(DB)
    c.execute("""
        CREATE TABLE IF NOT EXISTS lanc(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            data TEXT,
            descricao TEXT,
            natureza TEXT,
            categoria TEXT,
            tipo TEXT,
            classe TEXT,
            vencimento TEXT,
            pagamento TEXT,
            valor REAL,
            forma TEXT,
            parcelas INTEGER,
            conta TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS orcamento_categoria(
            ano INTEGER NOT NULL,
            mes INTEGER NOT NULL,
            categoria TEXT NOT NULL,
            valor REAL NOT NULL DEFAULT 0,
            PRIMARY KEY (ano, mes, categoria)
        )
    """)
    return c
 
if st.button("📤 Salvar no OneDrive"):
    pasta_onedrive = Path(
        r"C:\Users\SEU_USUARIO\OneDrive\Caminho\da\pasta"
    )

    if not pasta_onedrive.exists():
        st.error("Pasta do OneDrive não encontrada.")
    else:
        destino = pasta_onedrive / "PLANILHA FINANCEIRA.xlsx"
        exportar_para_excel(str(destino))
        st.success(f"Arquivo salvo em: {destino}")
               
if st.button("📤 Preparar planilha Excel"):
    nome_arquivo = exportar_para_excel()

    with open(nome_arquivo, "rb") as arquivo:
        st.download_button(
            "⬇ Baixar planilha Excel",
            data=arquivo,
            file_name="planilha_financeira.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

def exportar_para_excel(nome_arquivo="planilha_financeira.xlsx"):
    listas = {
        "Naturezas": NATUREZAS,
        "Categorias": CATEGORIAS,
        "Tipos": TIPOS,
        "Classes": CLASSES,
        "Formas": FORMAS,
        "Contas": CONTAS,
    }

    cadastros = pd.DataFrame({
        nome: pd.Series(itens)
        for nome, itens in listas.items()
    })

    with con() as c:
        tabelas_existentes = {
            linha[0]
            for linha in c.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            )
        }

        tabelas = {
            "Lançamentos": pd.read_sql("SELECT * FROM lanc", c),
            "Cadastros": cadastros,
        }

        for tabela_sql, aba_excel in [
            ("f_rend", "Férias - Rendimentos"),
            ("f_hotel", "Férias - Hotéis"),
            ("f_gasto", "Férias - Gastos"),
        ]:
            if tabela_sql in tabelas_existentes:
                tabelas[aba_excel] = pd.read_sql(
                    f"SELECT * FROM {tabela_sql}", c
                )

    with pd.ExcelWriter(nome_arquivo, engine="openpyxl") as arquivo:
        for aba, dados in tabelas.items():
            dados.to_excel(arquivo, sheet_name=aba, index=False)

    return nome_arquivo

def lista(nome, padrao):
    with con() as c:
        c.execute("CREATE TABLE IF NOT EXISTS cad(lista TEXT, item TEXT)")
        r = [x[0] for x in c.execute("SELECT item FROM cad WHERE lista=? ORDER BY rowid",(nome,))]
    return r or padrao
CATEGORIAS = lista("Categorias", CATEGORIAS)
TIPOS = lista("Tipos", TIPOS)
CLASSES = lista("Classes", CLASSES)
FORMAS = lista("Formas", FORMAS)
NATUREZAS = lista("Naturezas", ["Despesa", "Receita"])
CONTAS = lista("Contas", CONTAS)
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

def formatar_moedas(dados, colunas):
    formatos = {coluna: brl for coluna in colunas if coluna in dados.columns}
    return dados.style.format(formatos, na_rep="—")

st.title("💠 SISTEMA FINANCEIRO COMPLETO")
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
        "Data Lançamento": "data",
        "Descrição": "descricao",
        "Natureza": "natureza",
        "Categoria": "categoria",
        "Tipo de Despesa": "tipo",
        "Classificação": "classe",
        "Vencimento": "vencimento",
        "Data Pagamento": "pagamento",
        "Valor": "valor",
        "Forma de Pagamento": "forma",
        "Parcelas": "parcelas",
        "Origem/Destino da Conta": "conta",
    }

    x = x[list(m)].rename(columns=m).dropna(subset=["descricao"])

    for col in ["data", "vencimento", "pagamento"]:
        x[col] = pd.to_datetime(x[col], errors="coerce").dt.strftime("%Y-%m-%d")

    with con() as c:
        c.execute("DELETE FROM lanc")
        x.to_sql("lanc", c, if_exists="append", index=False)

    # A leitura dos cadastros também fica dentro do bloco,
    # pois só deve ocorrer quando há um arquivo enviado.
    up.seek(0)
    arquivo_excel = pd.ExcelFile(up)

    if "Cadastros" in arquivo_excel.sheet_names:
        cadastros_excel = arquivo_excel.parse("Cadastros")

        colunas_cadastros = [
            "Naturezas", "Categorias", "Tipos",
            "Classes", "Formas", "Contas",
        ]

        with con() as c:
            c.execute("CREATE TABLE IF NOT EXISTS cad(lista TEXT, item TEXT)")

            for nome in colunas_cadastros:
                if nome not in cadastros_excel.columns:
                    continue

                itens = (
                    cadastros_excel[nome]
                    .dropna()
                    .astype(str)
                    .str.strip()
                )
                itens = itens[itens.ne("")].drop_duplicates()

                c.execute("DELETE FROM cad WHERE lista=?", (nome,))
                c.executemany(
                    "INSERT INTO cad(lista, item) VALUES (?, ?)",
                    [(nome, item) for item in itens],
                )

    st.success(f"Banco zerado e {len(x)} lançamentos importados.")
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

abas = st.tabs(["📊 Dashboard","➕ Novo Lançamento","📋 Lançamentos","💳 Cartão Nubank","🏦 Contas","⏰ Vencimentos","🏖 Férias","⚙ Cadastros","💰 Orçamento mensal"])

with st.form("novo"):
    desc = st.text_input("Descrição *")
    nat = st.selectbox("Natureza *", ["Despesa", "Receita"])
    ...
    if st.form_submit_button("💾 Salvar lançamento"):
        ...

with abas[0]:
    import plotly.graph_objects as go
    CORES = [
        "#0066B3",
        "#F28C28",
        "#003B82",
        "#005CA9",
        "#34A853",
        "#FFB65C",
    ]

    def estilo(fig, h=240, titulo=""):
        fig.update_layout(
            template="plotly_white",
            height=h,
            margin=dict(l=8, r=8, t=38, b=8),
            title=dict(text=titulo, font=dict(size=13, color="#0066B3")),
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            font=dict(size=10, color="#332B3A"),
            legend=dict(orientation="h", y=-0.15, font=dict(size=9)),
            colorway=CORES,
        )
        fig.update_xaxes(gridcolor="#EEE8F3")
        fig.update_yaxes(gridcolor="#EEE8F3")
        return fig

    def mostrar(col, fig):
        col.plotly_chart(
            fig,
            use_container_width=True,
            config={"displayModeBar": False},
        )

    # Continue aqui com o restante do código do dashboard,
    # mantendo cada linha indentada com 4 espaços.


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
    a, b, c3 = st.columns(3)

    with abas[1]:
    st.subheader("Novo lançamento")
    a, b, c3 = st.columns(3)

    d = a.date_input("Data do lançamento", date.today(), key="novo_data")
    desc = b.text_input("Descrição *", key="novo_desc")
    nat = c3.selectbox(
        "Natureza *",
        ["Despesa", "Receita"],
        key="novo_natureza",
    )
    cat2 = a.selectbox("Categoria *", CATEGORIAS, key="novo_categoria")
    val = st.number_input(
        "Valor (R$) *",
        min_value=0.0,
        step=0.01,
        format="%.2f",
        key="novo_valor",
    )

    if nat == "Despesa":
        # mantenha aqui o conteúdo atual deste bloco
        ...
           
    if nat == "Despesa":
        with con() as c:
            linha = c.execute(
                """SELECT valor FROM orcamento_categoria
                   WHERE ano=? AND mes=? AND categoria=?""",
                (d.year, d.month, cat2),
            ).fetchone()

        orcamento = float(linha[0]) if linha else 0.0
        gasto_mes = 0.0

        if len(df):
            gasto_mes = df.loc[
                (df["natureza"] == "Despesa")
                & (df["categoria"].fillna("").str.strip() == cat2.strip())
                & (df["ano"] == d.year)
                & (df["mes"] == d.month),
                "valor",
            ].sum()

        previsto = gasto_mes + val

        if orcamento > 0:
            st.caption(
                f"Orçamento de {cat2} em {d.month:02d}/{d.year}: "
                f"{brl(orcamento)} · gasto antes deste lançamento: "
                f"{brl(gasto_mes)}"
            )
            st.progress(min(previsto / orcamento, 1.0))
            restante = orcamento - previsto

            if restante >= 0:
                st.success(f"Após este lançamento, restarão {brl(restante)}.")
            else:
                st.warning(
                    f"Este lançamento ultrapassará o orçamento em "
                    f"{brl(-restante)}."
                )
        else:
            st.info(
                "Ainda não há orçamento definido para esta categoria "
                "neste mês. Configure-o na aba de orçamento mensal."
            )

    forma = c3.selectbox("Forma de pagamento *", FORMAS)
    parc = a.number_input("Parcelas", 1, 60, 1)
    venc = b.date_input("Vencimento", date.today())
    pago = c3.checkbox("Já pago?")
    dpag = a.date_input("Data do pagamento", date.today())
    tipo = b.selectbox("Tipo de despesa", TIPOS)
    cls = c3.selectbox("Classificação", CLASSES)
    conta = a.selectbox("Conta bancária", ["—"] + CONTAS)

    if st.button("💾 Salvar lançamento"):
        if not desc or val <= 0:
            st.error("Preencha descrição e valor.")
        else:
            with con() as c:
                c.execute(
                    """INSERT INTO lanc(
                        data, descricao, natureza, categoria, tipo, classe,
                        vencimento, pagamento, valor, forma, parcelas, conta
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        str(d), desc, nat, cat2,
                        tipo if nat == "Despesa" else None,
                        cls if nat == "Despesa" else None,
                        str(venc), str(dpag) if pago else None,
                        val, forma, int(parc),
                        None if conta == "—" else conta,
                    ),
                )
            st.success("Lançamento salvo!")
            st.rerun()


with abas[8]:
    st.subheader("💰 Orçamento mensal por categoria")

    salvar_orcamento = st.button(
        "💾 Salvar orçamento",
        key="salvar_orcamento",
    )

    anos_orc = sorted(
        set(df["ano"].dropna().astype(int)) | {date.today().year}
    ) if len(df) else [date.today().year]

    col_ano, col_mes = st.columns(2)
    ano_orc = col_ano.selectbox("Ano do orçamento", anos_orc)
    mes_orc = col_mes.selectbox(
        "Mês do orçamento",
        range(1, 13),
        format_func=lambda m: MESES[m - 1],
        index=date.today().month - 1,
    )

    categoria_orc = st.selectbox("Categoria", CATEGORIAS)

    with con() as c:
        linha = c.execute(
            """SELECT valor FROM orcamento_categoria
               WHERE ano=? AND mes=? AND categoria=?""",
            (ano_orc, mes_orc, categoria_orc),
        ).fetchone()

    valor_atual = float(linha[0]) if linha else 0.0
    valor_orc = st.number_input(
        "Valor do orçamento (R$)",
        min_value=0.0,
        value=valor_atual,
        step=0.01,
        key=f"valor_orc_{ano_orc}_{mes_orc}_{categoria_orc}",
    )

    if salvar_orcamento:
        with con() as c:
            c.execute(
                """INSERT INTO orcamento_categoria (ano, mes, categoria, valor)
                   VALUES (?, ?, ?, ?)
                   ON CONFLICT (ano, mes, categoria)
                   DO UPDATE SET valor=excluded.valor""",
                (ano_orc, mes_orc, categoria_orc, valor_orc),
            )

        st.success("Orçamento salvo!")
        st.rerun()



               

        with con() as c:
            orcamentos = pd.read_sql(
                """SELECT categoria AS Categoria, valor AS Orçamento
                   FROM orcamento_categoria
                   WHERE ano=? AND mes=?
                   ORDER BY categoria""",
                c,
                params=(ano_orc, mes_orc),
            )

        if not orcamentos.empty:
            st.markdown("#### Orçamentos cadastrados neste mês")
            st.dataframe(orcamentos, use_container_width=True, hide_index=True)

with abas[2]:
    st.subheader("Lançamentos")

    q = st.text_input("🔎 Buscar descrição")
    v = (
        f[f.descricao.str.contains(q, case=False, na=False)]
        if (q and len(f))
        else f
    )

    st.dataframe(
        v.drop(columns=["ano", "mes"], errors="ignore"),
        use_container_width=True,
        hide_index=True,
    )

    if len(df):
        st.markdown("### ✏️ Alterar lançamento")

        ids = df["id"].tolist()

        lancamento_id = st.selectbox(
            "Selecione o lançamento",
            ids,
            format_func=lambda i: (
                f"#{i} - "
                f"{df.set_index('id').loc[i, 'descricao']} "
                f"({brl(df.set_index('id').loc[i, 'total'])})"
            ),
            key="editar_lancamento_id",
        )
st.markdown("### 🗑 Excluir lançamento")

lancamento_excluir_id = st.selectbox(
    "Selecione o lançamento para excluir",
    df["id"].tolist(),
    format_func=lambda i: (
        f"#{i} - {df.set_index('id').loc[i, 'descricao']} "
        f"({brl(df.set_index('id').loc[i, 'total'])})"
    ),
    key="selecionar_lancamento_excluir",
)

confirmar_exclusao = st.checkbox(
    "Confirmo que quero excluir este lançamento",
    key="confirmar_exclusao_lancamento",
)

if st.button("🗑 Excluir lançamento", key="botao_excluir_lancamento"):
    if confirmar_exclusao:
        with con() as c:
            c.execute(
                "DELETE FROM lanc WHERE id=?",
                (int(lancamento_excluir_id),),
            )
        st.rerun()
    else:
        st.warning("Marque a confirmação antes de excluir.")
               
        registro = df.set_index("id").loc[lancamento_id]

        with st.form("form_editar_lancamento"):
            col1, col2, col3 = st.columns(3)

            data_editar = col1.date_input(
                "Data",
                value=(
                    registro["data"].date()
                    if pd.notna(registro["data"])
                    else date.today()
                ),
            )

            descricao_editar = col2.text_input(
                "Descrição",
                value=str(registro["descricao"] or ""),
            )

            natureza_editar = col3.selectbox(
                "Natureza",
                ["Despesa", "Receita"],
                index=(
                    0
                    if registro["natureza"] == "Despesa"
                    else 1
                ),
            )

            col4, col5, col6 = st.columns(3)

            categorias_disponiveis = (
                CATEGORIAS
                if registro["categoria"] in CATEGORIAS
                else CATEGORIAS + [registro["categoria"]]
            )

            categoria_editar = col4.selectbox(
                "Categoria",
                categorias_disponiveis,
                index=categorias_disponiveis.index(
                    registro["categoria"]
                ),
            )

            valor_editar = col5.number_input(
                "Valor",
                min_value=0.0,
                value=float(registro["valor"]),
                step=0.01,
                format="%.2f",
            )

            formas_disponiveis = (
                FORMAS
                if registro["forma"] in FORMAS
                else FORMAS + [registro["forma"]]
            )

            forma_editar = col6.selectbox(
                "Forma de pagamento",
                formas_disponiveis,
                index=formas_disponiveis.index(registro["forma"]),
            )

            col7, col8, col9 = st.columns(3)

            vencimento_editar = col7.date_input(
                "Vencimento",
                value=(
                    registro["vencimento"].date()
                    if pd.notna(registro["vencimento"])
                    else date.today()
                ),
            )

            pago_editar = col8.checkbox(
                "Já pago?",
                value=pd.notna(registro["pagamento"]),
            )

            data_pagamento_editar = col9.date_input(
                "Data do pagamento",
                value=(
                    registro["pagamento"].date()
                    if pd.notna(registro["pagamento"])
                    else date.today()
                ),
            )

            col10, col11, col12 = st.columns(3)

            tipos_disponiveis = (
                TIPOS
                if registro["tipo"] in TIPOS
                else TIPOS + [str(registro["tipo"])]
            )

            tipo_editar = col10.selectbox(
                "Tipo",
                tipos_disponiveis,
                index=tipos_disponiveis.index(registro["tipo"]),
            )

            classes_disponiveis = (
                CLASSES
                if registro["classe"] in CLASSES
                else CLASSES + [str(registro["classe"])]
            )

            classe_editar = col11.selectbox(
                "Classificação",
                classes_disponiveis,
                index=classes_disponiveis.index(registro["classe"]),
            )

            parcelas_editar = col12.number_input(
                "Parcelas",
                min_value=1,
                max_value=60,
                value=int(registro["parcelas"])
                if pd.notna(registro["parcelas"])
                else 1,
            )

            conta_editar = st.selectbox(
                "Conta bancária",
                ["—"] + CONTAS,
                index=(
                    CONTAS.index(registro["conta"]) + 1
                    if pd.notna(registro["conta"])
                    and registro["conta"] in CONTAS
                    else 0
                ),
            )

            salvar_edicao = st.form_submit_button(
                "💾 Alterar lançamento"
            )

        if salvar_edicao:
            if not descricao_editar or valor_editar <= 0:
                st.error("Preencha a descrição e informe um valor válido.")
            else:
                with con() as c:
                    c.execute(
                        """
                        UPDATE lanc
                        SET data=?,
                            descricao=?,
                            natureza=?,
                            categoria=?,
                            tipo=?,
                            classe=?,
                            vencimento=?,
                            pagamento=?,
                            valor=?,
                            forma=?,
                            parcelas=?,
                            conta=?
                        WHERE id=?
                        """,
                        (
                            str(data_editar),
                            descricao_editar,
                            natureza_editar,
                            categoria_editar,
                            (
                                tipo_editar
                                if natureza_editar == "Despesa"
                                else None
                            ),
                            (
                                classe_editar
                                if natureza_editar == "Despesa"
                                else None
                            ),
                            str(vencimento_editar),
                            (
                                str(data_pagamento_editar)
                                if pago_editar
                                else None
                            ),
                            float(valor_editar),
                            forma_editar,
                            int(parcelas_editar),
                            (
                                None
                                if conta_editar == "—"
                                else conta_editar
                            ),
                            int(lancamento_id),
                        ),
                    )

                st.success("Lançamento alterado com sucesso!")
                st.rerun()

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
    ida = b.date_input("Data de ida", date(2027, 1, 25))
    volta = c3.date_input("Data de volta", date(2027, 1, 31))
    adultos = d4.number_input("Adultos", 0, 20, 2)
    criancas = d4.number_input("Crianças", 0, 20, 2)
    st.caption(f"Noites: {(volta - ida).days}")

    st.markdown("**Rendimentos que vou receber**")
    rend = st.data_editor(
        tabela(
            "f_rend",
            pd.DataFrame({
                "Fonte": ["Férias (1/3)", "Outros"],
                "Data": ["2027-01-26", "2027-01-26"],
                "Valor": [4494.02, 1500.0],
                "Obs": ["Férias", "APIP"],
            }),
        ),
        num_rows="dynamic",
        use_container_width=True,
        key="rend",
    )

    st.markdown("**Cotações de hotéis / pousadas**")
    hot = st.data_editor(
        tabela(
            "f_hotel",
            pd.DataFrame({
                "Hotel": ["Lagoa Ecotawes"],
                "Fonte": ["APP Booking"],
                "Noites": [6],
                "Diária": [636.96],
                "Escolhido": [True],
                "Obs": ["Meia pensão"],
            }),
        ),
        num_rows="dynamic",
        use_container_width=True,
        key="hot",
    )

    st.markdown("**Passeios e outros gastos**")
    gas = st.data_editor(
        tabela(
            "f_gasto",
            pd.DataFrame({
                "Tipo": ["Passeios", "Outros"],
                "Descrição": ["Passeios e saídas", "Outros gastos"],
                "Valor": [1220.0, 644.0],
            }),
        ),
        num_rows="dynamic",
        use_container_width=True,
        key="gas",
    )

    if st.button("💾 Salvar planejamento"):
        salvar_tabela("f_rend", rend)
        salvar_tabela("f_hotel", hot)
        salvar_tabela("f_gasto", gas)
        st.success("Planejamento salvo!")

    tr = pd.to_numeric(rend["Valor"], errors="coerce").fillna(0).sum()

    hotel_escolhido = hot[hot["Escolhido"].fillna(False).eq(True)]
    noites = pd.to_numeric(hotel_escolhido["Noites"], errors="coerce").fillna(0)
    diaria = pd.to_numeric(hotel_escolhido["Diária"], errors="coerce").fillna(0)
    hosp = (noites * diaria).sum()

    gastos = pd.to_numeric(gas["Valor"], errors="coerce").fillna(0).sum()
    tg = hosp + gastos

    m = st.columns(4)
    m[0].metric("Rendimentos", brl(tr))
    m[1].metric("Total de gastos", brl(tg))
    m[2].metric("Saldo", brl(tr - tg))
    m[3].metric("% comprometido", f"{tg / tr:.1%}" if tr else "0%")

    if tr >= tg:
        st.success("Dentro do orçamento")
    else:
        st.error("Acima do orçamento")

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
                           
st.session_state["_limpar_form_novo"] = True
st.success("Lançamento salvo!")
st.rerun()
                st.rerun()


