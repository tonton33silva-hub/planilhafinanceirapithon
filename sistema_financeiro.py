# -*- coding: utf-8 -*-
"""
CONTROLE FINANCEIRO PESSOAL - versão Python
Lê a planilha (aba Lançamentos + Cadastros), recalcula juros, atraso, status,
orçamento, Nubank (faturas/limite) e contas bancárias, e gera um dashboard
interativo (HTML) com gráficos modernos + alertas inteligentes + previsão.

Uso:  python controle_financeiro.py planilha.xlsx [--ano 2026] [--mes 11]
Requer: pandas, numpy, openpyxl, plotly
"""
import sys, argparse
import numpy as np, pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

MESES = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]
COR = dict(rec="#10B981", desp="#EF4444", eco="#3B82F6", neutro="#64748B", alerta="#F59E0B")
brl = lambda v: "R$ {:,.2f}".format(v).replace(",", "X").replace(".", ",").replace("X", ".")

# ------------------------------------------------------------------ 1. LEITURA
def carregar(caminho):
    cad = pd.read_excel(caminho, sheet_name="Cadastros", header=2)
    lan = pd.read_excel(caminho, sheet_name="Lançamentos", header=3)
    lan = lan.loc[:, ~lan.columns.astype(str).str.startswith("Unnamed")]
    juros = pd.to_numeric(cad.get("Juros ao mês (%)"), errors="coerce").dropna()
    juros = float(juros.iloc[0]) if len(juros) else 0.025
    juros = juros / 100 if juros > 1 else juros
    orc = cad[["Categorias", "Orçamento Mensal (R$)"]].dropna(subset=["Categorias"])
    orc["Categorias"] = orc["Categorias"].astype(str).str.strip()
    orc = orc.set_index("Categorias")["Orçamento Mensal (R$)"].fillna(0)
    cfg = {}
    try:
        nb = pd.read_excel(caminho, sheet_name="Nubank", header=None)
        cfg = dict(limite=float(nb.iloc[4, 2]), fecha=int(nb.iloc[5, 2]), vence=int(nb.iloc[6, 2]))
    except Exception:
        cfg = dict(limite=9501.0, fecha=15, vence=19)
    return lan, orc, juros, cfg

# ------------------------------------------------------------------ 2. REGRAS
def preparar(lan, juros, hoje=None):
    hoje = pd.Timestamp(hoje or pd.Timestamp.today().normalize())
    d = lan.copy()
    for c in ["Data Lançamento", "Vencimento", "Data Pagamento"]:
        d[c] = pd.to_datetime(d[c], errors="coerce", dayfirst=True)
    d["Valor"] = pd.to_numeric(d["Valor"], errors="coerce")
    d = d.dropna(subset=["Valor"]).copy()
    d["Categoria"] = d["Categoria"].astype(str).str.strip()
    ref = d["Data Pagamento"].fillna(hoje)
    atraso = (ref - d["Vencimento"]).dt.days.clip(lower=0).fillna(0)
    d["Dias de Atraso"] = atraso
    d["Juros"] = np.where(d["Natureza"].eq("Despesa"), d["Valor"] * juros / 30 * atraso, 0.0)
    d["Total"] = d["Valor"] + d["Juros"]
    d["Status"] = np.select(
        [d["Data Pagamento"].notna(), d["Vencimento"] < hoje],
        ["Pago", "Atrasado"], "A vencer")
    d["Ano"] = d["Vencimento"].dt.year.fillna(d["Data Lançamento"].dt.year)
    d["Mês"] = d["Vencimento"].dt.month.fillna(d["Data Lançamento"].dt.month)
    return d, hoje

def resumo_mensal(d, ano):
    x = d[d["Ano"] == ano]
    r = x[x.Natureza == "Receita"].groupby("Mês")["Total"].sum().reindex(range(1, 13), fill_value=0)
    s = x[x.Natureza == "Despesa"].groupby("Mês")["Total"].sum().reindex(range(1, 13), fill_value=0)
    m = pd.DataFrame({"Mês": MESES, "Receitas": r.values, "Despesas": s.values})
    m["Economia"] = m.Receitas - m.Despesas
    m["Acumulada"] = m.Economia.cumsum()
    return m

def previsao(m, mes_atual):
    """Projeção simples (tendência linear sobre os meses com movimento)."""
    h = m[(m.index < mes_atual) & ((m.Receitas > 0) | (m.Despesas > 0))]
    if len(h) < 2:
        return None
    x = np.arange(len(h))
    p = np.polyfit(x, h.Despesas.values, 1)
    return [max(0, p[0] * (len(h) + i) + p[1]) for i in range(3)]

def alertas(d, orc, juros, ano, mes, cfg, nub_usado):
    al = []
    atr = d[d.Status == "Atrasado"]
    if len(atr):
        al.append(f"⚠️ {len(atr)} conta(s) em atraso — juros acumulados {brl(atr.Juros.sum())}")
    x = d[(d.Ano == ano) & (d.Mês == mes) & (d.Natureza == "Despesa")]
    g = x.groupby("Categoria")["Total"].sum()
    for cat, v in g.items():
        b = orc.get(cat, 0)
        if b > 0 and v > b:
            al.append(f"🔴 {cat}: {brl(v)} gasto vs orçamento {brl(b)} (+{(v/b-1):.0%})")
    uso = nub_usado / cfg["limite"]
    if uso > .8:
        al.append(f"💳 Nubank com {uso:.0%} do limite usado ({brl(nub_usado)} de {brl(cfg['limite'])})")
    sem = d[(d["Data Pagamento"].notna()) & (d.get("Origem/Destino da Conta").isna()) &
            (d["Forma de Pagamento"].ne("Cartão Nubank"))] if "Origem/Destino da Conta" in d else []
    if len(sem):
        al.append(f"🏦 {len(sem)} lançamento(s) liquidado(s) sem conta bancária")
    return al or ["✔ Sem alertas."]

def nubank(d, cfg, hoje):
    c = d[d["Forma de Pagamento"].astype(str).str.contains("Nubank", na=False)].copy()
    c["Fatura"] = c["Data Lançamento"].dt.to_period("M")
    c.loc[c["Data Lançamento"].dt.day > cfg["fecha"], "Fatura"] += 1
    f = c.groupby("Fatura")["Valor"].sum().sort_index()
    aberto = f[f.index >= hoje.to_period("M")]
    return f, float(aberto.sum())

def bancos(d, ano):
    p = d[(d["Data Pagamento"].notna()) & (d["Data Pagamento"].dt.year == ano)]
    p = p[~p["Forma de Pagamento"].astype(str).str.contains("Nubank", na=False) | p["Categoria"].str.contains("CREDITO", na=False)]
    col = "Origem/Destino da Conta"
    p = p.assign(Conta=p[col].fillna("Sem conta") if col in p else "Sem conta")
    p["Fluxo"] = np.where(p.Natureza == "Receita", p.Valor, -p.Valor)
    p["Mês"] = p["Data Pagamento"].dt.month
    return p.pivot_table(index="Mês", columns="Conta", values="Fluxo", aggfunc="sum", fill_value=0).reindex(range(1, 13), fill_value=0)

# ------------------------------------------------------------------ 3. GRÁFICOS
def dashboard(d, orc, juros, cfg, ano, mes, hoje, saida="dashboard_financeiro.html"):
    m = resumo_mensal(d, ano)
    f, nub_aberto = nubank(d, cfg, hoje)
    usado = float(d[d["Forma de Pagamento"].astype(str).str.contains("Nubank", na=False)]["Valor"].sum())
    al = alertas(d, orc, juros, ano, mes, cfg, usado)
    rec, des = m.Receitas.sum(), m.Despesas.sum()
    taxa = (rec - des) / rec if rec else 0
    ano_d = d[(d.Ano == ano) & (d.Natureza == "Despesa")]
    prev = previsao(m.reset_index(drop=True).set_axis(range(1, 13)), mes)

    fig = make_subplots(
        rows=4, cols=2, vertical_spacing=.08, horizontal_spacing=.08,
        specs=[[{"type": "indicator"}, {"type": "indicator"}],
               [{"colspan": 2, "secondary_y": True}, None],
               [{"type": "bar"}, {"type": "domain"}],
               [{"type": "bar"}, {"type": "xy"}]],
        subplot_titles=("", "", "Evolução mensal e economia acumulada", "",
                        "Top 10 despesas por categoria", "Tipo de despesa",
                        "Orçamento x realizado (mês selecionado)", "Faturas do Nubank"))

    # KPIs
    fig.add_trace(go.Indicator(mode="number+delta", value=rec, title="Receitas",
        number=dict(prefix="R$ ", valueformat=",.0f", font=dict(color=COR["rec"]))), 1, 1)
    fig.add_trace(go.Indicator(mode="number", value=des, title="Despesas",
        number=dict(prefix="R$ ", valueformat=",.0f", font=dict(color=COR["desp"]))), 1, 2)

    # Evolução
    fig.add_trace(go.Bar(x=m.Mês, y=m.Receitas, name="Receitas", marker_color=COR["rec"]), 2, 1)
    fig.add_trace(go.Bar(x=m.Mês, y=m.Despesas, name="Despesas", marker_color=COR["desp"]), 2, 1)
    fig.add_trace(go.Scatter(x=m.Mês, y=m.Acumulada, name="Economia acumulada", mode="lines+markers",
        line=dict(color=COR["eco"], width=3), fill="tozeroy", fillcolor="rgba(59,130,246,.12)"), 2, 1, secondary_y=True)
    if prev:
        nx = [MESES[(mes - 1 + i) % 12] for i in range(3)]
        fig.add_trace(go.Scatter(x=nx, y=prev, name="Previsão despesas", mode="lines+markers",
            line=dict(color=COR["alerta"], dash="dot")), 2, 1)

    # Top 10
    top = ano_d.groupby("Categoria")["Total"].sum().nlargest(10).sort_values()
    fig.add_trace(go.Bar(x=top.values, y=top.index, orientation="h", marker_color=COR["desp"],
        text=[brl(v) for v in top.values], textposition="auto", showlegend=False), 3, 1)
    tp = ano_d.assign(Tipo=ano_d["Tipo de Despesa"].fillna("Não informado")).groupby("Tipo")["Total"].sum()
    fig.add_trace(go.Pie(labels=tp.index, values=tp.values, hole=.6, showlegend=False), 3, 2)

    # Orçamento x realizado
    mm = d[(d.Ano == ano) & (d.Mês == mes) & (d.Natureza == "Despesa")].groupby("Categoria")["Total"].sum()
    cats = sorted(set(mm.index) | set(orc[orc > 0].index))
    real = [mm.get(c, 0) for c in cats]; bud = [orc.get(c, 0) for c in cats]
    fig.add_trace(go.Bar(x=cats, y=bud, name="Orçado", marker_color="#CBD5E1"), 4, 1)
    fig.add_trace(go.Bar(x=cats, y=real, name="Realizado",
        marker_color=[COR["desp"] if r > b > 0 else COR["rec"] for r, b in zip(real, bud)]), 4, 1)

    # Nubank
    fig.add_trace(go.Bar(x=[str(i) for i in f.index], y=f.values, marker_color="#8A05BE",
        name="Fatura", showlegend=False), 4, 2)

    fig.update_layout(template="plotly_white", height=1500, barmode="group",
        font=dict(family="Segoe UI, Arial", size=13), margin=dict(t=170, l=40, r=40, b=40),
        title=dict(text=f"<b>DASHBOARD FINANCEIRO {ano}</b> · Poupança {taxa:.1%} · "
                        f"Juros pagos {brl(d[d.Ano==ano].Juros.sum())} · Fatura aberta {brl(nub_aberto)}", x=.01),
        legend=dict(orientation="h", y=1.0))
    fig.add_annotation(xref="paper", yref="paper", x=0, y=1.085, showarrow=False, align="left",
        text="<br>".join(al[:6]), font=dict(size=12, color="#B45309"))
    fig.write_html(saida, include_plotlyjs="cdn")
    return saida, al

# ------------------------------------------------------------------ 4. MAIN
if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx"); ap.add_argument("--ano", type=int); ap.add_argument("--mes", type=int)
    ap.add_argument("--saida", default="dashboard_financeiro.html")
    a = ap.parse_args()
    lan, orc, juros, cfg = carregar(a.xlsx)
    d, hoje = preparar(lan, juros)
    ano = a.ano or int(hoje.year); mes = a.mes or int(hoje.month)
    arq, al = dashboard(d, orc, juros, cfg, ano, mes, hoje, a.saida)
    print("Gerado:", arq); print("\n".join(al))
    m = resumo_mensal(d, ano); print(m.round(2).to_string(index=False))
    print(bancos(d, ano).round(2))
