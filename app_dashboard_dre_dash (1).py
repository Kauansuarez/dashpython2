import io
import os
from functools import lru_cache

import pandas as pd
import plotly.express as px
from dash import Dash, Input, Output, State, dcc, html, dash_table, no_update
from dash.exceptions import PreventUpdate
from flask import Flask, request, redirect, session, send_file
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import cm
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas
from werkzeug.security import check_password_hash, generate_password_hash


ARQUIVO_PADRAO = os.getenv("DRE_ARQUIVO", "DRE 2019.xlsx")
SECRET_KEY = os.getenv("DASH_SECRET_KEY", "troque-esta-chave-em-producao")

# Usuários de demonstração. Em produção, substitua por banco de dados.
USERS = {
    "admin": generate_password_hash("admin123"),
    "analista": generate_password_hash("dre2026"),
}

MESES_PT = {
    1: "Jan",
    2: "Fev",
    3: "Mar",
    4: "Abr",
    5: "Mai",
    6: "Jun",
    7: "Jul",
    8: "Ago",
    9: "Set",
    10: "Out",
    11: "Nov",
    12: "Dez",
}

server = Flask(__name__)
server.secret_key = SECRET_KEY
app = Dash(__name__, server=server, suppress_callback_exceptions=True, title="Painel DRE - Dash")


def usuario_logado() -> bool:
    return bool(session.get("logged_in"))


@lru_cache(maxsize=4)
def carregar_dados(caminho_arquivo: str):
    plano = pd.read_excel(caminho_arquivo, sheet_name="Plano de Contas")
    realizado = pd.read_excel(caminho_arquivo, sheet_name="Realizado")
    orcado = pd.read_excel(caminho_arquivo, sheet_name="Orçado")

    for df in (plano, realizado, orcado):
        df["Conta"] = df["Conta"].astype(str)

    realizado["Mês/Ano"] = pd.to_datetime(realizado["Mês/Ano"])
    orcado["Mês/Ano"] = pd.to_datetime(orcado["Mês/Ano"])

    df_real = realizado.merge(plano, on="Conta", how="left")
    df_orc = orcado.merge(plano, on="Conta", how="left")

    df_real = df_real.rename(columns={"Valor Realizado": "Valor Realizado"})
    df_orc = df_orc.rename(columns={"Valor Orçado": "Valor Orçado"})

    base = df_real.merge(
        df_orc[["Mês/Ano", "Conta", "Valor Orçado"]],
        on=["Mês/Ano", "Conta"],
        how="outer",
    )

    base["Descrição da Conta"] = base["Descrição da Conta"].fillna("Sem descrição")
    base["Nível 1"] = base["Nível 1"].fillna("Sem Nível 1")
    base["Nível 2"] = base["Nível 2"].fillna("Sem Nível 2")
    base["Valor Realizado"] = base["Valor Realizado"].fillna(0.0)
    base["Valor Orçado"] = base["Valor Orçado"].fillna(0.0)

    base["Ano"] = base["Mês/Ano"].dt.year
    base["Mes"] = base["Mês/Ano"].dt.month
    base["Mes_Ordem"] = base["Ano"] * 100 + base["Mes"]
    base["Mes_Nome"] = base["Mes"].map(MESES_PT) + "/" + base["Ano"].astype(str)

    base["Variação Absoluta"] = base["Valor Realizado"] - base["Valor Orçado"]
    base["Variação %"] = base.apply(
        lambda row: (row["Variação Absoluta"] / row["Valor Orçado"]) if row["Valor Orçado"] not in (0, 0.0) else None,
        axis=1,
    )

    # Heurística simples para detectar perda:
    # - despesas/custos acima do orçado
    # - receitas abaixo do orçado
    texto_nivel = (
        base["Nível 1"].astype(str).str.lower()
        + " "
        + base["Nível 2"].astype(str).str.lower()
        + " "
        + base["Descrição da Conta"].astype(str).str.lower()
    )

    eh_receita = texto_nivel.str.contains("receita|venda|faturamento")
    perda_receita = eh_receita & (base["Valor Realizado"] < base["Valor Orçado"])
    perda_despesa = (~eh_receita) & (base["Valor Realizado"] > base["Valor Orçado"])
    base["Perda Detectada"] = perda_receita | perda_despesa

    base["Impacto da Perda"] = 0.0
    base.loc[perda_receita, "Impacto da Perda"] = base.loc[perda_receita, "Valor Orçado"] - base.loc[perda_receita, "Valor Realizado"]
    base.loc[perda_despesa, "Impacto da Perda"] = base.loc[perda_despesa, "Valor Realizado"] - base.loc[perda_despesa, "Valor Orçado"]

    return base


def moeda(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def percentual(valor):
    if pd.isna(valor):
        return "-"
    return f"{valor * 100:,.2f}%".replace(",", "X").replace(".", ",").replace("X", ".")


def filtrar_dados(df, anos_sel, n1_sel, n2_sel, contas_sel):
    filtrado = df.copy()
    if anos_sel:
        filtrado = filtrado[filtrado["Ano"].isin(anos_sel)]
    if n1_sel:
        filtrado = filtrado[filtrado["Nível 1"].isin(n1_sel)]
    if n2_sel:
        filtrado = filtrado[filtrado["Nível 2"].isin(n2_sel)]
    if contas_sel:
        filtrado = filtrado[filtrado["Descrição da Conta"].isin(contas_sel)]
    return filtrado


def montar_cards(kpis):
    return html.Div(
        className="cards-grid",
        children=[
            html.Div([html.H4("Realizado"), html.P(moeda(kpis["realizado"]))], className="card-metrica"),
            html.Div([html.H4("Orçado"), html.P(moeda(kpis["orcado"]))], className="card-metrica"),
            html.Div([html.H4("Desvio"), html.P(moeda(kpis["desvio"]))], className="card-metrica"),
            html.Div([html.H4("Perdas detectadas"), html.P(str(kpis["qtd_perdas"]))], className="card-metrica alerta"),
        ],
    )


def layout_login(mensagem=""):
    return html.Div(
        className="login-wrapper",
        children=[
            html.Div(
                className="login-box",
                children=[
                    html.H2("Painel DRE - Login"),
                    html.P("Entre com usuário e senha para acessar o painel."),
                    dcc.Input(id="login-usuario", type="text", placeholder="Usuário", className="input-login"),
                    dcc.Input(id="login-senha", type="password", placeholder="Senha", className="input-login"),
                    html.Button("Entrar", id="btn-login", className="btn-primary"),
                    html.Div(mensagem, id="login-mensagem", className="mensagem-erro"),
                    html.Small("Usuários de teste: admin/admin123 ou analista/dre2026"),
                ],
            )
        ],
    )


def layout_dashboard():
    df = carregar_dados(ARQUIVO_PADRAO)
    anos = sorted(df["Ano"].dropna().unique())
    n1 = sorted(df["Nível 1"].dropna().unique())
    n2 = sorted(df["Nível 2"].dropna().unique())
    contas = sorted(df["Descrição da Conta"].dropna().unique())

    return html.Div(
        className="page",
        children=[
            dcc.Location(id="url", refresh=False),
            dcc.Store(id="store-login", storage_type="session"),
            html.Div(
                className="topbar",
                children=[
                    html.Div([
                        html.H1("Painel Interativo de Análise DRE"),
                        html.P("Comparativo entre realizado e orçado com detecção automática de perdas."),
                    ]),
                    html.Div([
                        html.A("Exportar PDF", href="/exportar-pdf", className="btn-primary", target="_blank"),
                        html.A("Sair", href="/logout", className="btn-secondary"),
                    ], className="topbar-actions"),
                ],
            ),
            html.Div(
                className="filtros",
                children=[
                    html.Div([
                        html.Label("Ano"),
                        dcc.Dropdown(anos, anos, multi=True, id="filtro-ano"),
                    ]),
                    html.Div([
                        html.Label("Nível 1"),
                        dcc.Dropdown(n1, n1, multi=True, id="filtro-n1"),
                    ]),
                    html.Div([
                        html.Label("Nível 2"),
                        dcc.Dropdown(n2, n2, multi=True, id="filtro-n2"),
                    ]),
                    html.Div([
                        html.Label("Conta / Descrição"),
                        dcc.Dropdown(contas, multi=True, id="filtro-conta", placeholder="Selecione contas específicas"),
                    ]),
                ],
            ),
            html.Div(id="cards-kpi"),
            html.Div(
                className="graficos-grid",
                children=[
                    html.Div([
                        html.H3("Comparativo Real x Orçado"),
                        dcc.Graph(id="grafico-comparativo"),
                    ], className="painel"),
                    html.Div([
                        html.H3("Perdas por conta"),
                        dcc.Graph(id="grafico-perdas"),
                    ], className="painel"),
                ],
            ),
            html.Div(
                className="painel",
                children=[
                    html.H3("Tabela comparativa"),
                    dash_table.DataTable(
                        id="tabela-comparativa",
                        page_size=12,
                        sort_action="native",
                        filter_action="native",
                        style_table={"overflowX": "auto"},
                        style_cell={"textAlign": "left", "padding": "8px", "fontFamily": "Arial"},
                        style_header={"fontWeight": "bold", "backgroundColor": "#e9f0ff"},
                        style_data_conditional=[
                            {
                                "if": {"filter_query": "{Perda Detectada} = Sim", "column_id": "Perda Detectada"},
                                "backgroundColor": "#ffe5e5",
                                "color": "#8b0000",
                                "fontWeight": "bold",
                            }
                        ],
                    ),
                ],
            ),
            html.Div(
                className="painel",
                children=[
                    html.H3("Perdas detectadas automaticamente"),
                    dash_table.DataTable(
                        id="tabela-perdas",
                        page_size=10,
                        sort_action="native",
                        style_table={"overflowX": "auto"},
                        style_cell={"textAlign": "left", "padding": "8px", "fontFamily": "Arial"},
                        style_header={"fontWeight": "bold", "backgroundColor": "#fff1f1"},
                    ),
                ],
            ),
        ],
    )


app.layout = html.Div([dcc.Location(id="router", refresh=False), html.Div(id="page-content")])


@app.callback(Output("page-content", "children"), Input("router", "pathname"))
def renderizar_pagina(_pathname):
    if usuario_logado():
        return layout_dashboard()
    return layout_login()


@app.callback(
    Output("login-mensagem", "children"),
    Output("router", "pathname", allow_duplicate=True),
    Input("btn-login", "n_clicks"),
    State("login-usuario", "value"),
    State("login-senha", "value"),
    prevent_initial_call=True,
)
def processar_login(_n_clicks, usuario, senha):
    if not usuario or not senha:
        return "Informe usuário e senha.", no_update

    senha_hash = USERS.get(usuario)
    if senha_hash and check_password_hash(senha_hash, senha):
        session["logged_in"] = True
        session["username"] = usuario
        return "", "/"

    return "Usuário ou senha inválidos.", no_update


@app.callback(
    Output("cards-kpi", "children"),
    Output("grafico-comparativo", "figure"),
    Output("grafico-perdas", "figure"),
    Output("tabela-comparativa", "data"),
    Output("tabela-comparativa", "columns"),
    Output("tabela-perdas", "data"),
    Output("tabela-perdas", "columns"),
    Input("filtro-ano", "value"),
    Input("filtro-n1", "value"),
    Input("filtro-n2", "value"),
    Input("filtro-conta", "value"),
)
def atualizar_dashboard(anos_sel, n1_sel, n2_sel, contas_sel):
    if not usuario_logado():
        raise PreventUpdate

    df = carregar_dados(ARQUIVO_PADRAO)
    df_f = filtrar_dados(df, anos_sel, n1_sel, n2_sel, contas_sel)

    if df_f.empty:
        fig_vazio = px.bar(title="Sem dados para os filtros escolhidos")
        return (
            montar_cards({"realizado": 0, "orcado": 0, "desvio": 0, "qtd_perdas": 0}),
            fig_vazio,
            fig_vazio,
            [],
            [],
            [],
            [],
        )

    resumo_mensal = (
        df_f.groupby(["Mes_Ordem", "Mes_Nome"], as_index=False)[["Valor Realizado", "Valor Orçado"]]
        .sum()
        .sort_values("Mes_Ordem")
    )

    fig_comp = px.bar(
        resumo_mensal,
        x="Mes_Nome",
        y=["Valor Realizado", "Valor Orçado"],
        barmode="group",
        title="Realizado x Orçado por mês",
        labels={"value": "Valor", "variable": "Tipo"},
    )

    perdas = (
        df_f[df_f["Perda Detectada"]]
        .groupby("Descrição da Conta", as_index=False)["Impacto da Perda"]
        .sum()
        .sort_values("Impacto da Perda", ascending=False)
        .head(10)
    )

    fig_perdas = px.bar(
        perdas,
        x="Impacto da Perda",
        y="Descrição da Conta",
        orientation="h",
        title="Top 10 perdas detectadas",
    )
    fig_perdas.update_layout(yaxis={"categoryorder": "total ascending"})

    tabela = (
        df_f.groupby(
            ["Mes_Ordem", "Mes_Nome", "Conta", "Descrição da Conta", "Nível 1", "Nível 2"], as_index=False
        )[["Valor Realizado", "Valor Orçado", "Variação Absoluta", "Impacto da Perda"]]
        .sum()
        .sort_values(["Mes_Ordem", "Descrição da Conta"])
    )
    tabela["Variação %"] = tabela.apply(
        lambda row: (row["Variação Absoluta"] / row["Valor Orçado"]) if row["Valor Orçado"] not in (0, 0.0) else None,
        axis=1,
    )
    tabela["Perda Detectada"] = tabela["Impacto da Perda"].gt(0).map({True: "Sim", False: "Não"})

    exibir = tabela.copy()
    for col in ["Valor Realizado", "Valor Orçado", "Variação Absoluta", "Impacto da Perda"]:
        exibir[col] = exibir[col].map(moeda)
    exibir["Variação %"] = exibir["Variação %"].map(percentual)

    perdas_detalhe = (
        df_f[df_f["Perda Detectada"]]
        .sort_values("Impacto da Perda", ascending=False)
        [["Mes_Nome", "Conta", "Descrição da Conta", "Nível 1", "Nível 2", "Valor Realizado", "Valor Orçado", "Impacto da Perda"]]
        .copy()
    )
    for col in ["Valor Realizado", "Valor Orçado", "Impacto da Perda"]:
        perdas_detalhe[col] = perdas_detalhe[col].map(moeda)

    kpis = {
        "realizado": df_f["Valor Realizado"].sum(),
        "orcado": df_f["Valor Orçado"].sum(),
        "desvio": df_f["Variação Absoluta"].sum(),
        "qtd_perdas": int(df_f["Perda Detectada"].sum()),
    }

    return (
        montar_cards(kpis),
        fig_comp,
        fig_perdas,
        exibir.to_dict("records"),
        [{"name": c, "id": c} for c in exibir.columns if c != "Mes_Ordem"],
        perdas_detalhe.to_dict("records"),
        [{"name": c, "id": c} for c in perdas_detalhe.columns],
    )


@server.route("/logout")
def logout():
    session.clear()
    return redirect("/")


def gerar_pdf_dashboard(df_filtrado: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=landscape(A4))
    largura, altura = landscape(A4)

    pdf.setTitle("Painel DRE - Exportação")
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(1.5 * cm, altura - 1.5 * cm, "Painel Comparativo DRE")
    pdf.setFont("Helvetica", 10)
    pdf.drawString(1.5 * cm, altura - 2.2 * cm, "Relatório exportado do dashboard Dash")

    realizado = df_filtrado["Valor Realizado"].sum()
    orcado = df_filtrado["Valor Orçado"].sum()
    desvio = df_filtrado["Variação Absoluta"].sum()
    perdas = int(df_filtrado["Perda Detectada"].sum())

    y = altura - 3.5 * cm
    for titulo, valor in [
        ("Total Realizado", moeda(realizado)),
        ("Total Orçado", moeda(orcado)),
        ("Desvio", moeda(desvio)),
        ("Perdas Detectadas", str(perdas)),
    ]:
        pdf.setFillColor(colors.HexColor("#EAF2FF"))
        pdf.roundRect(1.5 * cm, y - 0.35 * cm, 6.2 * cm, 1.0 * cm, 8, fill=1, stroke=0)
        pdf.setFillColor(colors.black)
        pdf.setFont("Helvetica-Bold", 11)
        pdf.drawString(1.8 * cm, y + 0.1 * cm, titulo)
        pdf.setFont("Helvetica", 11)
        pdf.drawString(5.1 * cm, y + 0.1 * cm, valor)
        y -= 1.3 * cm

    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawString(1.5 * cm, y - 0.2 * cm, "Resumo mensal")
    y -= 0.9 * cm

    resumo = (
        df_filtrado.groupby(["Mes_Ordem", "Mes_Nome"], as_index=False)[["Valor Realizado", "Valor Orçado", "Variação Absoluta"]]
        .sum()
        .sort_values("Mes_Ordem")
        .head(12)
    )

    colunas = ["Mês", "Realizado", "Orçado", "Desvio"]
    larguras = [4.0 * cm, 4.3 * cm, 4.3 * cm, 4.3 * cm]
    x0 = 1.5 * cm

    def celula(texto, x, y_pos, largura_col, negrito=False, fundo=None):
        if fundo:
            pdf.setFillColor(fundo)
            pdf.rect(x, y_pos - 0.55 * cm, largura_col, 0.7 * cm, fill=1, stroke=0)
        pdf.setFillColor(colors.black)
        pdf.setFont("Helvetica-Bold" if negrito else "Helvetica", 10)
        txt = str(texto)
        while stringWidth(txt, pdf._fontname, 10) > largura_col - 0.2 * cm and len(txt) > 3:
            txt = txt[:-4] + "..."
        pdf.drawString(x + 0.1 * cm, y_pos - 0.1 * cm, txt)

    x = x0
    for col, larg in zip(colunas, larguras):
        celula(col, x, y, larg, negrito=True, fundo=colors.HexColor("#D9E6FF"))
        x += larg

    y -= 0.75 * cm
    for _, row in resumo.iterrows():
        x = x0
        linha = [row["Mes_Nome"], moeda(row["Valor Realizado"]), moeda(row["Valor Orçado"]), moeda(row["Variação Absoluta"])]
        for valor, larg in zip(linha, larguras):
            celula(valor, x, y, larg)
            x += larg
        y -= 0.7 * cm
        if y < 3 * cm:
            pdf.showPage()
            y = altura - 2 * cm

    top_perdas = (
        df_filtrado[df_filtrado["Perda Detectada"]]
        .groupby("Descrição da Conta", as_index=False)["Impacto da Perda"]
        .sum()
        .sort_values("Impacto da Perda", ascending=False)
        .head(8)
    )

    y -= 0.4 * cm
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawString(1.5 * cm, y, "Principais perdas")
    y -= 0.8 * cm

    for _, row in top_perdas.iterrows():
        pdf.setFont("Helvetica", 10)
        texto = f"- {row['Descrição da Conta']}: {moeda(row['Impacto da Perda'])}"
        pdf.drawString(1.8 * cm, y, texto[:115])
        y -= 0.55 * cm
        if y < 2 * cm:
            pdf.showPage()
            y = altura - 2 * cm

    pdf.save()
    buffer.seek(0)
    return buffer.read()


@server.route("/exportar-pdf")
def exportar_pdf():
    if not usuario_logado():
        return redirect("/")

    df = carregar_dados(ARQUIVO_PADRAO)

    anos_sel = request.args.getlist("ano", type=int)
    n1_sel = request.args.getlist("n1")
    n2_sel = request.args.getlist("n2")
    contas_sel = request.args.getlist("conta")

    df_f = filtrar_dados(df, anos_sel, n1_sel, n2_sel, contas_sel)
    if df_f.empty:
        df_f = df

    pdf_bytes = gerar_pdf_dashboard(df_f)
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype="application/pdf",
        as_attachment=True,
        download_name="painel_dre_exportado.pdf",
    )


app.index_string = """
<!DOCTYPE html>
<html>
    <head>
        {%metas%}
        <title>{%title%}</title>
        {%favicon%}
        {%css%}
        <style>
            body { font-family: Arial, sans-serif; margin: 0; background: #f5f7fb; color: #1f2937; }
            .page { padding: 24px; }
            .topbar { display: flex; justify-content: space-between; align-items: center; gap: 16px; margin-bottom: 24px; }
            .topbar-actions { display: flex; gap: 12px; }
            .btn-primary, .btn-secondary {
                display: inline-block; padding: 10px 16px; border-radius: 10px; text-decoration: none; border: none; cursor: pointer;
                font-weight: bold;
            }
            .btn-primary { background: #2563eb; color: white; }
            .btn-secondary { background: #e5e7eb; color: #111827; }
            .filtros { display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; margin-bottom: 20px; }
            .cards-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; margin-bottom: 20px; }
            .card-metrica, .painel {
                background: white; border-radius: 16px; padding: 18px; box-shadow: 0 4px 18px rgba(15, 23, 42, 0.08);
            }
            .card-metrica h4 { margin: 0 0 8px 0; font-size: 15px; }
            .card-metrica p { margin: 0; font-size: 24px; font-weight: bold; }
            .alerta { border-left: 6px solid #dc2626; }
            .graficos-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 20px; }
            .login-wrapper {
                min-height: 100vh; display: flex; align-items: center; justify-content: center;
                background: linear-gradient(135deg, #dbeafe, #eff6ff);
            }
            .login-box {
                width: 380px; background: white; border-radius: 18px; padding: 28px;
                box-shadow: 0 8px 24px rgba(15, 23, 42, 0.12); display: flex; flex-direction: column; gap: 12px;
            }
            .input-login { padding: 12px; border-radius: 10px; border: 1px solid #cbd5e1; }
            .mensagem-erro { color: #b91c1c; font-weight: bold; min-height: 20px; }
            @media (max-width: 980px) {
                .filtros, .cards-grid, .graficos-grid { grid-template-columns: 1fr; }
                .topbar { flex-direction: column; align-items: flex-start; }
            }
        </style>
    </head>
    <body>
        {%app_entry%}
        <footer>
            {%config%}
            {%scripts%}
            {%renderer%}
        </footer>
    </body>
</html>
"""


if __name__ == "__main__":
    if not os.path.exists(ARQUIVO_PADRAO):
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {ARQUIVO_PADRAO}")
    app.run(debug=True, host="0.0.0.0", port=8050)
