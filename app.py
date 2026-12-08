"""PBL FIAP Fase 5 | Guardiões da Paulista | Pessoa 3.

Execute: python -m streamlit run app.py
As funções de cálculo são independentes da interface e aceitam DataFrames.
Nenhuma linha da massa recebida é gerada, imputada ou sobrescrita aqui.
"""

from pathlib import Path
import os

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


# 1. Contrato confirmado na planilha e no notebook da Pessoa 1.
ROOT = Path(__file__).resolve().parent
BASE_PADRAO = ROOT / "data" / "massa_dados_sensores_enchente_limpa.xlsx"
COLUNAS = ["id_leitura", "id_sensor", "tipo_local", "regiao", "data_hora",
           "nivel_agua_cm", "volume_chuva_mm", "umidade_solo_pct",
           "temperatura_c", "status_alerta"]
NUMERICAS = ["nivel_agua_cm", "volume_chuva_mm", "umidade_solo_pct", "temperatura_c"]
LIMITES = {"atencao": 60.0, "alerta": 120.0, "critico": 180.0}
STATUS = ["normal", "atencao", "alerta", "critico"]
NOMES = {"normal": "Normal", "atencao": "Atenção", "alerta": "Alerta", "critico": "Crítico",
         "norte": "Norte", "sul": "Sul", "leste": "Leste", "oeste": "Oeste", "centro": "Centro",
         "rio": "Rio", "corrego": "Córrego", "galeria pluvial": "Galeria pluvial"}
CORES = {"Normal": "#15806A", "Atenção": "#B07900", "Alerta": "#C35C16", "Crítico": "#C6324C"}
REGIOES_CORES = {"Centro": "#6755A4", "Leste": "#206A91", "Norte": "#258076",
                "Oeste": "#AB7548", "Sul": "#B63E58"}
PAGINAS = ["Operacional", "Tática", "Estratégica", "Recomendações", "Dados e critérios"]
ANATEL_URL = "https://www.gov.br/anatel/pt-br/dados/utilidade-publica/alertas-de-desastres/perguntas-e-respostas"


def pt(valor, casas=2):
    """Formatação de exibição; os valores de cálculo permanecem numéricos."""
    if pd.isna(valor):
        return "N/D"
    return f"{valor:,.{casas}f}".replace(",", "§").replace(".", ",").replace("§", ".")


def classificar_nivel(nivel):
    """Mesmos intervalos da célula 12 (índice zero) do notebook da Giovanna."""
    return pd.Series(np.select(
        [nivel < LIMITES["atencao"], nivel < LIMITES["alerta"], nivel < LIMITES["critico"]],
        STATUS[:3], default="critico"), index=nivel.index, name="status_por_nivel")


def preparar_base(frame):
    """Valida o contrato, preserva as colunas originais e acrescenta derivados.

    A próxima leitura é identificada ANTES dos filtros. Assim, remover uma
    região da seleção nunca cria um intervalo artificial até a leitura seguinte
    que restou na tela. Empates de horário recebem duração zero, exceto a última
    leitura do ID nesse instante, ordenada por id_leitura.
    """
    faltantes = sorted(set(COLUNAS) - set(frame.columns))
    if faltantes:
        raise ValueError("Colunas obrigatórias ausentes: " + ", ".join(faltantes))
    df = frame.copy(deep=True)
    if df.empty:
        raise ValueError("A base está vazia.")
    if df[COLUNAS].isna().any().any():
        raise ValueError("A base contém valores ausentes. Revise a preparação antes de usar o painel.")
    df["data_hora"] = pd.to_datetime(df["data_hora"], errors="raise")
    if df["data_hora"].dt.tz is not None:
        raise ValueError("Use datas sem fuso, como na base recebida; não converta o fuso silenciosamente.")
    for c in NUMERICAS:
        df[c] = pd.to_numeric(df[c], errors="raise")
        if not np.isfinite(df[c].to_numpy(dtype=float)).all():
            raise ValueError(f"Valores não finitos em {c}.")
    if df["id_leitura"].duplicated().any():
        raise ValueError("id_leitura duplicado. O painel não remove registros da fonte automaticamente.")
    if (df["nivel_agua_cm"] < 0).any() or (df["volume_chuva_mm"] < 0).any():
        raise ValueError("Nível de água e volume de chuva devem ser não negativos.")
    if not df["umidade_solo_pct"].between(0, 100).all():
        raise ValueError("Umidade do solo fora do intervalo de 0 a 100%.")
    for c, opcoes in [("status_alerta", STATUS), ("regiao", ["norte", "sul", "leste", "oeste", "centro"]),
                      ("tipo_local", ["rio", "corrego", "galeria pluvial"])]:
        desconhecidos = set(df[c].unique()) - set(opcoes)
        if desconhecidos:
            raise ValueError(f"Categorias inesperadas em {c}: {sorted(desconhecidos)}")
    df = df.sort_values(["id_sensor", "data_hora", "id_leitura"], kind="stable").reset_index(drop=True)
    df["status_por_nivel"] = classificar_nivel(df["nivel_agua_cm"])
    df["status_divergente"] = df["status_alerta"].ne(df["status_por_nivel"])
    df["critico"] = df["status_alerta"].eq("critico")
    df["proxima_leitura"] = df.groupby("id_sensor", sort=False)["data_hora"].shift(-1)
    df["Região"] = df["regiao"].map(NOMES)
    df["Tipo de local"] = df["tipo_local"].map(NOMES)
    df["Status da base"] = df["status_alerta"].map(NOMES)
    df["Faixa do nível"] = df["status_por_nivel"].map(NOMES)
    df["mes"] = df["data_hora"].dt.to_period("M").astype(str)
    return df


def carregar_base(caminho=BASE_PADRAO):
    return preparar_base(pd.read_excel(caminho, engine="openpyxl"))


def filtrar_base(df, regioes, tipos, inicio, fim):
    """Datas de interface inclusivas; internamente [início, dia após o fim)."""
    ini = pd.Timestamp(inicio).normalize()
    end = pd.Timestamp(fim).normalize() + pd.Timedelta(days=1)
    if ini >= end:
        raise ValueError("A data inicial deve ser anterior ou igual à final.")
    return df.loc[df["regiao"].isin(regioes) & df["tipo_local"].isin(tipos)
                  & df["data_hora"].ge(ini) & df["data_hora"].lt(end)].copy()


def horas_modeladas(df, fim, limite_horas=24):
    """Estimativa por manutenção do status original entre leituras do mesmo ID.

    Duração = min(próxima leitura, leitura + limite, fim exclusivo) - leitura.
    Apenas intervalos iniciados por leituras do recorte são considerados.
    Não se extrapola a última leitura de cada ID da base completa.
    O limite de 24 h é hipótese de demonstração, não frequência observada.
    A duração pertence à região/tipo declarados na leitura inicial do intervalo.
    """
    if limite_horas <= 0:
        raise ValueError("O limite temporal deve ser positivo.")
    if df.empty:
        return pd.Series(index=df.index, dtype=float, name="horas_modeladas")
    end = pd.Timestamp(fim).normalize() + pd.Timedelta(days=1)
    duracao = (df["proxima_leitura"] - df["data_hora"]).dt.total_seconds() / 3600
    ate_fim = (end - df["data_hora"]).dt.total_seconds() / 3600
    horas = pd.concat([duracao.clip(upper=limite_horas), ate_fim], axis=1).min(axis=1)
    horas = horas.where(df["proxima_leitura"].notna(), 0).fillna(0).clip(lower=0)
    return horas.rename("horas_modeladas")


def ultimas_leituras(df, referencia):
    if df.empty:
        return df.copy()
    ultimas = df.sort_values(["data_hora", "id_leitura"], kind="stable").groupby("id_sensor", sort=False).tail(1).copy()
    ultimas["idade_horas"] = (pd.Timestamp(referencia) - ultimas["data_hora"]).dt.total_seconds() / 3600
    return ultimas.sort_values("id_sensor").reset_index(drop=True)


def correlacao(df):
    pares = df[["volume_chuva_mm", "nivel_agua_cm"]].dropna()
    if len(pares) < 3 or (pares.nunique() < 2).any():
        return float("nan")
    return float(pares["volume_chuva_mm"].corr(pares["nivel_agua_cm"]))


def indicadores(df, fim, referencia, limite_horas=24):
    ultimas = ultimas_leituras(df, referencia)
    horas = horas_modeladas(df, fim, limite_horas)
    total_h = float(horas.sum())
    crit_h = float(horas.loc[df["critico"]].sum())
    return {"leituras": len(df), "sensores_ativos": int(df["id_sensor"].nunique()),
            "nivel_medio_atual": float(ultimas["nivel_agua_cm"].mean()),
            "nivel_medio_periodo": float(df["nivel_agua_cm"].mean()),
            "leituras_criticas": int(df["critico"].sum()),
            "pct_leituras_criticas": 100 * float(df["critico"].mean()),
            "horas_modeladas": total_h, "horas_criticas": crit_h,
            "pct_tempo_critico": 100 * crit_h / total_h if total_h > 0 else float("nan"),
            "correlacao": correlacao(df), "divergencias": int(df["status_divergente"].sum())}


def ranking(df, dimensao):
    """Ocorrência = leitura marcada como crítica na fonte, não enchente distinta."""
    resumo = df.groupby(dimensao, observed=True).agg(
        Leituras=("id_leitura", "size"), Críticas=("critico", "sum"),
        Nivel_medio=("nivel_agua_cm", "mean"), Sensores=("id_sensor", "nunique"),
        Divergências=("status_divergente", "sum"))
    resumo["Críticas (%)"] = resumo["Críticas"] / resumo["Leituras"] * 100
    resumo = resumo.rename(columns={"Nivel_medio": "Nível médio (cm)"}).reset_index()
    return resumo.sort_values(["Críticas", "Críticas (%)", dimensao], ascending=[False, False, True]).reset_index(drop=True)


def resumo_mensal(df):
    if df.empty:
        return pd.DataFrame(columns=["mes", "Leituras", "Críticas", "Nível médio (cm)", "Chuva média (mm/leitura)", "Críticas (%)"])
    tab = df.groupby("mes", observed=True).agg(
        Leituras=("id_leitura", "size"), Críticas=("critico", "sum"),
        nivel=("nivel_agua_cm", "mean"), chuva=("volume_chuva_mm", "mean")).reset_index()
    tab["Críticas (%)"] = 100 * tab["Críticas"] / tab["Leituras"]
    return tab.rename(columns={"nivel": "Nível médio (cm)", "chuva": "Chuva média (mm/leitura)"})


def resumo_periodo(df, mes):
    d = df[df["mes"].eq(mes)]
    return {"Mês": mes, "Leituras": len(d), "Críticas": int(d["critico"].sum()),
            "Críticas (%)": 100 * float(d["critico"].mean()),
            "Nível médio (cm)": float(d["nivel_agua_cm"].mean()),
            "Chuva média (mm/leitura)": float(d["volume_chuva_mm"].mean())}


# 2. Gráficos. Não há amostragem oculta nem suavização preditiva.
def estilo(fig, altura=360):
    fig.update_layout(template="plotly_white", height=altura, font=dict(family="Arial", size=13, color="#24344A"),
                      margin=dict(l=15, r=35, t=25, b=35), paper_bgcolor="white", plot_bgcolor="white",
                      legend=dict(orientation="h", yanchor="bottom", y=1.03, x=0),
                      separators=",.", hovermode="closest")
    fig.update_xaxes(showgrid=False, zeroline=False)
    fig.update_yaxes(gridcolor="#E9EDF2", zeroline=False)
    return fig


def linhas_limite(fig):
    for codigo, limite in LIMITES.items():
        fig.add_hline(y=limite, line_dash="dot", line_width=1.4, line_color=CORES[NOMES[codigo]],
                      annotation_text=f"{NOMES[codigo]} {int(limite)} cm", annotation_position="top left")
    return fig


def grafico_temporal(df, sensor="Todos"):
    d = df if sensor == "Todos" else df[df["id_sensor"].eq(sensor)]
    diario = d.set_index("data_hora")["nivel_agua_cm"].resample("D").agg(["mean", "max", "count"])
    fig = go.Figure()
    for col, label, cor in [("max", "Máximo diário", "#C6324C"), ("mean", "Média diária", "#167D9A")]:
        fig.add_trace(go.Scatter(x=diario.index, y=diario[col], name=label, mode="lines+markers",
                                line=dict(color=cor, width=1.8), marker=dict(size=4), connectgaps=False,
                                customdata=diario["count"],
                                hovertemplate="%{x|%d/%m/%Y}<br>%{y:.2f} cm<br>%{customdata} leituras<extra>%{fullData.name}</extra>"))
    fig.update_yaxes(title="Nível da água (cm)", range=[0, max(205, d["nivel_agua_cm"].max() * 1.13)])
    fig.update_xaxes(title="Data da leitura", tickformat="%d/%m/%Y")
    return estilo(linhas_limite(fig), 365)


def grafico_ranking(tab, dimensao):
    fig = px.bar(tab.iloc[::-1], x="Críticas", y=dimensao, orientation="h", text="Críticas",
                 color_discrete_sequence=["#B73552"],
                 hover_data={"Leituras": True, "Críticas (%)": ":.2f", "Nível médio (cm)": ":.2f"})
    fig.update_traces(textposition="outside", cliponaxis=False)
    fig.update_xaxes(title="Leituras com status crítico na base", range=[0, max(1, tab["Críticas"].max() * 1.18)])
    fig.update_yaxes(title=None)
    return estilo(fig, max(285, 40 * len(tab)))


def grafico_dispersao(df):
    fig = px.scatter(df, x="volume_chuva_mm", y="nivel_agua_cm", color="Região",
                     color_discrete_map=REGIOES_CORES, opacity=0.42, render_mode="webgl",
                     hover_data={"id_sensor": True, "data_hora": True, "Tipo de local": True,
                                 "Status da base": True, "Faixa do nível": True},
                     labels={"volume_chuva_mm": "Chuva (mm por leitura)", "nivel_agua_cm": "Nível da água (cm)"})
    fig.update_traces(marker=dict(size=5))
    return estilo(fig, 380)


def exibir_grafico(fig, chave):
    st.plotly_chart(fig, key=chave, width="stretch", config={"displaylogo": False,
                    "toImageButtonOptions": {"format": "png", "filename": chave, "scale": 2}})


# 3. Interface Streamlit. main(df) permite reaproveitar o DataFrame da equipe.
def estilo_pagina():
    st.markdown("""<style>
    .stApp {background: #F5F7FA; font-family: Arial, sans-serif;}
    .block-container {padding-top: 2rem; padding-bottom: 2rem; max-width: 1450px;}
    [data-testid="stSidebar"] {background: #EAF0F5;}
    [data-testid="stMetric"] {background: white; border: 1px solid #DDE4ED;
       border-top: 3px solid #167D9A; border-radius: 9px; padding: 14px 15px; min-height: 112px;}
    [data-testid="stMetricValue"] {font-size: 1.85rem; color: #172D43;}
    [data-testid="stMetricLabel"] {font-size: .9rem;}
    .cabecalho {background: #152A40; padding: 25px 30px; border-radius: 10px; margin-bottom: 17px;}
    .cabecalho .equipe {color: #9BD9E5; font-size: .76rem; letter-spacing: .13em; font-weight: 700;}
    .cabecalho h1 {color: white; margin: 7px 0 6px; font-size: 1.9rem; line-height: 1.2;}
    .cabecalho p {color: #CDDCE7; margin: 0; font-size: .96rem;}
    h2 {font-size: 1.4rem !important;} h3 {font-size: 1.14rem !important;}
    [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p,
    [data-testid="stCaption"], [data-testid="stCaption"] p {color: #506177 !important;}
    @media (max-width: 700px) {.block-container {padding: 1rem;} .cabecalho {padding: 18px;}
       .cabecalho h1 {font-size: 1.55rem;} [data-testid="stMetricValue"] {font-size: 1.6rem;}}
    </style>""", unsafe_allow_html=True)


def cards(k):
    colunas = st.columns(4)
    colunas[0].metric("Tempo em estado crítico*", pt(k["pct_tempo_critico"]) + "%" if pd.notna(k["pct_tempo_critico"]) else "N/D",
                     help="Estimativa ponderada pelas horas entre leituras. Não é a porcentagem de registros.")
    colunas[1].metric("Sensores ativos no período", pt(k["sensores_ativos"], 0),
                     help="Quantidade de IDs distintos com pelo menos uma leitura no recorte. Não significa conexão online.")
    colunas[2].metric("Nível médio atual*", pt(k["nivel_medio_atual"]) + " cm",
                     help="Média da última leitura de cada ID no recorte; uma contribuição por sensor. Não é a média histórica.")
    colunas[3].metric("Leituras críticas", pt(k["leituras_criticas"], 0),
                     help="Leituras com status_alerta = critico na base da Pessoa 1; não são eventos de enchente distintos.")


def operacional(df, fim, referencia, limite, k):
    st.header("Visão operacional")
    st.write("Acompanhe as últimas leituras disponíveis e os picos de nível da água no recorte.")
    ultimas = ultimas_leituras(df, referencia)
    col1, col2 = st.columns([3, 1])
    col1.subheader("Evolução do nível da água")
    sensor = col2.selectbox("ID na série temporal", ["Todos"] + sorted(df["id_sensor"].unique()), key="sensor_serie")
    exibir_grafico(grafico_temporal(df, sensor), "01_serie_temporal")
    st.caption("Média e máximo diários das leituras selecionadas. Lacunas sem leitura ficam interrompidas. "
               "As linhas de 60, 120 e 180 cm vêm do notebook da Pessoa 1; não são cotas oficiais de transbordamento.")
    st.subheader("Última leitura de cada sensor no recorte")
    st.caption(f"Referência histórica comum: {referencia:%d/%m/%Y %H:%M:%S}. "
               "A região e o tipo abaixo são os da leitura exibida; o cadastro dos IDs varia na massa simulada.")
    ultimas["Recência"] = np.where(ultimas["idade_horas"] <= limite, f"Até {limite} h", f"Mais de {limite} h")
    ultimas["Verificação"] = np.where(ultimas["status_divergente"], "Revisar status × nível", "Sem divergência de faixa")
    tabela = ultimas[["id_sensor", "Região", "Tipo de local", "data_hora", "nivel_agua_cm", "Status da base",
                     "Faixa do nível", "idade_horas", "Recência", "Verificação"]].rename(
        columns={"id_sensor": "Sensor", "data_hora": "Última leitura", "nivel_agua_cm": "Nível (cm)", "idade_horas": "Idade (h)"})
    st.dataframe(tabela, hide_index=True, width="stretch", height=395,
                 column_config={"Última leitura": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm"),
                                "Nível (cm)": st.column_config.NumberColumn(format="%.2f"),
                                "Idade (h)": st.column_config.NumberColumn(format="%.1f")})
    divergentes = int(ultimas["status_divergente"].sum())
    antigas = int((ultimas["idade_horas"] > limite).sum())
    st.info(f"{divergentes} última(s) leitura(s) com divergência de status e {antigas} com mais de {limite} h "
            "na referência histórica. O nível médio atual inclui essas últimas leituras; confira a idade e a verificação antes de interpretar.")


def tatica(df, k):
    st.header("Visão tática")
    st.write("Compare a frequência de leituras críticas e a associação entre chuva e nível da água.")
    esquerda, direita = st.columns(2)
    with esquerda:
        st.subheader("Ranking de regiões")
        exibir_grafico(grafico_ranking(ranking(df, "Região"), "Região"), "02_ranking_regioes")
    with direita:
        st.subheader("Ranking de sensores")
        exibir_grafico(grafico_ranking(ranking(df, "id_sensor"), "id_sensor"), "03_ranking_sensores")
    st.caption("Contagens usam o status original. Compare também a taxa por leitura para considerar tamanhos de base diferentes. "
               "Um ID pode aparecer em várias regiões; sensores regionais não devem ser somados como equipamentos distintos.")
    with st.expander("Ver rankings com denominadores e taxas"):
        st.dataframe(ranking(df, "Região"), hide_index=True, width="stretch")
        st.dataframe(ranking(df, "id_sensor"), hide_index=True, width="stretch")
    st.subheader("Chuva e nível da água")
    c1, c2, c3 = st.columns(3)
    c1.metric("Pearson no recorte", pt(k["correlacao"], 3))
    c2.metric("Pares de leituras", pt(len(df), 0))
    c3.metric("Pearson da Pessoa 2", "0,809", help="Resultado publicado para a base completa de 10.000 leituras. Não muda com os filtros.")
    exibir_grafico(grafico_dispersao(df), "04_chuva_nivel")
    if pd.isna(k["correlacao"]):
        st.info("Correlação indisponível: são necessários pelo menos 3 pares e variação nas duas variáveis.")
    st.caption("Todos os pontos do recorte são exibidos. Correlação contemporânea de Pearson, sem defasagem. "
               "Chuva em mm por leitura, com janela de acumulação não informada. A relação foi introduzida na geração da massa simulada.")
    st.subheader("Comparação entre períodos")
    meses = sorted(df["mes"].unique())
    a, b = st.columns(2)
    mes_a = a.selectbox("Período A", meses, index=meses.index("2025-07") if "2025-07" in meses else 0, key="periodo_a")
    mes_b = b.selectbox("Período B", meses, index=len(meses)-1, key="periodo_b")
    comparacao = pd.DataFrame([resumo_periodo(df, mes_a), resumo_periodo(df, mes_b)], index=["A", "B"])
    st.dataframe(comparacao, width="stretch")
    diferenca = comparacao.loc["B", "Críticas (%)"] - comparacao.loc["A", "Críticas (%)"]
    st.write(f"Variação da proporção crítica, B menos A: **{pt(diferenca)} pontos percentuais**.")
    if mes_a == mes_b:
        st.info("Os dois seletores mostram o mesmo mês. Escolha meses diferentes para comparar períodos.")
    st.caption("Os meses respeitam o período global: se o filtro começa ou termina no meio do mês, a comparação usa somente esse trecho. "
               "As taxas dividem leituras críticas pelo total de leituras de cada período.")


def estrategica(df):
    st.header("Visão estratégica")
    st.write("Examine a evolução mensal e os sinais que orientam a investigação de infraestrutura.")
    mensal = resumo_mensal(df)
    a, b = st.columns(2)
    with a:
        st.subheader("Nível médio mensal")
        fig = px.line(mensal, x="mes", y="Nível médio (cm)", markers=True, color_discrete_sequence=["#167D9A"], labels={"mes": "Mês"})
        fig.update_xaxes(type="category")
        exibir_grafico(estilo(fig), "05_tendencia_nivel")
    with b:
        st.subheader("Frequência crítica mensal")
        fig = px.bar(mensal, x="mes", y="Críticas (%)", color_discrete_sequence=["#B73552"], labels={"mes": "Mês"},
                     hover_data={"Leituras": True, "Críticas": True})
        fig.update_xaxes(type="category")
        exibir_grafico(estilo(fig), "06_tendencia_critica")
    st.caption("Tendências descritivas do histórico selecionado. A base abrange um único ano simulado; não há previsão nem comparação entre anos.")
    st.subheader("Regiões e meses com maior proporção crítica")
    calor = df.groupby(["Região", "mes"], observed=True)["critico"].mean().mul(100).unstack("mes")
    fig = px.imshow(calor, text_auto=".1f", aspect="auto", color_continuous_scale=["#EEF4F7", "#D89DAB", "#AE2745"],
                    labels={"x": "Mês", "y": "Região", "color": "Críticas (%)"}, zmin=0)
    fig.update_xaxes(type="category", side="bottom")
    exibir_grafico(estilo(fig, 300), "07_regioes_meses")
    st.caption("Cada célula é 100 × leituras críticas / leituras da região no mês. Células sem observações ficam sem valor; zero significa observações sem críticos.")
    st.subheader("Apoio à priorização de drenagem")
    tab = ranking(df, "Região")
    st.dataframe(tab.round(2), hide_index=True, width="stretch")
    top = tab.head(2)
    nomes = " e ".join(top["Região"].tolist())
    st.info(f"No recorte, {nomes} lideram a contagem de leituras críticas. Use a taxa, a distribuição mensal e a qualidade dos registros "
            "para selecionar áreas de vistoria. O painel não estima custo, retorno financeiro nem dimensiona obras.")
    st.subheader("Resultados aproveitados da Pessoa 2")
    st.markdown("Referência fixa: relatório estatístico do Filipe, base completa de 2025. "
                "Os testes abaixo não são refeitos quando o usuário altera os filtros.") 
    st.table(pd.DataFrame([
        ["H1 · Galerias Oeste > Sul", "81,90 × 76,36 cm; p = 0,0436", "Investigar galerias do Oeste. A comparação vale para esse par e esse tipo de local."],
        ["H2 · Chuva > 70 mm/leitura", "172,88 × 55,95 cm; p < 0,001", "Reforçar a vigilância nas condições de chuva intensa da simulação."],
        ["H3 · Status × tipo de local", "χ² = 9,0412; p = 0,1713", "Não houve evidência suficiente de dependência ao nível de 5%."],
        ["Chuva × nível", "Pearson = 0,809", "Associação positiva forte, contemporânea e descritiva."],
    ], columns=["Análise", "Resultado publicado", "Uso na decisão"]))
    st.caption("Os testes não estabelecem causalidade nem substituem validação em campo. Os resultados refletem também as regras usadas para gerar os dados sintéticos.")


def recomendacoes(df, k):
    st.header("Recomendações para a gestão pública")
    st.write("Propostas acadêmicas para a cidade Alfa, apoiadas no recorte e na análise estatística da equipe.")
    tab = ranking(df, "Região")
    st.subheader("1. Obras de drenagem e manutenção preventiva")
    for _, row in tab.head(2).iterrows():
        st.markdown(f"**{row['Região']}**: {pt(row['Críticas'], 0)} leituras críticas em {pt(row['Leituras'], 0)} "
                    f"observações ({pt(row['Críticas (%)'])}%). Priorizar vistorias de galerias, obstruções e capacidade de drenagem.")
    st.write("Na base completa, Leste e Sul formam o primeiro conjunto para investigação. A ordem muda se o status for recalculado pelo nível tratado. "
             "Nas galerias do Oeste, a comparação da Pessoa 2 com o Sul reforça uma vistoria específica. "
             "A escolha das obras exige cadastro fixo e georreferenciado dos sensores, cotas de transbordamento, população exposta, "
             "histórico real de danos e avaliação de custo e benefício.")
    st.write("Planejar limpeza e inspeção antes de novembro e reforçar o acompanhamento de novembro a março. "
             "Esse calendário reproduz a sazonalidade da simulação e precisa ser confrontado com séries reais de vários anos.")
    st.subheader("2. Possíveis critérios de acionamento da Defesa Civil")
    st.caption("Proposta de triagem interna. Os valores abaixo são limites didáticos da Pessoa 1; sua adoção real exige calibração por ponto de medição e protocolo da autoridade local.")
    criterios = [
        ["Atenção", "60 ≤ nível < 120 cm", "Intensificar acompanhamento e verificar recência e qualidade da leitura."],
        ["Alerta", "120 ≤ nível < 180 cm", "Notificar a equipe técnica e confrontar o sinal com sensores próximos, chuva e observação de campo."],
        ["Crítico", "Nível ≥ 180 cm OU status crítico na base", "Abrir verificação prioritária da Defesa Civil. Divergência de status exige revisão; não descartar um sinal crítico automaticamente."],
        ["Evidência adicional", "Chuva > 70 mm por leitura", "Usar como condição associada nesta base, sem tratá-la como chuva horária/diária ou gatilho oficial isolado."],
        ["Falha ou dado antigo", "Leitura sem atualização ou incompatível", "Acionar manutenção e confirmação por outra fonte; ausência de dados não demonstra normalidade."],
    ]
    st.table(pd.DataFrame(criterios, columns=["Situação", "Condição proposta", "Encaminhamento"]))
    st.subheader("3. Proposta de alertas automáticos à população")
    st.markdown("1. Validar qualidade, recência, localização e gravidade do sinal. Corroborar com outras fontes quando disponíveis.\n"
                "2. Criar um evento com identificador, região afetada, horário, validade, evidências e responsável. Evitar mensagens duplicadas para o mesmo evento.\n"
                "3. Encaminhar o evento à Defesa Civil para definir conteúdo, gravidade e momento do alerta público, conforme o protocolo adotado.\n"
                "4. Integrar a divulgação oficial com canais adequados, como Cell Broadcast e SMS, usando a área de risco e instruções aprovadas.\n"
                "5. Registrar envio, atualização e encerramento. Falta de telemetria deve gerar revisão, sem encerrar o risco automaticamente.")
    st.markdown(f"O conteúdo e o momento de envio dos alertas públicos são definidos pelos órgãos de Defesa Civil. "
                f"O Cell Broadcast complementa outros canais. [Referência: Anatel]({ANATEL_URL}).")
    st.caption("O protótipo apresenta a proposta de integração. Não possui conexão com sensores ao vivo, Defesa Civil ou serviços de mensagens.")
    st.subheader("Evidência usada neste recorte")
    st.write(f"{pt(k['leituras'], 0)} leituras, {pt(k['leituras_criticas'], 0)} classificadas como críticas na fonte e "
             f"{pt(k['divergencias'], 0)} divergências entre status e nível tratado. "
             "A prioridade apresentada orienta investigação, sem comprovar diferença de risco entre regiões.")


def dados_criterios(base, df, fim, referencia, limite, k):
    st.header("Dados e critérios")
    st.subheader("Colunas confirmadas na fonte")
    definicoes = ["Identificador único da leitura", "ID do sensor (10 IDs na fonte)", "Rio, córrego ou galeria pluvial",
                  "Norte, Sul, Leste, Oeste ou Centro", "Data e hora sem fuso informado", "Nível tratado em centímetros",
                  "Chuva em mm por leitura; janela de acumulação não informada", "Umidade do solo em porcentagem",
                  "Temperatura em graus Celsius", "Classificação original anterior ao tratamento de alguns níveis"]
    st.dataframe(pd.DataFrame({"Coluna original": COLUNAS, "Significado": definicoes}), hide_index=True, width="stretch", height=395)
    st.subheader("Regras dos indicadores")
    regras = [
        ["Sensores ativos", "Número de id_sensor distintos com leitura no período, região e tipo selecionados. A fonte não contém status ativo/inativo."],
        ["Nível médio atual", "Média simples da última leitura de cada ID no recorte. Inclui leituras antigas e imputadas pela Pessoa 1. Ver data e recência na visão operacional."],
        ["Ocorrência crítica", "Uma linha com status_alerta = critico. Não equivale a uma enchente independente. Rankings preservam a classificação original."],
        ["Tempo em estado crítico", f"100 × horas modeladas críticas / horas modeladas totais. Status mantido até a próxima leitura do ID, com teto de {limite} h por intervalo e corte no fim do período."],
        ["Bordas e lacunas", "Somente intervalos iniciados por leituras do recorte. A última leitura do ID na base inteira tem peso zero. Nenhuma lacuna além do teto é preenchida. Denominador em sensor-horas."],
        ["Atribuição espacial do tempo", "O intervalo pertence à região/tipo da sua leitura inicial. Próximas leituras são obtidas antes dos filtros, mesmo se mudarem de região. É uma convenção analítica para IDs de cadastro variável."],
        ["Percentual de leituras críticas", "100 × número de leituras críticas / total de leituras. É apresentado separadamente da estimativa temporal."],
        ["Correlação", "Pearson entre chuva e nível na mesma leitura; ao menos 3 pares e variabilidade em ambas as variáveis. Sem causalidade ou defasagem estimada."],
        ["Linhas de referência", "Normal < 60; atenção de 60 a < 120; alerta de 120 a < 180; crítico ≥ 180 cm. Limites do notebook da Pessoa 1, não oficiais."],
    ]
    st.table(pd.DataFrame(regras, columns=["Indicador", "Regra"]))
    a, b, c = st.columns(3)
    a.metric("Horas modeladas", pt(k["horas_modeladas"]))
    b.metric("Horas críticas modeladas", pt(k["horas_criticas"]))
    c.metric("Leituras críticas (%)", pt(k["pct_leituras_criticas"]) + "%")
    st.caption("Os intervalos são irregulares. A estimativa temporal depende da hipótese de manutenção do status e do teto escolhido; não mede o tempo real de enchente.")
    st.subheader("Qualidade e rastreabilidade")
    contagem = int(base["status_divergente"].sum())
    st.warning(f"A fonte completa contém {contagem} status divergentes da faixa do nível tratado. "
               "O notebook preenche valores por mediana e trata níveis inválidos, mas não recalcula status_alerta ao final. "
               "O painel mantém a fonte intacta e acrescenta status_por_nivel e status_divergente.")
    original = int(df["critico"].sum())
    recalculado = int(df["status_por_nivel"].eq("critico").sum())
    st.write(f"Neste recorte: **{original} críticos pelo status original** e **{recalculado} pelo nível tratado**. "
             "Na base completa, Leste passa de 219 para 210 e Sul permanece em 212. Considere as duas regiões na investigação inicial.")
    mapa = base.groupby("id_sensor", observed=True)[["regiao", "tipo_local"]].nunique().rename(
        columns={"regiao": "Regiões distintas", "tipo_local": "Tipos distintos"})
    with st.expander("Conferir IDs e divergências de classificação"):
        st.dataframe(mapa, width="stretch")
        st.dataframe(df.loc[df["status_divergente"], ["id_leitura", "id_sensor", "data_hora", "Região",
                    "nivel_agua_cm", "Status da base", "Faixa do nível"]], hide_index=True, width="stretch")
    st.write("Os 10 IDs aparecem nas cinco regiões e nos três tipos de local da massa recebida. "
             "Não há coordenadas, cadastro fixo de instalação, cota de transbordamento, janela de acumulação da chuva ou marcação das imputações. "
             "Não é possível inferir localização física estável, sensores online, precipitação diária acumulada ou eventos reais de enchente.")
    st.markdown("**Pessoa 2:** relatório estatístico elaborado pelo Filipe. "
                "Foram aproveitados os resultados publicados de correlação, sazonalidade e H1/H2/H3. "
                "As contagens e os KPIs do painel são calculados diretamente sobre a planilha da Pessoa 1.")
    saida = df[COLUNAS + ["status_por_nivel", "status_divergente"]].copy()
    saida["horas_modeladas"] = horas_modeladas(df, fim, limite)
    st.download_button("Baixar dados deste recorte (CSV)", saida.to_csv(index=False).encode("utf-8-sig"),
                       file_name="leituras_filtradas_dashboard.csv", mime="text/csv", key="download_recorte")


def main(dados_preparados=None):
    """Ponto de integração: main(df) usa o DataFrame já preparado pela equipe."""
    st.set_page_config(page_title="Enchentes | Guardiões da Paulista", page_icon="🌊", layout="wide")
    estilo_pagina()
    try:
        if dados_preparados is not None:
            base = preparar_base(dados_preparados)
        else:
            caminho = Path(os.environ.get("PBL_DADOS", str(BASE_PADRAO))).expanduser()
            # A assinatura de modificação invalida o cache se a planilha for substituída.
            base = st.cache_data(show_spinner=False)(lambda p, m: carregar_base(p))(str(caminho), caminho.stat().st_mtime_ns)
    except (FileNotFoundError, ValueError, TypeError, OSError, ImportError) as erro:
        st.error(f"Não foi possível carregar a base: {erro}")
        st.info("Coloque a planilha original em data/massa_dados_sensores_enchente_limpa.xlsx e confira as dependências do README.")
        st.stop()
    menor, maior = base["data_hora"].min().date(), base["data_hora"].max().date()
    with st.sidebar:
        st.markdown("### Guardiões da Paulista")
        st.caption("FIAP · Fase 5 · Pessoa 3")
        pagina = st.radio("Visão de gestão", PAGINAS, key="pagina")
        st.divider()
        st.markdown("### Filtros do dashboard")
        regioes = st.multiselect("Regiões", sorted(base["regiao"].unique()), default=sorted(base["regiao"].unique()),
                                format_func=lambda x: NOMES[x], key="regioes")
        tipos = st.multiselect("Tipos de local", sorted(base["tipo_local"].unique()), default=sorted(base["tipo_local"].unique()),
                              format_func=lambda x: NOMES[x], key="tipos")
        inicio = st.date_input("Data inicial", value=menor, min_value=menor, max_value=maior, format="DD/MM/YYYY", key="inicio")
        fim = st.date_input("Data final", value=maior, min_value=menor, max_value=maior, format="DD/MM/YYYY", key="fim")
        with st.expander("Hipótese temporal"):
            limite = st.selectbox("Teto de horas por intervalo", [6, 12, 24, 48], index=2, key="limite_horas")
            st.caption("Hipótese ajustável para o tempo estimado e para sinalizar leituras antigas. Não representa a frequência real dos sensores.")
        if st.button("Restaurar filtros", key="reset"):
            for chave in ["regioes", "tipos", "inicio", "fim", "limite_horas", "sensor_serie", "periodo_a", "periodo_b"]:
                st.session_state.pop(chave, None)
            st.rerun()
        st.caption("Fonte: planilha tratada da Pessoa 1. As telas preservam o status original para manter rastreabilidade com a análise da equipe.")
    st.markdown('<div class="cabecalho"><div class="equipe">GUARDIÕES DA PAULISTA · PBL FIAP · FASE 5</div>'
                '<h1>Sistema Inteligente de Detecção de Enchentes</h1>'
                '<p>Monitoramento e análise para a gestão pública da cidade Alfa</p></div>', unsafe_allow_html=True)
    st.caption("BASE SIMULADA · HISTÓRICO DE 2025 · Atual = última leitura disponível no recorte. Sem telemetria ao vivo.")
    if inicio > fim:
        st.warning("A data inicial deve ser anterior ou igual à data final.")
        st.stop()
    df = filtrar_base(base, regioes, tipos, inicio, fim)
    if df.empty:
        st.info("Nenhuma leitura para os filtros selecionados. Selecione uma região, um tipo de local e um período com dados.")
        st.stop()
    # Referência comum ao recorte temporal, antes de filtrar região/tipo.
    referencia = base.loc[base["data_hora"] < pd.Timestamp(fim) + pd.Timedelta(days=1), "data_hora"].max()
    k = indicadores(df, fim, referencia, limite)
    st.caption(f"Período: {inicio:%d/%m/%Y} a {fim:%d/%m/%Y} · {pt(len(df), 0)} leituras · "
               f"{len(regioes)} região(ões) · {len(tipos)} tipo(s) de local")
    cards(k)
    st.caption(f"Estimativas: tempo crítico sobre {pt(k['horas_modeladas'])} sensor-horas, com teto de {limite} h por intervalo. "
               "Nível atual: média das últimas leituras de cada ID, não simultâneas.")
    if k["divergencias"]:
        st.caption(f"Qualidade no recorte: {pt(k['divergencias'], 0)} status divergentes da faixa do nível tratado. Consulte Dados e critérios.")
    st.divider()
    if pagina == "Operacional": operacional(df, fim, referencia, limite, k)
    elif pagina == "Tática": tatica(df, k)
    elif pagina == "Estratégica": estrategica(df)
    elif pagina == "Recomendações": recomendacoes(df, k)
    else: dados_criterios(base, df, fim, referencia, limite, k)
    st.divider()
    st.caption("Guardiões da Paulista · Pessoa 3 · Visualização de Dados e Dashboard · "
               "Fonte da base: Giovanna. Referência estatística: relatório do Filipe. Limites e métodos descritos em Dados e critérios.")


if __name__ == "__main__":
    main()
