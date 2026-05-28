import streamlit as st
import pandas as pd
from datetime import datetime

# CONFIGURAÇÃO DA PÁGINA
st.set_page_config(
    page_title="Controle de CNDs",
    layout="wide"
)

# TÍTULO
st.title("📋 Controle de CNDs")

# UPLOAD DO ARQUIVO
arquivo = st.file_uploader(
    "Selecione a planilha de CNDs",
    type=["xlsx"]
)

# SE EXISTIR ARQUIVO
if arquivo:

    # LEITURA DO EXCEL
    df = pd.read_excel(arquivo)

    # REMOVE COLUNAS UNNAMED
    df = df.loc[:, ~df.columns.str.contains("^Unnamed")]

    # CONVERTE DATAS
    df["Vencimento"] = pd.to_datetime(df["Vencimento"])
    df["Emissão"] = pd.to_datetime(df["Emissão"])

    # DATA DE HOJE
    hoje = datetime.today()

    # DIFERENÇA DE DIAS
    dias = (df["Vencimento"] - hoje).dt.days

    # FUNÇÃO STATUS
    def status(d):

        if d < 0:
            return "Vencida"

        elif d <= 30:
            return "Alerta"

        else:
            return "Regular"

    # CRIA COLUNA STATUS
    df["Status"] = dias.apply(status)

    # FILTRO EMPRESA
    empresa = st.selectbox(
        "Filtrar Empresa",
        ["Todas"] + list(df["Razão Social"].unique())
    )

    # APLICA FILTRO
    if empresa != "Todas":
        df = df[df["Razão Social"] == empresa]

    # SUBTÍTULO
    st.subheader("📄 Controle de Certidões")

    # FUNÇÃO DE CORES
    def color_status(val):

        if val == "Vencida":
            return "background-color: #ff4b4b; color: white"

        elif val == "Alerta":
            return "background-color: #ffa500; color: white"

        elif val == "Regular":
            return "background-color: #28a745; color: white"

        return ""

    # TABELA
    st.dataframe(
        df.style.map(
            color_status,
            subset=["Status"]
        ),
        use_container_width=True
    )

    # DASHBOARD
    total = len(df)
    vencidas = len(df[df["Status"] == "Vencida"])
    alerta = len(df[df["Status"] == "Alerta"])
    regular = len(df[df["Status"] == "Regular"])

    # COLUNAS
    col1, col2, col3, col4 = st.columns(4)

    # CARDS
    col1.metric("Total", total)
    col2.metric("❌ Vencidas", vencidas)
    col3.metric("⚠️ Alerta", alerta)
    col4.metric("✅ Regulares", regular)