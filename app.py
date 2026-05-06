# =========================
# PROGRAMA: Análisis de Cartera - EDEQ
# =========================

import streamlit as st
import pandas as pd
import io
import plotly.express as px
import plotly.io as pio

# =========================
# CONFIGURACIÓN
# =========================
st.set_page_config(page_title="Análisis de Cartera - EDEQ", layout="wide")

# =========================
# HEADER
# =========================
col_logo, col_title = st.columns([1, 4])
with col_logo:
    st.image("logoEDEQ.png", width=180)

with col_title:
    st.title("📊 Análisis de Cartera - EDEQ")
    st.markdown("Bienvenido al Sistema Interactivo de Análisis de cartera.")
    st.caption("Autor del programa: **Jenny Alejandra Flórez**")

# =========================
# FILE UPLOADER
# =========================
archivo = st.file_uploader("📂 Seleccione el archivo Excel", type=["xlsx"])

# =========================
# CACHE
# =========================
@st.cache_data
def cargar_datos(archivo):
    df = pd.read_excel(archivo, skiprows=5, header=0)
    df.columns = df.columns.str.strip()

    reemplazos_servicio = {
        '1': 'Residencial', '2': 'Comercial', '3': 'Industrial', '4': 'Oficial',
        '5': 'Alumbrado Público', '6': 'Especial', '7': 'Provisional',
        '10': 'Área Común', '11': 'Autoconsumo'
    }
    df['CLASE_SERVICIO'] = df['CLASE_SERVICIO'].astype(str).str.strip().replace(reemplazos_servicio)

    reemplazos_edad = {
        '0': 'Corriente', '1': '1 a 30 Días', '2': '31 a 60 Días', '3': '61 a 90 Días',
        '4': '91 a 120 Días', '5': '121 a 150 Días', '6': '151 a 180 Días'
    }
    df['EDAD'] = df['EDAD'].astype(str).str.strip().replace(reemplazos_edad)
    df['EDAD'] = df['EDAD'].apply(lambda x: '> a 180 Días' if x not in reemplazos_edad.values() else x)

    reemplazos_codigo = {'601': 'Energía', '603': 'Somos', '609': 'Terceros'}
    df['CODIGO_DEL_SERVICIO'] = df['CODIGO_DEL_SERVICIO'].astype(str).str.strip().replace(reemplazos_codigo)

    return df

def formato_pesos(valor):
    return f"${valor:,.0f}".replace(",", ".")

# =========================
# APP
# =========================
if archivo:
    df = cargar_datos(archivo)

    tab1, tab2 = st.tabs(["📋 Análisis Principal", "📈 Informes"])

    # =========================
    # TAB 1
    # =========================
    with tab1:
        st.sidebar.header("🔍 Filtros")

        municipio = st.sidebar.multiselect("Municipio", sorted(df["DESCRIPCION_MUNICIPIO"].dropna().unique()))
        ciclo = st.sidebar.multiselect("Ciclo", sorted(df["CICLO"].dropna().unique()))
        clase_servicio = st.sidebar.multiselect("Clase Servicio", sorted(df["CLASE_SERVICIO"].dropna().unique()))
        edad = st.sidebar.multiselect("Edad", sorted(df["EDAD"].dropna().unique()))
        servicio = st.sidebar.multiselect("Servicio", sorted(df["CODIGO_DEL_SERVICIO"].dropna().unique()))
        niu = st.sidebar.selectbox("NIU (opcional)", [""] + sorted(df["NIU"].dropna().astype(str).unique()))

        aplicar = st.sidebar.button("✅ Aplicar filtros")

        if aplicar:
            df_filtrado = df.copy()

            if municipio: df_filtrado = df_filtrado[df_filtrado["DESCRIPCION_MUNICIPIO"].isin(municipio)]
            if ciclo: df_filtrado = df_filtrado[df_filtrado["CICLO"].isin(ciclo)]
            if clase_servicio: df_filtrado = df_filtrado[df_filtrado["CLASE_SERVICIO"].isin(clase_servicio)]
            if edad: df_filtrado = df_filtrado[df_filtrado["EDAD"].isin(edad)]
            if servicio: df_filtrado = df_filtrado[df_filtrado["CODIGO_DEL_SERVICIO"].isin(servicio)]
            if niu: df_filtrado = df_filtrado[df_filtrado["NIU"].astype(str) == niu]

            agrupado = df_filtrado.groupby(['NIU']).agg({
                'SALDO_CARTERA': 'sum',
                'NOMBRE': 'first',
                'DIRECCION': 'first',
                'DESCRIPCION_MUNICIPIO': 'first',
                'CICLO': 'first',
                'EDAD': 'first',
                'CODIGO_DEL_SERVICIO': 'first'
            }).reset_index()

            agrupado['SALDO_CARTERA'] = agrupado['SALDO_CARTERA'].apply(formato_pesos)

            st.subheader("📈 Resultados")
            st.write(agrupado)

            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                agrupado.to_excel(writer, index=False)

            st.download_button(
                "📥 Descargar Excel",
                data=buffer.getvalue(),
                file_name="analisis_cartera.xlsx"
            )

    # =========================
    # TAB 2
    # =========================
    with tab2:
        st.header("📊 Informes de Cartera")

        filtro_servicio = st.selectbox("Seleccione Servicio", sorted(df["CODIGO_DEL_SERVICIO"].unique()))
        df_filtrado_servicio = df[df["CODIGO_DEL_SERVICIO"] == filtro_servicio]

        saldo_total = df_filtrado_servicio["SALDO_CARTERA"].sum()
        clientes_unicos = df_filtrado_servicio["NIU"].nunique()
        promedio = saldo_total / clientes_unicos if clientes_unicos > 0 else 0

        st.write(f"**Saldo Total:** {formato_pesos(saldo_total)}")
        st.write(f"**Clientes:** {clientes_unicos}")
        st.write(f"**Promedio:** {formato_pesos(promedio)}")

        # GRÁFICO
        cartera_por_edad = df_filtrado_servicio.groupby('EDAD').agg({'SALDO_CARTERA': 'sum'}).reset_index()

        fig = px.bar(
            cartera_por_edad,
            x='EDAD',
            y='SALDO_CARTERA',
            title="Cartera por Edad"
        )

        st.plotly_chart(fig)

        # =========================
        # EXPORTACIÓN SEGURA (SIN KALEIDO)
        # =========================
        try:
            pdf_bytes = pio.to_image(fig, format="pdf")

            st.download_button(
                "📥 Descargar PDF",
                data=pdf_bytes,
                file_name="grafico.pdf",
                mime="application/pdf"
            )

        except Exception:
            st.warning("⚠️ Exportación a PDF no disponible en este entorno (kaleido deshabilitado)")


