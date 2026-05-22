import pandas as pd
import streamlit as st
import plotly.express as px

from openpyxl import Workbook
from openpyxl.styles import Font

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Asistencia Estudiantil",
    page_icon="📊",
    layout="wide"
)

# ─────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────
st.markdown("""
<style>

/* FONDO GENERAL */
.main {
    background: linear-gradient(
        180deg,
        #eef4ff 0%,
        #f7f9fc 100%
    );
}

.block-container {
    padding-top: 2rem;
}

/* TITULOS */
h1, h2 {
    color: #163a63 !important;
    font-weight: 800;
}

/* TEXTO GENERAL */
p, label, span, div {
    color: #111827;
}

/* MÉTRICAS */
.stMetric {
    background: white;
    padding: 18px;
    border-radius: 18px;
    border: 1px solid #e5e7eb;
    box-shadow: 0 4px 14px rgba(0,0,0,0.06);
}

/* SIDEBAR */
[data-testid="stSidebar"] {
    background-color: #163a63;
}

/* TEXTOS SIDEBAR */
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3,
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] p {
    color: white !important;
}

/* INPUTS */
[data-testid="stSidebar"] input,
[data-testid="stSidebar"] textarea {
    color: black !important;
    background-color: white !important;
}

/* SELECT */
[data-testid="stSidebar"] .stSelectbox div[data-baseweb="select"] > div {
    color: black !important;
    background-color: white !important;
}

/* NUMBER INPUT */
[data-testid="stSidebar"] .stNumberInput div {
    color: black !important;
}

/* TIME INPUT */
[data-testid="stSidebar"] .stTimeInput input {
    color: black !important;
}

/* FILE UPLOADER */
[data-testid="stFileUploaderDropzone"] {
    background-color: white !important;
    border: 2px dashed #2563eb !important;
    border-radius: 14px !important;
}

[data-testid="stFileUploaderDropzone"] * {
    color: black !important;
}

/* ICONO UPLOAD */
[data-testid="stFileUploaderDropzone"] svg {
    fill: #2563eb !important;
}

/* TEXTO PEQUEÑO UPLOAD */
[data-testid="stFileUploader"] small {
    color: black !important;
}

/* DATAFRAME */
[data-testid="stDataFrame"] {
    background-color: white;
    color: black;
}

/* TABLAS */
table {
    color: black !important;
}

/* BOTONES */
.stButton > button {
    width: 100%;
    border-radius: 12px;
    height: 50px;
    font-size: 16px;
    font-weight: bold;
    background-color: #163a63;
    color: white;
    border: none;
}

/* BOTÓN DESCARGA */
.stDownloadButton > button {
    width: 100%;
    border-radius: 12px;
    height: 50px;
    font-size: 16px;
    font-weight: bold;
    background-color: #2563eb;
    color: white;
    border: none;
}

/* BANNER */
.banner-asistencia {
    padding: 20px;
    border-radius: 18px;
    background: linear-gradient(
        90deg,
        #163a63,
        #2563eb
    );
    margin-bottom: 25px;
}

.banner-asistencia h3 {
    color: white !important;
    margin: 0;
    font-size: 30px;
    font-weight: 800;
}

.banner-asistencia p {
    color: white !important;
    margin-top: 10px;
    font-size: 16px;
}

</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
st.title("📊 Sistema de Asistencia Estudiantil")

st.caption("Control de asistencia y tardanzas")

# ─────────────────────────────────────────────
# BANNER
# ─────────────────────────────────────────────
st.markdown("""
<div class="banner-asistencia">

<h3>
📚 Plataforma Inteligente de Asistencia
</h3>

<p>
Visualización, control y exportación de asistencia estudiantil.
</p>

</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────
st.sidebar.header("⚙ Configuración")

hora_entrada = st.sidebar.time_input(
    "Hora de entrada",
    value=pd.to_datetime("07:00").time()
)

minutos_tolerancia = st.sidebar.number_input(
    "Minutos de tolerancia",
    min_value=0,
    max_value=60,
    value=10
)

archivo = st.sidebar.file_uploader(
    "📁 Subir Excel",
    type=["xlsx"]
)

# ─────────────────────────────────────────────
# FUNCIÓN
# ─────────────────────────────────────────────
def clasificar_estado(minutos_total, limite):

    if minutos_total <= limite:
        return "A tiempo"

    return "Tarde"

# ─────────────────────────────────────────────
# PROCESAMIENTO
# ─────────────────────────────────────────────
if archivo:

    df = pd.read_excel(archivo, header=7)

    df["Fecha"] = pd.to_datetime(df["Fecha"])

    df["Time"] = (
        df["Time"]
        .astype(str)
        .str.strip()
    )

    df = df.sort_values([
        "Nombre",
        "Apellido",
        "Fecha",
        "Time"
    ])

    asistencia = (
        df.groupby([
            "Nombre",
            "Apellido",
            "Fecha"
        ])
        .first()
        .reset_index()
    )

    asistencia["hora"] = (
        asistencia["Time"]
        .str[:2]
        .astype(int)
    )

    asistencia["minuto"] = (
        asistencia["Time"]
        .str[3:5]
        .astype(int)
    )

    asistencia["minutos_total"] = (
        asistencia["hora"] * 60
        + asistencia["minuto"]
    )

    limite = (
        hora_entrada.hour * 60
        + hora_entrada.minute
        + minutos_tolerancia
    )

    asistencia["Estado"] = (
        asistencia["minutos_total"]
        .apply(lambda x: clasificar_estado(x, limite))
    )

    asistencia["Estudiante"] = (
        asistencia["Nombre"].astype(str)
        + " "
        + asistencia["Apellido"].astype(str)
    )

    # ─────────────────────────────────────────
    # MÉTRICAS
    # ─────────────────────────────────────────
    total = asistencia["Estudiante"].nunique()

    tarde = len(
        asistencia[
            asistencia["Estado"] == "Tarde"
        ]
    )

    tiempo = len(
        asistencia[
            asistencia["Estado"] == "A tiempo"
        ]
    )

    porcentaje_tarde = (
        (tarde / total) * 100
        if total > 0 else 0
    )

    col1, col2, col3, col4 = st.columns(4)

    col1.metric("👨‍🎓 Estudiantes", total)
    col2.metric("✅ A tiempo", tiempo)
    col3.metric("⏰ Tardanzas", tarde)
    col4.metric("📈 % Tarde", f"{porcentaje_tarde:.1f}%")

    st.divider()

    # ─────────────────────────────────────────
    # GRÁFICA
    # ─────────────────────────────────────────
    resumen = (
        asistencia["Estado"]
        .value_counts()
        .reset_index()
    )

    resumen.columns = [
        "Estado",
        "Cantidad"
    ]

    fig = px.pie(
        resumen,
        values="Cantidad",
        names="Estado",
        hole=0.5,
        title="Distribución de asistencia"
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    st.divider()

    # ─────────────────────────────────────────
    # FILTROS
    # ─────────────────────────────────────────
    colf1, colf2 = st.columns([1, 2])

    with colf1:

        filtro = st.selectbox(
            "🔎 Filtrar registros",
            [
                "Todos",
                "A tiempo",
                "Tarde"
            ]
        )

    with colf2:

        busqueda = st.text_input(
            "🔍 Buscar estudiante"
        )

    vista = asistencia.copy()

    if filtro != "Todos":

        vista = vista[
            vista["Estado"] == filtro
        ]

    if busqueda:

        vista = vista[
            vista["Estudiante"]
            .str.contains(
                busqueda,
                case=False,
                na=False
            )
        ]

    # ─────────────────────────────────────────
    # TABLA
    # ─────────────────────────────────────────
    mostrar = vista[[
        "Estudiante",
        "Fecha",
        "Time",
        "Estado"
    ]]

    mostrar = mostrar.rename(columns={
        "Time": "Hora"
    })

    st.subheader("📋 Vista previa")

    st.dataframe(
        mostrar,
        use_container_width=True,
        height=500
    )

    st.divider()

    # ─────────────────────────────────────────
    # EXPORTAR
    # ─────────────────────────────────────────
    if st.button("📥 Generar Excel"):

        salida = "reporte_asistencia.xlsx"

        wb = Workbook()
        ws = wb.active

        ws.title = "Asistencia"

        headers = [
            "Estudiante",
            "Fecha",
            "Hora",
            "Estado"
        ]

        for ci, h in enumerate(headers, 1):

            c = ws.cell(
                row=1,
                column=ci,
                value=h
            )

            c.font = Font(bold=True)

        for ri, row in enumerate(
            mostrar.itertuples(index=False),
            2
        ):

            ws.cell(ri, 1, row.Estudiante)
            ws.cell(ri, 2, str(row.Fecha.date()))
            ws.cell(ri, 3, row.Hora)
            ws.cell(ri, 4, row.Estado)

        wb.save(salida)

        with open(salida, "rb") as f:

            st.download_button(
                label="⬇ Descargar reporte",
                data=f,
                file_name=salida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

else:

    st.info(
        "👈 Configura la hora y sube un archivo Excel para comenzar"
    )