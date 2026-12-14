from datetime import date, timedelta
from io import BytesIO
import os
import gspread
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from gspread.exceptions import WorksheetNotFound
from streamlit.errors import StreamlitSecretNotFoundError

# ---------------------------------------------------------------------------
# CONFIGURACIÓN DE PÁGINA Y TEMA CLARO EJECUTIVO (FONDO BLANCO)
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Cronograma Plan de Supervisión 2027",
    page_icon="📅",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .stApp {
            background-color: #ffffff;
            color: #0f172a;
        }
        [data-testid="stSidebar"], [data-testid="collapsedControl"] {
            display: none !important;
        }
        .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2.2rem;
            max-width: 1480px;
        }
        .hero-header {
            background: linear-gradient(120deg, #f8fafc 0%, #eff6ff 60%, #e0e7ff 100%);
            border: 1px solid #dbeafe;
            border-left: 6px solid #1d4ed8;
            border-radius: 16px;
            padding: 20px 26px;
            margin-bottom: 18px;
            box-shadow: 0 6px 20px rgba(15, 23, 42, 0.05);
        }
        .hero-pill {
            display: inline-block;
            background-color: #dbeafe;
            color: #1e40af;
            font-size: 0.74rem;
            font-weight: 700;
            letter-spacing: 0.05em;
            padding: 4px 12px;
            border-radius: 999px;
            margin-bottom: 8px;
        }
        .hero-pill-admin {
            background-color: #dcfce7;
            color: #166534;
        }
        .hero-pill-visor {
            background-color: #f1f5f9;
            color: #334155;
        }
        .hero-title {
            font-size: 1.7rem;
            font-weight: 800;
            color: #0f172a;
            margin: 0 0 6px 0;
            line-height: 1.2;
        }
        .hero-subtitle {
            font-size: 0.95rem;
            color: #475569;
            margin: 0;
        }
        .kpi-box {
            background-color: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 14px;
            padding: 16px 18px;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
            border-top: 4px solid var(--accent, #1d4ed8);
            height: 100%;
        }
        .kpi-title {
            font-size: 0.76rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: #64748b;
            margin-bottom: 6px;
        }
        .kpi-number {
            font-size: 1.8rem;
            font-weight: 800;
            color: #0f172a;
            line-height: 1.1;
        }
        .kpi-sub {
            font-size: 0.81rem;
            color: #475569;
            margin-top: 6px;
        }
        .control-panel {
            background-color: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 14px;
            padding: 14px 20px 6px 20px;
            margin-top: 16px;
        }
        .control-panel-title {
            font-size: 0.92rem;
            font-weight: 700;
            color: #1e293b;
            margin-bottom: 6px;
        }
        .holiday-card {
            background-color: #fff1f2;
            border: 1px solid #fecdd3;
            border-left: 4px solid #e11d48;
            border-radius: 10px;
            padding: 10px 14px;
            margin-bottom: 10px;
            color: #881337;
            font-size: 0.88rem;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 10px;
            border-bottom: 2px solid #e2e8f0;
            padding-bottom: 4px;
        }
        .stTabs [data-baseweb="tab"] {
            background-color: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            padding: 9px 18px;
            color: #334155;
            font-weight: 600;
        }
        .stTabs [aria-selected="true"] {
            background-color: #1d4ed8 !important;
            border-color: #1d4ed8 !important;
            color: #ffffff !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

DEFAULT_EXCEL_PATH = "v3_cronograma-aprobacion-plan-supervision-2026-2027.xlsx"
GOOGLE_SHEET_ID = "1hIXlonmUm0xOGBUY7M-lLGH9SuS9WshBwFU4TfM2pKc"
GOOGLE_WORKSHEET_NAME = "Avances_Gantt"
GOOGLE_SHEET_HEADERS = ["Codigo", "Avance", "Estado"]

MESES_ES = {
    1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic",
}

DEFAULT_ACTIVIDADES = pd.DataFrame(
    [
        ("ACT-01", "1. Revisión general", "Revisión integral de los términos y definiciones", "2026-12-10", "2026-12-11", 2, 2, "Equipo de Supervisión de la DE", 0, "En Proceso"),
        ("ACT-02", "2. Revisión del marco normativo", "Revisión integral del marco normativo", "2026-12-10", "2026-12-11", 2, 2, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-03", "3. Revisión del diagnóstico", "Revisión de alcances, diagnósticos y marco estratégico", "2026-12-14", "2026-12-17", 4, 4, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-04", "4. Revisión de la programación de supervisión", "Revisión de metodología de intervención, actividades en Unidades Territoriales, seguimiento de incidencias, criterios estratégicos y herramientas de recojo", "2026-12-18", "2026-12-23", 6, 4, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-05", "5. Revisión de la programación - T1", "Revisión de actividades de seguimiento y evaluación, informe y recursos", "2026-12-24", "2026-12-24", 1, 1, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-06", "6. Revisión de la programación - T2", "Herramientas de recojo de información", "2026-12-28", "2027-01-07", 11, 8, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-07", "7. Revisión por el Coordinador Técnico", "Revisión del proyecto del plan de supervisión por el Coordinador Técnico", "2027-01-08", "2027-01-11", 4, 2, "Coordinador Técnico", 0, "Pendiente"),
        ("ACT-08", "8. Socialización Unidades de Línea y asesores DE", "Recepción y consolidación de aportes y observaciones de unidades de línea y asesores de la DE", "2027-01-12", "2027-01-13", 2, 2, "CT/Dirección Ejecutiva", 0, "Pendiente"),
        ("ACT-09", "9. Evaluación de los aportes", "Evaluación y consolidación de aportes", "2027-01-14", "2027-01-21", 8, 6, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-10", "10. Elaboración del informe", "Elaboración del Informe para la aprobación del plan de supervisión", "2027-01-22", "2027-01-25", 4, 2, "Equipo de Supervisión de la DE", 0, "Pendiente"),
        ("ACT-11", "11. Aprobación", "Aprobación del Plan de Supervisión", "2027-01-29", "2027-01-29", 1, 1, "Dirección Ejecutiva", 0, "Pendiente"),
    ],
    columns=[
        "Codigo", "Fase", "Actividad", "Inicio", "Fin",
        "Dias_Cal", "Dias_Habiles", "Area", "Avance", "Estado"
    ],
)

DEFAULT_FERIADOS = pd.DataFrame(
    [
        ("2026-12-08", "Martes", "Inmaculada Concepción", "Diciembre 2026"),
        ("2026-12-09", "Miércoles", "Batalla de Ayacucho", "Diciembre 2026"),
        ("2026-12-25", "Viernes", "Navidad", "Diciembre 2026"),
        ("2027-01-01", "Viernes", "Año Nuevo (fin de semana largo hasta dom. 03/01)", "Enero 2027"),
    ],
    columns=["Fecha", "Dia", "Feriado", "Periodo"],
)


def fecha_es(d: date) -> str:
    return f"{d.day:02d} {MESES_ES[d.month]}"


def obtener_clave_admin() -> str:
    try:
        return str(st.secrets["ADMIN_TOKEN"])
    except Exception:
        return os.environ.get("ADMIN_TOKEN", "")


def es_modo_admin() -> bool:
    if st.session_state.get("admin_autenticado", False):
        return True
    params = st.query_params
    modo = str(params.get("modo", "")).lower()
    clave = str(params.get("clave", ""))
    if modo == "admin" and clave and clave == obtener_clave_admin():
        st.session_state["admin_autenticado"] = True
        return True
    return False


def google_sheets_configurada() -> bool:
    try:
        return "gcp_service_account" in st.secrets
    except StreamlitSecretNotFoundError:
        return False


@st.cache_resource
def obtener_hoja_avances() -> gspread.Worksheet:
    if not google_sheets_configurada():
        raise RuntimeError(
            "Google Sheets no está configurado. Agrega la cuenta de servicio "
            "en los secretos de Streamlit Cloud."
        )

    client = gspread.service_account_from_dict(
        dict(st.secrets["gcp_service_account"])
    )
    spreadsheet = client.open_by_key(GOOGLE_SHEET_ID)
    try:
        worksheet = spreadsheet.worksheet(GOOGLE_WORKSHEET_NAME)
    except WorksheetNotFound:
        worksheet = spreadsheet.add_worksheet(
            title=GOOGLE_WORKSHEET_NAME,
            rows=100,
            cols=len(GOOGLE_SHEET_HEADERS),
        )

    values = worksheet.get_all_values()
    has_data = any(cell.strip() for row in values for cell in row)
    headers = [
        cell.strip()
        for cell in values[0][:len(GOOGLE_SHEET_HEADERS)]
    ] if values else []
    if not has_data:
        worksheet.update(
            values=[GOOGLE_SHEET_HEADERS],
            range_name="A1",
            value_input_option="RAW",
        )
    elif headers != GOOGLE_SHEET_HEADERS:
        raise ValueError(
            f"La pestaña '{GOOGLE_WORKSHEET_NAME}' debe comenzar con "
            f"las columnas: {', '.join(GOOGLE_SHEET_HEADERS)}. "
            f"Encabezados encontrados: {headers}."
        )
    return worksheet


def guardar_estado_persistente(df: pd.DataFrame) -> None:
    worksheet = obtener_hoja_avances()
    values = worksheet.get_all_values()
    existing_rows = {}
    for row_number, row in enumerate(values[1:], start=2):
        if row and row[0].strip():
            if row[0] in existing_rows:
                raise ValueError(f"El código '{row[0]}' está duplicado en Google Sheets.")
            existing_rows[row[0]] = row_number

    updates = []
    new_rows = []
    seen_codes = set()
    for _, row in df.iterrows():
        codigo = str(row["Codigo"]).strip()
        if not codigo:
            raise ValueError("No se puede guardar una actividad sin código.")
        if codigo in seen_codes:
            raise ValueError(f"El código '{codigo}' está duplicado en el cronograma.")
        seen_codes.add(codigo)
        values = [[codigo, int(row["Avance"]), str(row["Estado"])]]
        if codigo in existing_rows:
            row_number = existing_rows[codigo]
            updates.append(
                {
                    "range": f"A{row_number}:C{row_number}",
                    "values": values,
                }
            )
        else:
            new_rows.extend(values)

    if updates:
        worksheet.batch_update(updates, value_input_option="RAW")
    if new_rows:
        worksheet.append_rows(new_rows, value_input_option="RAW")


def aplicar_estado_persistente(df: pd.DataFrame) -> pd.DataFrame:
    if not google_sheets_configurada():
        st.warning(
            "La conexión con Google Sheets aún no está configurada. "
            "Se muestran los datos iniciales y los cambios no se podrán guardar."
        )
        return df

    worksheet = obtener_hoja_avances()
    records = worksheet.get_all_records()
    estado_por_codigo = {}
    estados_validos = {"Pendiente", "En Proceso", "Observado", "Completado", "Aprobado"}
    for record in records:
        codigo = str(record.get("Codigo", "")).strip()
        if not codigo:
            continue
        if codigo in estado_por_codigo:
            raise ValueError(f"El código '{codigo}' está duplicado en Google Sheets.")

        try:
            avance_num = float(record.get("Avance", 0))
        except (TypeError, ValueError) as exc:
            raise ValueError(f"El avance de '{codigo}' no es un número válido.") from exc
        if not avance_num.is_integer() or not 0 <= avance_num <= 100:
            raise ValueError(f"El avance de '{codigo}' debe ser un entero entre 0 y 100.")

        estado = str(record.get("Estado", "")).strip()
        if estado not in estados_validos:
            raise ValueError(f"El estado de '{codigo}' no es válido: '{estado}'.")
        estado_por_codigo[codigo] = {
            "Avance": int(avance_num),
            "Estado": estado,
        }

    df_out = df.copy()
    for idx, row in df_out.iterrows():
        estado = estado_por_codigo.get(str(row["Codigo"]))
        if estado is not None:
            df_out.loc[idx, "Avance"] = estado["Avance"]
            df_out.loc[idx, "Estado"] = estado["Estado"]
    return df_out


@st.cache_data(show_spinner=False)
def cargar_datos_excel(file_bytes: bytes | None, path: str = DEFAULT_EXCEL_PATH):
    try:
        source = BytesIO(file_bytes) if file_bytes is not None else path
        df_cron = pd.read_excel(source, sheet_name="Cronograma")
        acts = df_cron.iloc[6:17, [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]].copy()
        acts.columns = [
            "Codigo", "Fase", "Actividad", "Inicio", "Fin",
            "Dias_Cal", "Dias_Habiles", "Area", "Avance", "Estado"
        ]
        acts["Inicio"] = pd.to_datetime(acts["Inicio"]).dt.date
        acts["Fin"] = pd.to_datetime(acts["Fin"]).dt.date
        acts["Dias_Cal"] = pd.to_numeric(acts["Dias_Cal"], errors="coerce").fillna(1).astype(int)
        acts["Dias_Habiles"] = pd.to_numeric(acts["Dias_Habiles"], errors="coerce").fillna(1).astype(int)
        acts["Avance"] = pd.to_numeric(acts["Avance"], errors="coerce").fillna(0).clip(0, 100).astype(int)
        acts["Estado"] = acts["Estado"].fillna("Pendiente").astype(str)

        source_fer = BytesIO(file_bytes) if file_bytes is not None else path
        df_fer = pd.read_excel(source_fer, sheet_name="Feriados y Días Hábiles")
        fer = df_fer.iloc[3:7, [0, 1, 2, 3]].copy()
        fer.columns = ["Fecha", "Dia", "Feriado", "Periodo"]
        fer["Fecha"] = pd.to_datetime(fer["Fecha"]).dt.date

        return acts.reset_index(drop=True), fer.reset_index(drop=True), True
    except Exception:
        acts = DEFAULT_ACTIVIDADES.copy()
        acts["Inicio"] = pd.to_datetime(acts["Inicio"]).dt.date
        acts["Fin"] = pd.to_datetime(acts["Fin"]).dt.date
        fer = DEFAULT_FERIADOS.copy()
        fer["Fecha"] = pd.to_datetime(fer["Fecha"]).dt.date
        return acts, fer, False


def construir_gantt(df_acts: pd.DataFrame, feriados_set: set[date], mostrar_no_laborables: bool = True) -> go.Figure:
    """Diagrama de Gantt con texto completo sin recortar, alineado a la izquierda y fechas en castellano."""
    fig = go.Figure()

    color_map = {
        "Aprobado": "#059669",
        "Completado": "#059669",
        "En Proceso": "#0284c7",
        "Pendiente": "#4f46e5",
        "Observado": "#d97706",
    }

    df_plot = df_acts.iloc[::-1].reset_index(drop=True)
    min_d = min(df_plot["Inicio"].min(), date(2026, 12, 5))
    max_d = max(df_plot["Fin"].max(), date(2027, 1, 31))

    if mostrar_no_laborables and not df_plot.empty:
        cur = min_d
        while cur <= max_d:
            es_feriado = cur in feriados_set
            es_finde = cur.weekday() >= 5
            if es_feriado or es_finde:
                fill_col = "rgba(225, 29, 72, 0.12)" if es_feriado else "rgba(148, 163, 184, 0.14)"
                fig.add_vrect(
                    x0=cur.isoformat(),
                    x1=(cur + timedelta(days=1)).isoformat(),
                    fillcolor=fill_col,
                    layer="below",
                    line_width=0,
                )
            cur += timedelta(days=1)

    y_categories = []
    for _, row in df_plot.iterrows():
        inicio_dt = pd.Timestamp(row["Inicio"])
        fin_dt = pd.Timestamp(row["Fin"]) + pd.Timedelta(days=1)
        dur_ms = (fin_dt - inicio_dt).total_seconds() * 1000
        base_color = color_map.get(row["Estado"], "#2563eb")
        cat_id = row["Codigo"]
        y_categories.append(cat_id)

        hover_txt = (
            f"<b>{row['Codigo']} — {row['Fase']}</b><br>"
            f"Actividad: {row['Actividad']}<br>"
            f"Responsable: {row['Area']}<br>"
            f"Fechas: {fecha_es(row['Inicio'])} al {fecha_es(row['Fin'])}<br>"
            f"Duración: {row['Dias_Habiles']} días hábiles ({row['Dias_Cal']} cal.)<br>"
            f"Avance: <b>{row['Avance']}%</b> · Estado: <b>{row['Estado']}</b><extra></extra>"
        )

        fig.add_trace(
            go.Bar(
                y=[cat_id],
                x=[dur_ms],
                base=[inicio_dt.isoformat()],
                orientation="h",
                text=f" {row['Dias_Habiles']}d ({row['Avance']}%)",
                textposition="outside",
                textfont=dict(color="#1e293b", size=11, family="sans-serif"),
                marker=dict(
                    color=base_color,
                    opacity=0.35 if 0 < row["Avance"] < 100 else 1.0,
                    line=dict(color=base_color, width=1.2),
                ),
                showlegend=False,
                hovertemplate=hover_txt,
            )
        )

        if 0 < row["Avance"] < 100:
            dur_avance_ms = dur_ms * (row["Avance"] / 100.0)
            fig.add_trace(
                go.Bar(
                    y=[cat_id],
                    x=[dur_avance_ms],
                    base=[inicio_dt.isoformat()],
                    orientation="h",
                    marker=dict(color=base_color),
                    showlegend=False,
                    hoverinfo="skip",
                )
            )

        # Texto completo de cada actividad sin recortar y alineado a la izquierda
        texto_completo_izq = f"<b>{row['Codigo']}</b> · {row['Fase']}"

        fig.add_annotation(
            x=0.0,
            y=cat_id,
            xref="paper",
            yref="y",
            xanchor="right",
            yanchor="middle",
            xshift=-12,
            text=texto_completo_izq,
            showarrow=False,
            align="left",
            font=dict(color="#0f172a", size=11.5, family="sans-serif"),
            width=450,
        )

    for estado, col in [("En Proceso", "#0284c7"), ("Pendiente", "#4f46e5"), ("Aprobado / Completado", "#059669")]:
        fig.add_trace(
            go.Bar(y=[None], x=[None], orientation="h", name=estado, marker=dict(color=col))
        )

    if mostrar_no_laborables:
        fig.add_trace(
            go.Scatter(
                x=[None], y=[None], mode="markers",
                marker=dict(size=11, symbol="square", color="rgba(225, 29, 72, 0.35)"),
                name="Feriado Nacional (Perú)",
            )
        )
        fig.add_trace(
            go.Scatter(
                x=[None], y=[None], mode="markers",
                marker=dict(size=11, symbol="square", color="rgba(148, 163, 184, 0.35)"),
                name="Fin de Semana",
            )
        )

    hoy_d = date.today()
    hoy_str = hoy_d.isoformat()
    fig.add_vline(
        x=hoy_str,
        line_width=2,
        line_dash="dash",
        line_color="#ea580c",
    )
    fig.add_annotation(
        x=hoy_str,
        y=1.03,
        yref="paper",
        text=f"Hoy ({fecha_es(hoy_d)})",
        showarrow=False,
        font=dict(color="#ea580c", size=11, weight="bold"),
        bgcolor="#fff7ed",
        bordercolor="#fdba74",
        borderwidth=1,
    )

    tick_vals = []
    tick_texts = []
    cur_t = min_d
    while cur_t <= max_d + timedelta(days=1):
        tick_vals.append(cur_t.isoformat())
        tick_texts.append(fecha_es(cur_t))
        cur_t += timedelta(days=3)

    fig.update_layout(
        barmode="overlay",
        height=max(540, 52 * len(df_plot) + 140),
        paper_bgcolor="#ffffff",
        plot_bgcolor="#f8fafc",
        font=dict(color="#0f172a", size=12),
        xaxis=dict(
            type="date",
            tickmode="array",
            tickvals=tick_vals,
            ticktext=tick_texts,
            range=[min_d.isoformat(), (max_d + timedelta(days=3)).isoformat()],
            gridcolor="#e2e8f0",
            linecolor="#cbd5e1",
            title=dict(text="Línea de Tiempo (Diciembre 2026 – Enero 2027)", font=dict(color="#334155", size=12)),
        ),
        yaxis=dict(
            type="category",
            categoryorder="array",
            categoryarray=y_categories,
            showticklabels=False,
            gridcolor="#e2e8f0",
            linecolor="#cbd5e1",
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.04,
            xanchor="left",
            x=0,
            bgcolor="#ffffff",
            bordercolor="#e2e8f0",
            borderwidth=1,
        ),
        margin=dict(l=470, r=55, t=68, b=28),
    )
    return fig


# ---------------------------------------------------------------------------
# ESTADO INICIAL, MODO (ADMIN VS VISOR) Y CARGA DE DATOS
# ---------------------------------------------------------------------------
if "uploaded_bytes" not in st.session_state:
    st.session_state.uploaded_bytes = None

if "resaltar_nolab" not in st.session_state:
    st.session_state.resaltar_nolab = True

admin_mode = es_modo_admin()
acts_base, feriados_df, loaded_from_excel = cargar_datos_excel(st.session_state.uploaded_bytes)

if "df_cronograma" not in st.session_state:
    st.session_state.df_cronograma = aplicar_estado_persistente(acts_base.copy())

df_work = st.session_state.df_cronograma
feriados_set = set(feriados_df["Fecha"].tolist())

# ---------------------------------------------------------------------------
# 1. ENCABEZADO EJECUTIVO
# ---------------------------------------------------------------------------
rol_badge = (
    '<span class="hero-pill hero-pill-admin">MODO ADMINISTRADOR · EDICIÓN HABILITADA</span>'
    if admin_mode
    else '<span class="hero-pill hero-pill-visor">MODO VISOR · SOLO LECTURA</span>'
)

st.markdown(
    f"""
    <div class="hero-header">
        {rol_badge}
        <div class="hero-title">Cronograma de Trabajo Ajustado — Aprobación del Plan de Supervisión 2027</div>
        <p class="hero-subtitle">
            Periodo global: <b>05/12/2026 al 31/01/2027</b> &nbsp;|&nbsp; Inicio efectivo: <b>10/12/2026</b>
            &nbsp;|&nbsp; Aprobación estimada: <b>29/01/2027</b> (excluye fines de semana y feriados nacionales de Perú)
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# 2. TARJETAS KPI
# ---------------------------------------------------------------------------
total_acts = len(df_work)
aprobadas = int((df_work["Estado"].str.lower().isin(["aprobado", "completado"])).sum())
en_proceso = int((df_work["Estado"].str.lower() == "en proceso").sum())
dias_habiles_act = int(df_work["Dias_Habiles"].sum())
avance_prom = float(df_work["Avance"].mean()) if total_acts > 0 else 0.0

k1, k2, k3, k4, k5 = st.columns(5)
kpis = [
    (k1, "Total de Actividades", f"{total_acts}", "Hitos ACT-01 a ACT-11", "#1d4ed8"),
    (k2, "Días Hábiles (Act.)", f"{dias_habiles_act} días", "Ventana: 51d cal. / 34d háb.", "#0284c7"),
    (k3, "Avance Global", f"{avance_prom:.1f}%", f"{en_proceso} actividad(es) en proceso", "#d97706"),
    (k4, "Aprobadas", f"{aprobadas} / {total_acts}", "Meta final: 29/01/2027", "#059669"),
    (k5, "Feriados Excluidos", f"{len(feriados_df)}", "08/12, 09/12, 25/12 y 01/01", "#e11d48"),
]

for col, titulo, valor, subtitulo, accent in kpis:
    with col:
        st.markdown(
            f"""
            <div class="kpi-box" style="--accent: {accent};">
                <div class="kpi-title">{titulo}</div>
                <div class="kpi-number">{valor}</div>
                <div class="kpi-sub">{subtitulo}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# 3. PESTAÑAS PRINCIPALES
# ---------------------------------------------------------------------------
tab_tabla, tab_gantt, tab_resumen = st.tabs(
    ["✏️ Seguimiento y Actualización", "📊 Diagrama de Gantt", "📌 Resumen por Área y Feriados"]
)

with tab_tabla:
    tabla_vista = df_work.copy()
    tabla_vista["Progreso_Visual"] = tabla_vista["Avance"]

    if admin_mode:
        st.markdown("Haz **doble clic** en **% Avance (Editar)** o cambia el **Estado**, luego presiona **💾 Guardar en el tablero**:")
        edit_df = st.data_editor(
            tabla_vista,
            use_container_width=True,
            hide_index=True,
            num_rows="fixed",
            column_config={
                "Codigo": st.column_config.TextColumn("Código", disabled=True),
                "Fase": st.column_config.TextColumn("Fase / Etapa", disabled=True),
                "Actividad": st.column_config.TextColumn("Actividad", width="large", disabled=True),
                "Inicio": st.column_config.DateColumn("Inicio", disabled=True),
                "Fin": st.column_config.DateColumn("Fin", disabled=True),
                "Dias_Cal": st.column_config.NumberColumn("Días Cal.", disabled=True),
                "Dias_Habiles": st.column_config.NumberColumn("Días Hábiles", disabled=True),
                "Area": st.column_config.TextColumn("Área Responsable", disabled=True),
                "Avance": st.column_config.NumberColumn(
                    "% Avance (Editar)",
                    min_value=0,
                    max_value=100,
                    step=1,
                    format="%d%%",
                    disabled=False,
                ),
                "Progreso_Visual": st.column_config.ProgressColumn(
                    "Barra",
                    min_value=0,
                    max_value=100,
                    format="%d%%",
                ),
                "Estado": st.column_config.SelectboxColumn(
                    "Estado",
                    options=["Pendiente", "En Proceso", "Observado", "Completado", "Aprobado"],
                    disabled=False,
                ),
            },
            key="editor_cronograma_admin",
        )
    else:
        st.info("Vista de solo lectura. Recarga la página para ver los últimos cambios guardados.")
        st.dataframe(
            tabla_vista,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Codigo": st.column_config.TextColumn("Código"),
                "Fase": st.column_config.TextColumn("Fase / Etapa"),
                "Actividad": st.column_config.TextColumn("Actividad", width="large"),
                "Inicio": st.column_config.DateColumn("Inicio"),
                "Fin": st.column_config.DateColumn("Fin"),
                "Dias_Cal": st.column_config.NumberColumn("Días Cal."),
                "Dias_Habiles": st.column_config.NumberColumn("Días Hábiles"),
                "Area": st.column_config.TextColumn("Área Responsable"),
                "Avance": st.column_config.NumberColumn("% Avance", format="%d%%"),
                "Progreso_Visual": st.column_config.ProgressColumn("Barra", min_value=0, max_value=100, format="%d%%"),
                "Estado": st.column_config.TextColumn("Estado"),
            },
        )

    if admin_mode:
        col_save, col_dl2 = st.columns([1.5, 1.3])
        with col_save:
            if st.button("💾 Guardar en el tablero", type="primary", use_container_width=True):
                df_actualizado = edit_df.drop(columns=["Progreso_Visual"]).copy()
                df_actualizado["Avance"] = (
                    pd.to_numeric(df_actualizado["Avance"], errors="coerce")
                    .fillna(0)
                    .clip(0, 100)
                    .astype(int)
                )
                if not google_sheets_configurada():
                    st.error("Configura Google Sheets en los secretos de Streamlit antes de guardar.")
                else:
                    guardar_estado_persistente(df_actualizado)
                    st.session_state.df_cronograma = df_actualizado
                    st.success("Avances guardados en Google Sheets. Los visores deben recargar la página.")
                    st.rerun()
    else:
        col_dl2 = st.columns([1.3])[0]

    with col_dl2:
        excel_buf = BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            st.session_state.df_cronograma.to_excel(writer, sheet_name="Cronograma", index=False)
            feriados_df.to_excel(writer, sheet_name="Feriados y Días Hábiles", index=False)
        st.download_button(
            "⬇️ Descargar Excel",
            data=excel_buf.getvalue(),
            file_name="cronograma_plan_supervision_2027.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # Control del Tablero: solo para administrador (sin botón Restablecer avances)
    if admin_mode:
        st.markdown(
            '<div class="control-panel"><div class="control-panel-title">⚙️ Control del Tablero (Administrador)</div></div>',
            unsafe_allow_html=True,
        )
        ctrl_c1, ctrl_c2 = st.columns([2.4, 1.4])
        with ctrl_c1:
            uploaded_file = st.file_uploader(
                "Cargar / actualizar archivo Excel (.xlsx)",
                type=["xlsx"],
            )
            if uploaded_file is not None and uploaded_file.getvalue() != st.session_state.uploaded_bytes:
                if not google_sheets_configurada():
                    st.error("Configura Google Sheets en los secretos de Streamlit antes de cargar un Excel.")
                else:
                    st.session_state.uploaded_bytes = uploaded_file.getvalue()
                    nuevos_acts, _, _ = cargar_datos_excel(st.session_state.uploaded_bytes)
                    guardar_estado_persistente(nuevos_acts.copy())
                    st.session_state.df_cronograma = nuevos_acts.copy()
                    st.rerun()

        with ctrl_c2:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            st.session_state.resaltar_nolab = st.toggle(
                "Resaltar fines de semana y feriados",
                value=st.session_state.resaltar_nolab,
            )

with tab_gantt:
    fig_gantt = construir_gantt(
        df_work,
        feriados_set,
        mostrar_no_laborables=st.session_state.resaltar_nolab,
    )
    st.plotly_chart(fig_gantt, use_container_width=True)

    if admin_mode:
        st.markdown(
            '<div class="control-panel"><div class="control-panel-title">🎚️ Actualizar % de Avance directamente en el Gantt</div></div>',
            unsafe_allow_html=True,
        )
        opciones_act = [f"{r['Codigo']} · {r['Fase']}" for _, r in df_work.iterrows()]
        g_c1, g_c2, g_c3, g_c4 = st.columns([2.3, 1.7, 1.3, 1.1])

        with g_c1:
            sel_etiqueta = st.selectbox("Seleccionar actividad", opciones_act, key="gantt_sel_act")
            sel_codigo = sel_etiqueta.split(" · ")[0]
            idx_act = df_work.index[df_work["Codigo"] == sel_codigo][0]
            avance_actual = int(df_work.loc[idx_act, "Avance"])
            estado_actual = str(df_work.loc[idx_act, "Estado"])

        with g_c2:
            nuevo_avance = st.slider(
                "% de Avance",
                min_value=0,
                max_value=100,
                value=avance_actual,
                step=5,
                key=f"slider_avance_{sel_codigo}",
            )

        with g_c3:
            estados_lista = ["Pendiente", "En Proceso", "Observado", "Completado", "Aprobado"]
            idx_est = estados_lista.index(estado_actual) if estado_actual in estados_lista else 0
            nuevo_estado = st.selectbox(
                "Estado",
                estados_lista,
                index=idx_est,
                key=f"estado_gantt_{sel_codigo}",
            )

        with g_c4:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("✅ Aplicar avance", type="primary", use_container_width=True, key="btn_aplicar_gantt"):
                if not google_sheets_configurada():
                    st.error("Configura Google Sheets en los secretos de Streamlit antes de guardar.")
                else:
                    df_actualizado = st.session_state.df_cronograma.copy()
                    df_actualizado.loc[idx_act, "Avance"] = nuevo_avance
                    df_actualizado.loc[idx_act, "Estado"] = nuevo_estado
                    guardar_estado_persistente(df_actualizado)
                    st.session_state.df_cronograma = df_actualizado
                    st.rerun()

with tab_resumen:
    c_left, c_right = st.columns([1.35, 1])
    with c_left:
        st.markdown("#### Carga de trabajo por Área Responsable")
        res_area = (
            df_work.groupby("Area", as_index=False)
            .agg(
                Actividades=("Codigo", "count"),
                Dias_Habiles=("Dias_Habiles", "sum"),
                Dias_Calendario=("Dias_Cal", "sum"),
                Avance_Promedio=("Avance", "mean"),
            )
            .sort_values("Dias_Habiles", ascending=False)
        )
        res_area["Avance_Promedio"] = res_area["Avance_Promedio"].round(1)
        st.dataframe(res_area, use_container_width=True, hide_index=True)

    with c_right:
        st.markdown("#### Feriados Nacionales Excluidos (Perú)")
        for _, frow in feriados_df.iterrows():
            st.markdown(
                f"<div class='holiday-card'><b>{frow['Fecha']} ({frow['Dia']})</b> — {frow['Feriado']}</div>",
                unsafe_allow_html=True,
            )
