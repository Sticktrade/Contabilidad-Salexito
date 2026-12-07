import streamlit as st
import pandas as pd
import openpyxl
import re
import os
import json
import base64
from datetime import datetime, date
import plotly.express as px
import plotly.graph_objects as go
import io
from sqlalchemy import create_engine, text

# Generación de PDF
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

# -----------------------------------------------------------------------------
# CONFIGURACIÓN DE PÁGINA Y UTILIDADES DE COMPATIBILIDAD
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="Papelería Salexito | Contabilidad y Caja",
    page_icon="✏️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

fragment_decorator = getattr(st, "fragment", lambda fn: fn)

def get_logo_html():
    """Carga Logo.jpeg desde el repositorio si existe, o muestra el isotipo de Salexito."""
    for candidate in ["Logo.jpeg", "logo.jpeg", "logo.png", "Logo.png", "assets/Logo.jpeg"]:
        if os.path.exists(candidate):
            try:
                with open(candidate, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode("utf-8")
                ext = "png" if candidate.lower().endswith(".png") else "jpeg"
                return f'<img src="data:image/{ext};base64,{b64}" style="height:64px; width:auto; border-radius:14px; background:#ffffff; padding:4px; box-shadow:0 4px 12px rgba(15,23,42,0.08);"/>'
            except Exception:
                pass
    return '<div style="width:60px; height:60px; border-radius:14px; background:linear-gradient(135deg,#f87171,#fb7185); display:flex; align-items:center; justify-content:center; font-size:30px; flex-shrink:0; box-shadow:0 4px 12px rgba(248,113,113,0.3);">✏️</div>'

# -----------------------------------------------------------------------------
# ESTILOS GLOBALES (DISEÑO CORPORATIVO CLARO PAPELERÍA SALEXITO)
# -----------------------------------------------------------------------------
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root, body, html {
        color-scheme: light !important;
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    html, body, [data-testid="stAppViewContainer"], .main, .stApp {
        background-color: #f8fafc !important;
        color: #0f172a !important;
    }

    .block-container {
        padding-top: 3rem !important;
        padding-bottom: 3rem !important;
        max-width: 1400px !important;
    }

    div[data-baseweb="popover"],
    div[data-baseweb="calendar"],
    div[data-baseweb="menu"],
    div[role="dialog"] {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 12px !important;
        box-shadow: 0 12px 28px -6px rgba(15, 23, 42, 0.12) !important;
    }

    div[data-baseweb="calendar"] * {
        color: #0f172a !important;
        background-color: transparent !important;
    }

    div[data-baseweb="calendar"] button {
        color: #0f172a !important;
        background-color: #ffffff !important;
    }

    div[data-baseweb="calendar"] button:hover {
        background-color: #e0f2fe !important;
        color: #0284c7 !important;
    }

    div[data-baseweb="calendar"] [aria-selected="true"] {
        background-color: #0284c7 !important;
        color: #ffffff !important;
    }

    div[data-testid="stDateInput"] input,
    div[data-testid="stDateInput"] > div,
    div[data-baseweb="select"] > div,
    div[data-baseweb="input"],
    input, textarea {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 10px !important;
    }

    div[data-baseweb="select"] span, div[data-baseweb="select"] div {
        color: #0f172a !important;
    }

    label, [data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p, label p {
        color: #1e293b !important;
        font-weight: 600 !important;
        font-size: 13.5px !important;
    }

    .stTabs [data-baseweb="tab-list"] {
        background-color: #ffffff !important;
        border-radius: 14px !important;
        padding: 6px !important;
        gap: 6px !important;
        border: 1px solid #e2e8f0 !important;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04) !important;
        flex-wrap: wrap !important;
    }

    .stTabs [data-baseweb="tab"] {
        background-color: transparent !important;
        border: 1px solid transparent !important;
        border-radius: 10px !important;
        padding: 9px 16px !important;
        transition: all 0.15s ease !important;
    }

    .stTabs [data-baseweb="tab"] [data-testid="stMarkdownContainer"] p {
        color: #475569 !important;
        font-weight: 700 !important;
        font-size: 13.5px !important;
    }

    .stTabs [data-baseweb="tab"]:hover {
        background-color: #f1f5f9 !important;
    }

    .stTabs [data-baseweb="tab"]:hover [data-testid="stMarkdownContainer"] p {
        color: #0f172a !important;
    }

    .stTabs [data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
        box-shadow: 0 3px 10px rgba(2, 132, 199, 0.25) !important;
    }

    .stTabs [data-baseweb="tab"][aria-selected="true"] [data-testid="stMarkdownContainer"] p {
        color: #ffffff !important;
    }

    button[kind="primary"],
    div.stButton > button[kind="primary"],
    button[data-testid="stFormSubmitButton"] > button,
    [data-testid="stFormSubmitButton"] button {
        background: linear-gradient(135deg, #10b981 0%, #059669 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        padding: 0.5rem 1.1rem !important;
        box-shadow: 0 3px 10px rgba(16, 185, 129, 0.22) !important;
    }

    button[kind="primary"] *,
    [data-testid="stFormSubmitButton"] button * {
        color: #ffffff !important;
    }

    div.stButton > button[kind="secondary"] {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
    }

    [data-testid="stDownloadButton"] button {
        background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
    }

    [data-testid="stDownloadButton"] button * {
        color: #ffffff !important;
    }

    [data-testid="stFileUploaderDropzone"] {
        background-color: #ffffff !important;
        border: 2px dashed #38bdf8 !important;
        border-radius: 14px !important;
    }

    [data-testid="stFileUploaderDropzone"] * {
        color: #334155 !important;
    }

    .salexito-header {
        background: linear-gradient(120deg, #ffffff 0%, #fffbeb 55%, #fff1f2 100%);
        border: 1px solid #fde68a;
        border-left: 6px solid #f87171;
        border-radius: 16px;
        padding: 16px 22px;
        margin-bottom: 18px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 16px;
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.04);
    }

    .salexito-brand {
        display: flex;
        align-items: center;
        gap: 16px;
    }

    .salexito-title {
        font-size: 22px;
        font-weight: 800;
        color: #0f172a !important;
        margin: 0;
        letter-spacing: -0.02em;
    }

    .salexito-subtitle {
        font-size: 13.5px;
        color: #475569 !important;
        margin: 3px 0 0 0;
        font-weight: 500;
    }

    .status-pill {
        background-color: #ecfdf5;
        color: #047857 !important;
        border: 1px solid #a7f3d0;
        padding: 6px 14px;
        border-radius: 999px;
        font-size: 12.5px;
        font-weight: 700;
        white-space: nowrap;
    }

    .kpi-card {
        background-color: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 14px 15px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        height: 100%;
    }
    .kpi-green { border-top: 4px solid #10b981; }
    .kpi-teal { border-top: 4px solid #14b8a6; }
    .kpi-blue { border-top: 4px solid #0284c7; }
    .kpi-amber { border-top: 4px solid #f59e0b; }
    .kpi-rose { border-top: 4px solid #f43f5e; }
    .kpi-purple { border-top: 4px solid #8b5cf6; }

    .kpi-label {
        font-size: 12px;
        font-weight: 700;
        color: #64748b !important;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 20px;
        font-weight: 800;
        color: #0f172a !important;
        font-variant-numeric: tabular-nums;
    }
    .kpi-sub {
        font-size: 11.5px;
        color: #64748b !important;
        margin-top: 4px;
        font-weight: 500;
    }

    .salexito-table-wrap {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        overflow-x: auto;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
    }
    .salexito-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 13.5px;
        color: #0f172a;
    }
    .salexito-table th {
        padding: 11px 14px;
        font-weight: 700;
        text-align: left;
        font-size: 12px;
        text-transform: uppercase;
        letter-spacing: 0.03em;
    }
    .salexito-table td {
        padding: 10px 14px;
        border-top: 1px solid #f1f5f9;
        font-variant-numeric: tabular-nums;
    }
    .salexito-table tr:hover td {
        background-color: #f8fafc;
    }
</style>
""", unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# CONEXIÓN SEGURA A BASE DE DATOS (POOLING + CACHÉ)
# -----------------------------------------------------------------------------
@st.cache_resource
def get_db_engine():
    if "SUPABASE_URL" in st.secrets and st.secrets["SUPABASE_URL"].strip():
        db_url = st.secrets["SUPABASE_URL"].strip()
        if db_url.startswith("postgres://"):
            db_url = db_url.replace("postgres://", "postgresql+psycopg2://", 1)
        elif db_url.startswith("postgresql://"):
            db_url = db_url.replace("postgresql://", "postgresql+psycopg2://", 1)

        try:
            eng = create_engine(
                db_url,
                pool_pre_ping=True,
                pool_size=5,
                max_overflow=10,
                pool_recycle=1800
            )
            with eng.connect() as conn:
                conn.execute(text("SELECT 1;"))
            return eng, "postgres", None
        except Exception as e:
            return create_engine("sqlite:///papeleria.db"), "sqlite", str(e)
    else:
        return create_engine("sqlite:///papeleria.db"), "sqlite", "Sin configurar SUPABASE_URL en Secrets."

engine, db_type, conn_error = get_db_engine()

if conn_error and "SUPABASE_URL" in st.secrets:
    st.error(f"⚠️ Error al conectar a Supabase:\n\n{conn_error}")

# -----------------------------------------------------------------------------
# UTILIDADES DE NORMALIZACIÓN Y DEDUPLICACIÓN DE ABONOS
# -----------------------------------------------------------------------------
def format_cop(val):
    try:
        return f"${float(val):,.0f}".replace(",", ".")
    except Exception:
        return "$0"

def parse_historial_pagos(hist_str):
    """Extrae pares únicos (fecha, monto) ordenados por fecha sin permitir duplicados."""
    if not hist_str or pd.isna(hist_str):
        return []
    matches = re.findall(r'(\d{4}-\d{2}-\d{2}):\s*\$([\d\.,]+)', str(hist_str))
    vistos = set()
    pagos_unicos = []
    for f_str, m_raw in matches:
        m_clean = m_raw.replace('.', '').replace(',', '')
        try:
            m_val = float(m_clean)
        except ValueError:
            continue
        if m_val <= 0:
            continue
        clave = (f_str, round(m_val, 2))
        if clave not in vistos:
            vistos.add(clave)
            pagos_unicos.append((f_str, m_val))
    pagos_unicos.sort(key=lambda x: x[0])
    return pagos_unicos

def format_historial_pagos(pagos_list):
    return " | ".join(f"{f}: {format_cop(m)}" for f, m in pagos_list)

def limpiar_abonos_duplicados_db():
    """Limpia abonos duplicados históricos en `cuentas_por_pagar` y `gastos_mensuales`."""
    try:
        with engine.begin() as conn:
            if db_type == "postgres":
                conn.execute(text("SET search_path TO public;"))

            rows = conn.execute(text("SELECT id, mes_origen, concepto, monto_total, monto_abonado, historial_pagos, estado FROM cuentas_por_pagar ORDER BY id ASC")).fetchall()
            for r in rows:
                d_id, mes_orig, concepto, m_tot, m_abo, hist_raw, est_actual = r
                m_tot = float(m_tot or 0.0)
                pagos_unicos = parse_historial_pagos(hist_raw)
                nuevo_hist = format_historial_pagos(pagos_unicos)
                nuevo_abo = float(sum(m for _, m in pagos_unicos)) if pagos_unicos else float(m_abo or 0.0)
                nuevo_est = "Saldada" if nuevo_abo >= (m_tot - 0.01) and m_tot > 0 else "Pendiente"

                if pagos_unicos and (nuevo_hist != (hist_raw or "") or abs(nuevo_abo - float(m_abo or 0.0)) > 0.01 or nuevo_est != est_actual):
                    conn.execute(text("""
                        UPDATE cuentas_por_pagar
                        SET monto_abonado = :abo, estado = :est, historial_pagos = :hist
                        WHERE id = :id
                    """), {"abo": nuevo_abo, "est": nuevo_est, "hist": nuevo_hist, "id": int(d_id)})

                    c_base = f"Abono a deuda: {str(concepto).strip()} (Origen: {str(mes_orig).strip()})"
                    conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_base})
                    if pagos_unicos:
                        conn.execute(text("""
                            INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria)
                            VALUES (:f, :c, :m, 'Pago Deuda/Terceros');
                        """), [{"f": f_p, "c": c_base, "m": -abs(m_p)} for f_p, m_p in pagos_unicos])

            gastos_deuda = conn.execute(text("""
                SELECT id, fecha, LOWER(TRIM(concepto)) as c_norm, ROUND(CAST(monto AS numeric), 2) as m_norm
                FROM gastos_mensuales
                WHERE categoria = 'Pago Deuda/Terceros' OR LOWER(concepto) LIKE 'abono a deuda:%'
                ORDER BY id ASC
            """)).fetchall()

            vistos_gastos = set()
            ids_borrar = []
            for gid, gfecha, gconc, gmonto in gastos_deuda:
                key = (str(gfecha).strip(), str(gconc), float(gmonto or 0.0))
                if key in vistos_gastos:
                    ids_borrar.append({"id": int(gid)})
                else:
                    vistos_gastos.add(key)

            if ids_borrar:
                conn.execute(text("DELETE FROM gastos_mensuales WHERE id = :id"), ids_borrar)
    except Exception:
        pass

@st.cache_resource
def init_db_once():
    """Se ejecuta una sola vez por despliegue para evitar latencia en cada interacción."""
    try:
        with engine.begin() as conn:
            if db_type == "postgres":
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS cierres_diarios (
                        fecha VARCHAR(20) PRIMARY KEY,
                        efectivo FLOAT, nequi FLOAT, daviplata FLOAT, banco FLOAT, total FLOAT, observaciones TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS cuentas_por_pagar (
                        id SERIAL PRIMARY KEY,
                        mes_origen VARCHAR(20),
                        concepto TEXT,
                        monto_total FLOAT,
                        monto_abonado FLOAT DEFAULT 0,
                        estado VARCHAR(20) DEFAULT 'Pendiente',
                        fecha_ultimo_abono VARCHAR(20),
                        historial_pagos TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS transacciones_diarias (
                        id SERIAL PRIMARY KEY,
                        fecha VARCHAR(20), concepto TEXT, cantidad INT, codigo INT, ingreso FLOAT, gastos FLOAT, saldo FLOAT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS gastos_mensuales (
                        id SERIAL PRIMARY KEY,
                        fecha VARCHAR(20), concepto TEXT, monto FLOAT, categoria VARCHAR(100), comprobante TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS presupuestos_mensuales (
                        id SERIAL PRIMARY KEY,
                        mes VARCHAR(20), concepto TEXT, valor_inicial FLOAT, valor_final FLOAT
                    );
                """))
            else:
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS cierres_diarios (
                        fecha TEXT PRIMARY KEY,
                        efectivo REAL, nequi REAL, daviplata REAL, banco REAL, total REAL, observaciones TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS cuentas_por_pagar (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        mes_origen TEXT,
                        concepto TEXT,
                        monto_total REAL,
                        monto_abonado REAL DEFAULT 0,
                        estado TEXT DEFAULT 'Pendiente',
                        fecha_ultimo_abono TEXT,
                        historial_pagos TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS transacciones_diarias (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        fecha TEXT, concepto TEXT, cantidad INTEGER, codigo INTEGER, ingreso REAL, gastos REAL, saldo REAL
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS gastos_mensuales (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        fecha TEXT, concepto TEXT, monto REAL, categoria TEXT, comprobante TEXT
                    );
                """))
                conn.execute(text("""
                    CREATE TABLE IF NOT EXISTS presupuestos_mensuales (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        mes TEXT, concepto TEXT, valor_inicial REAL, valor_final REAL
                    );
                """))

        for col_sql in [
            "ALTER TABLE cuentas_por_pagar ADD COLUMN fecha_ultimo_abono VARCHAR(20);",
            "ALTER TABLE cuentas_por_pagar ADD COLUMN historial_pagos TEXT;"
        ]:
            try:
                with engine.begin() as conn:
                    conn.execute(text(col_sql))
            except Exception:
                pass

        limpiar_abonos_duplicados_db()
    except Exception as ex:
        st.warning(f"Aviso inicializando tablas: {ex}")
    return True

init_db_once()

# -----------------------------------------------------------------------------
# CONSULTAS CACHEADAS DE ALTO RENDIMIENTO
# -----------------------------------------------------------------------------
@st.cache_data(ttl=120)
def load_cierres_diarios():
    try:
        with engine.connect() as conn:
            return pd.read_sql_query(text("SELECT * FROM cierres_diarios ORDER BY fecha ASC"), conn)
    except Exception:
        return pd.DataFrame(columns=['fecha', 'efectivo', 'nequi', 'daviplata', 'banco', 'total', 'observaciones'])

@st.cache_data(ttl=120)
def load_transacciones_diarias():
    try:
        with engine.connect() as conn:
            return pd.read_sql_query(text("SELECT * FROM transacciones_diarias"), conn)
    except Exception:
        return pd.DataFrame(columns=['id', 'fecha', 'concepto', 'cantidad', 'codigo', 'ingreso', 'gastos', 'saldo'])

@st.cache_data(ttl=120)
def load_gastos_ligeros():
    try:
        with engine.connect() as conn:
            query = """
                SELECT id, fecha, concepto, monto, categoria,
                       CASE WHEN comprobante IS NOT NULL AND length(comprobante) > 5 THEN 1 ELSE 0 END as tiene_comprobante
                FROM gastos_mensuales ORDER BY fecha ASC
            """
            return pd.read_sql_query(text(query), conn)
    except Exception:
        return pd.DataFrame(columns=['id', 'fecha', 'concepto', 'monto', 'categoria', 'tiene_comprobante'])

@st.cache_data(ttl=120)
def load_presupuestos_all():
    try:
        with engine.connect() as conn:
            return pd.read_sql_query(text("SELECT * FROM presupuestos_mensuales ORDER BY id ASC"), conn)
    except Exception:
        return pd.DataFrame(columns=['id', 'mes', 'concepto', 'valor_inicial', 'valor_final'])

@st.cache_data(ttl=120)
def load_cuentas_por_pagar():
    try:
        with engine.connect() as conn:
            df = pd.read_sql_query(text("SELECT * FROM cuentas_por_pagar ORDER BY mes_origen DESC, id ASC"), conn)
            if not df.empty and 'historial_pagos' not in df.columns:
                df['historial_pagos'] = ""
            return df
    except Exception:
        return pd.DataFrame(columns=['id', 'mes_origen', 'concepto', 'monto_total', 'monto_abonado', 'estado', 'historial_pagos'])

def load_single_comprobante(gasto_id):
    try:
        with engine.connect() as conn:
            res = conn.execute(text("SELECT comprobante FROM gastos_mensuales WHERE id = :id"), {"id": int(gasto_id)}).fetchone()
            return res[0] if res else None
    except Exception:
        return None

# -----------------------------------------------------------------------------
# FUNCIONES AUXILIARES DE ARCHIVOS Y CÁLCULO DE BALANCE
# -----------------------------------------------------------------------------
def encode_file_to_json(uploaded_file):
    if uploaded_file is None:
        return ""
    file_bytes = uploaded_file.getvalue()
    b64_str = base64.b64encode(file_bytes).decode('utf-8')
    return json.dumps({
        "name": uploaded_file.name,
        "type": uploaded_file.type,
        "data": b64_str
    })

def decode_comprobante_json(comp_str):
    if not comp_str or not str(comp_str).startswith("{"):
        return None
    try:
        data = json.loads(comp_str)
        return {
            "name": data.get("name", "comprobante"),
            "type": data.get("type", "application/octet-stream"),
            "bytes": base64.b64decode(data.get("data", ""))
        }
    except Exception:
        return None

def calcular_resumen_balance_general(df_cierres, df_gastos, df_deudas, mes_corte=None):
    """
    Calcula el Balance General histórico, el arrastre de meses anteriores,
    la suma exclusiva de los meses que cerraron en positivo y el patrimonio neto real.
    """
    c_df = df_cierres.copy() if not df_cierres.empty else pd.DataFrame(columns=['fecha', 'total'])
    g_df = df_gastos.copy() if not df_gastos.empty else pd.DataFrame(columns=['fecha', 'monto'])
    d_df = df_deudas.copy() if not df_deudas.empty else pd.DataFrame(columns=['monto_total', 'monto_abonado', 'estado'])

    if not c_df.empty:
        c_df['mes_año'] = pd.to_datetime(c_df['fecha'], errors='coerce').dt.strftime('%Y-%m')
    else:
        c_df['mes_año'] = pd.Series(dtype=str)

    if not g_df.empty:
        g_df['mes_año'] = pd.to_datetime(g_df['fecha'], errors='coerce').dt.strftime('%Y-%m')
        g_df['monto_abs'] = g_df['monto'].abs()
    else:
        g_df['mes_año'] = pd.Series(dtype=str)
        g_df['monto_abs'] = pd.Series(dtype=float)

    ing_m = c_df.groupby('mes_año')['total'].sum().reset_index().rename(columns={'total': 'Ingresos'}) if not c_df.empty else pd.DataFrame(columns=['mes_año', 'Ingresos'])
    gas_m = g_df.groupby('mes_año')['monto_abs'].sum().reset_index().rename(columns={'monto_abs': 'Gastos'}) if not g_df.empty else pd.DataFrame(columns=['mes_año', 'Gastos'])

    df_mensual = pd.merge(ing_m, gas_m, on='mes_año', how='outer').fillna(0.0).sort_values('mes_año')
    if not df_mensual.empty:
        df_mensual['Flujo_Mes'] = df_mensual['Ingresos'] - df_mensual['Gastos']
        df_mensual['Positivo_Mes'] = df_mensual['Flujo_Mes'].clip(lower=0.0)
        df_mensual['Acum_Meses_Positivos'] = df_mensual['Positivo_Mes'].cumsum()
        df_mensual['Ahorro_Acumulado_Global'] = df_mensual['Flujo_Mes'].cumsum()
    else:
        df_mensual = pd.DataFrame(columns=['mes_año', 'Ingresos', 'Gastos', 'Flujo_Mes', 'Positivo_Mes', 'Acum_Meses_Positivos', 'Ahorro_Acumulado_Global'])

    ingresos_totales = float(c_df['total'].sum()) if not c_df.empty else 0.0
    gastos_totales = float(g_df['monto_abs'].sum()) if not g_df.empty else 0.0
    balance_bruto_total = ingresos_totales - gastos_totales

    # Suma exclusiva de todos los meses en positivo (histórico completo)
    meses_pos_all = df_mensual[df_mensual['Flujo_Mes'] > 0] if not df_mensual.empty else pd.DataFrame()
    total_meses_positivos_global = float(meses_pos_all['Flujo_Mes'].sum()) if not meses_pos_all.empty else 0.0
    cant_meses_positivos_global = int(len(meses_pos_all))

    deudas_pendientes_total = 0.0
    if not d_df.empty:
        pend_df = d_df[d_df['estado'] != 'Saldada'].copy()
        if not pend_df.empty:
            deudas_pendientes_total = float((pend_df['monto_total'].astype(float) - pend_df['monto_abonado'].astype(float)).clip(lower=0).sum())

    balance_neto_con_deudas = balance_bruto_total - deudas_pendientes_total

    saldo_anterior = 0.0
    ingresos_mes = 0.0
    gastos_mes = 0.0
    total_meses_positivos_corte = total_meses_positivos_global
    cant_meses_positivos_corte = cant_meses_positivos_global

    if mes_corte:
        ing_prev = float(c_df[c_df['mes_año'] < mes_corte]['total'].sum()) if not c_df.empty else 0.0
        gas_prev = float(g_df[g_df['mes_año'] < mes_corte]['monto_abs'].sum()) if not g_df.empty else 0.0
        saldo_anterior = ing_prev - gas_prev

        ingresos_mes = float(c_df[c_df['mes_año'] == mes_corte]['total'].sum()) if not c_df.empty else 0.0
        gastos_mes = float(g_df[g_df['mes_año'] == mes_corte]['monto_abs'].sum()) if not g_df.empty else 0.0

        df_hasta_corte = df_mensual[df_mensual['mes_año'] <= mes_corte] if not df_mensual.empty else pd.DataFrame()
        meses_pos_corte = df_hasta_corte[df_hasta_corte['Flujo_Mes'] > 0] if not df_hasta_corte.empty else pd.DataFrame()
        total_meses_positivos_corte = float(meses_pos_corte['Flujo_Mes'].sum()) if not meses_pos_corte.empty else 0.0
        cant_meses_positivos_corte = int(len(meses_pos_corte))

    flujo_mes = ingresos_mes - gastos_mes
    acumulado_al_cierre_mes = saldo_anterior + flujo_mes

    return {
        "ingresos_totales": ingresos_totales,
        "gastos_totales": gastos_totales,
        "balance_bruto_total": balance_bruto_total,
        "deudas_pendientes_total": deudas_pendientes_total,
        "balance_neto_con_deudas": balance_neto_con_deudas,
        "saldo_anterior": saldo_anterior,
        "ingresos_mes": ingresos_mes,
        "gastos_mes": gastos_mes,
        "flujo_mes": flujo_mes,
        "acumulado_al_cierre_mes": acumulado_al_cierre_mes,
        "total_meses_positivos_global": total_meses_positivos_global,
        "cant_meses_positivos_global": cant_meses_positivos_global,
        "total_meses_positivos_corte": total_meses_positivos_corte,
        "cant_meses_positivos_corte": cant_meses_positivos_corte,
        "df_mensual": df_mensual
    }

# -----------------------------------------------------------------------------
# GENERACIÓN DE REPORTES PDF
# -----------------------------------------------------------------------------
@st.cache_data(ttl=600)
def generate_pdf_report(mes_nombre, df_cierres_mes, df_gastos_mes, tot_efectivo, tot_nequi, tot_davi, tot_caja, tot_gastos, liquidez_neta):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=18, textColor=colors.HexColor('#0369a1'), spaceAfter=4)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=10, textColor=colors.HexColor('#047857'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=12, textColor=colors.HexColor('#0f172a'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=9, textColor=colors.HexColor('#1e293b'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=9, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=9, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Recuento Mensual ({mes_nombre})", title_style))
    story.append(Paragraph("Reporte Consolidado de Caja y Liquidez", subtitle_style))
    story.append(Spacer(1, 4))

    summary_data = [
        [Paragraph("Efectivo", header_cell), Paragraph("Nequi", header_cell), Paragraph("Daviplata/Banco", header_cell), Paragraph("Total Caja", header_cell), Paragraph("Liquidez Neta", header_cell)],
        [Paragraph(format_cop(tot_efectivo), cell_bold), Paragraph(format_cop(tot_nequi), cell_bold), Paragraph(format_cop(tot_davi), cell_bold), Paragraph(format_cop(tot_caja), cell_bold), Paragraph(format_cop(liquidez_neta), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[100, 100, 110, 110, 120])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#10b981')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BACKGROUND', (0,1), (-1,1), colors.HexColor('#f0fdf4')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#bbf7d0')),
    ]))
    story.append(t_summary)
    story.append(Spacer(1, 10))

    story.append(Paragraph("Tabla Recuento Diario de Caja", h2_style))
    daily_rows = [[Paragraph("Fecha", header_cell), Paragraph("Efectivo", header_cell), Paragraph("Nequi", header_cell), Paragraph("Daviplata / Banco", header_cell), Paragraph("Total Día", header_cell)]]
    for _, r in df_cierres_mes.iterrows():
        daily_rows.append([
            Paragraph(str(r['fecha']), cell_style), Paragraph(format_cop(r['efectivo']), cell_style),
            Paragraph(format_cop(r['nequi']), cell_style), Paragraph(format_cop(r['daviplata']), cell_style),
            Paragraph(format_cop(r['total']), cell_bold)
        ])
    daily_rows.append([
        Paragraph("TOTAL", header_cell), Paragraph(format_cop(tot_efectivo), header_cell),
        Paragraph(format_cop(tot_nequi), header_cell), Paragraph(format_cop(tot_davi), header_cell),
        Paragraph(format_cop(tot_caja), header_cell)
    ])

    t_daily = Table(daily_rows, colWidths=[110, 110, 110, 110, 100])
    t_daily.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#0284c7')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0,1), (-1,-2), [colors.white, colors.HexColor('#f8fafc')]),
        ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor('#0369a1')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#e2e8f0')),
    ]))
    story.append(t_daily)

    if not df_gastos_mes.empty:
        story.append(Spacer(1, 10))
        story.append(Paragraph("Gastos Mensuales y Compras", h2_style))
        gastos_rows = [[Paragraph("Fecha", header_cell), Paragraph("Concepto", header_cell), Paragraph("Monto ($)", header_cell)]]
        for _, r in df_gastos_mes.iterrows():
            gastos_rows.append([Paragraph(str(r['fecha']), cell_style), Paragraph(str(r['concepto']), cell_style), Paragraph(format_cop(r['monto']), cell_bold)])
        gastos_rows.append([Paragraph("TOTAL GASTOS", header_cell), Paragraph("", header_cell), Paragraph(format_cop(tot_gastos), header_cell)])
        t_gastos = Table(gastos_rows, colWidths=[120, 270, 150])
        t_gastos.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#e11d48')),
            ('ROWBACKGROUNDS', (0,1), (-1,-2), [colors.white, colors.HexColor('#fff1f2')]),
            ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor('#be123c')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#fecdd3')),
        ]))
        story.append(t_gastos)

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()

@st.cache_data(ttl=600)
def generate_pdf_presupuesto(mes_nombre, df_presupuesto, total_inicial, total_final, diferencia):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=18, textColor=colors.HexColor('#ea580c'), spaceAfter=4)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=10, textColor=colors.HexColor('#c2410c'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=12, textColor=colors.HexColor('#0f172a'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=9, textColor=colors.HexColor('#1e293b'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=9, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=9, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Presupuesto ({mes_nombre})", title_style))
    story.append(Paragraph("Planeación y Ejecución Presupuestal", subtitle_style))
    story.append(Spacer(1, 4))

    summary_data = [
        [Paragraph("Valor Inicial (Presupuestado)", header_cell), Paragraph("Valor Final (Ejecutado)", header_cell), Paragraph("Diferencia / Variación", header_cell)],
        [Paragraph(format_cop(total_inicial), cell_bold), Paragraph(format_cop(total_final), cell_bold), Paragraph(format_cop(diferencia), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[180, 180, 180])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#ea580c')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BACKGROUND', (0,1), (-1,1), colors.HexColor('#fff7ed')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#fed7aa')),
    ]))
    story.append(t_summary)
    story.append(Spacer(1, 12))

    story.append(Paragraph("Detalle de Conceptos Presupuestados", h2_style))
    budget_rows = [[
        Paragraph("Concepto / Rubro", header_cell),
        Paragraph("Valor Inicial ($)", header_cell),
        Paragraph("Valor Final ($)", header_cell),
        Paragraph("Diferencia ($)", header_cell)
    ]]

    for _, r in df_presupuesto.iterrows():
        v_ini = float(r['valor_inicial']) if pd.notna(r['valor_inicial']) else 0.0
        v_fin = float(r['valor_final']) if pd.notna(r['valor_final']) else 0.0
        diff = v_fin - v_ini
        budget_rows.append([
            Paragraph(str(r['concepto']), cell_style),
            Paragraph(format_cop(v_ini), cell_style),
            Paragraph(format_cop(v_fin), cell_style),
            Paragraph(format_cop(diff), cell_bold)
        ])

    budget_rows.append([
        Paragraph("TOTAL PRESUPUESTO", header_cell),
        Paragraph(format_cop(total_inicial), header_cell),
        Paragraph(format_cop(total_final), header_cell),
        Paragraph(format_cop(diferencia), header_cell)
    ])

    t_budget = Table(budget_rows, colWidths=[210, 110, 110, 110])
    t_budget.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#ea580c')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0,1), (-1,-2), [colors.white, colors.HexColor('#fff7ed')]),
        ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor('#c2410c')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#fed7aa')),
    ]))
    story.append(t_budget)

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()

@st.cache_data(ttl=600)
def generate_pdf_deudas(df_deudas, filtro_desc="Todas las obligaciones"):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=17, textColor=colors.HexColor('#0369a1'), spaceAfter=4)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=10, textColor=colors.HexColor('#047857'), spaceAfter=12)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=12, textColor=colors.HexColor('#0f172a'), spaceBefore=8, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8, textColor=colors.HexColor('#1e293b'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.white)

    story.append(Paragraph("Papelería Salexito — Reporte de Cuentas por Pagar", title_style))
    story.append(Paragraph(f"Filtro aplicado: {filtro_desc} | Generado: {date.today().strftime('%Y-%m-%d')}", subtitle_style))

    tot_global = float(df_deudas['monto_total'].astype(float).sum()) if not df_deudas.empty else 0.0
    tot_abonado_global = float(df_deudas['monto_abonado'].astype(float).sum()) if not df_deudas.empty else 0.0
    tot_pendiente_global = max(0.0, tot_global - tot_abonado_global)

    summary_data = [
        [Paragraph("Total Deudas (Filtro)", header_cell), Paragraph("Total Abonado", header_cell), Paragraph("Saldo Pendiente", header_cell)],
        [Paragraph(format_cop(tot_global), cell_bold), Paragraph(format_cop(tot_abonado_global), cell_bold), Paragraph(format_cop(tot_pendiente_global), cell_bold)]
    ]
    t_sum = Table(summary_data, colWidths=[180, 180, 180])
    t_sum.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#0284c7')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BACKGROUND', (0,1), (-1,1), colors.HexColor('#f0f9ff')),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#bae6fd')),
    ]))
    story.append(t_sum)
    story.append(Spacer(1, 10))

    story.append(Paragraph("Detalle de Obligaciones Filtradas", h2_style))
    table_data = [[
        Paragraph("Mes", header_cell),
        Paragraph("Concepto", header_cell),
        Paragraph("Total ($)", header_cell),
        Paragraph("Abonado ($)", header_cell),
        Paragraph("Pendiente ($)", header_cell),
        Paragraph("Historial Abonos", header_cell),
        Paragraph("Estado", header_cell)
    ]]

    for _, r in df_deudas.iterrows():
        total = float(r['monto_total'])
        abonado = float(r['monto_abonado'])
        pendiente = max(0.0, total - abonado)
        hist = str(r['historial_pagos']) if pd.notna(r['historial_pagos']) and str(r['historial_pagos']).strip() else "Sin abonos"

        table_data.append([
            Paragraph(str(r['mes_origen']), cell_style),
            Paragraph(str(r['concepto']), cell_style),
            Paragraph(format_cop(total), cell_style),
            Paragraph(format_cop(abonado), cell_style),
            Paragraph(format_cop(pendiente), cell_bold),
            Paragraph(hist, cell_style),
            Paragraph(str(r['estado']), cell_bold)
        ])

    table_data.append([
        Paragraph("TOTALES", header_cell), "",
        Paragraph(format_cop(tot_global), header_cell),
        Paragraph(format_cop(tot_abonado_global), header_cell),
        Paragraph(format_cop(tot_pendiente_global), header_cell),
        "", ""
    ])

    t_deudas = Table(table_data, colWidths=[45, 110, 62, 62, 65, 142, 54])
    t_deudas.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#0284c7')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0,1), (-1,-2), [colors.white, colors.HexColor('#f8fafc')]),
        ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor('#be123c')),
        ('SPAN', (0,-1), (1,-1)),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#e2e8f0')),
    ]))
    story.append(t_deudas)

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()

# -----------------------------------------------------------------------------
# PARSER EXCEL DIARIO (100% COMPATIBLE CON AUTOMATIZACIÓN GMAIL)
# -----------------------------------------------------------------------------
def clean_date(val, filename_date=None):
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    val_str = str(val).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(val_str, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    match = re.search(r'(\d{1,2})[/\-](\d{1,2})\d*[/\-](\d{4})', val_str)
    if match:
        d, m, y = match.groups()
        try:
            return datetime(int(y), int(m), int(d)).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return filename_date if filename_date else date.today().strftime("%Y-%m-%d")

def parse_daily_excel(uploaded_file):
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)
    sheet = wb.active
    data = [[sheet.cell(row=r, column=c).value for c in range(1, sheet.max_column + 1)] for r in range(1, sheet.max_row + 1)]

    header_idx = next((idx for idx, row in enumerate(data) if 'FECHA' in [str(x).upper() if x else '' for x in row] and 'CONCEPTO' in [str(x).upper() if x else '' for x in row]), None)
    if header_idx is None:
        return None, "No se encontró el formato estándar en este Excel."

    header = [str(x).strip().upper() if x else '' for x in data[header_idx]]
    col_fecha = header.index('FECHA') if 'FECHA' in header else 1
    col_concepto = header.index('CONCEPTO') if 'CONCEPTO' in header else 2
    col_cantidad = header.index('CANTIDAD') if 'CANTIDAD' in header else 3
    col_codigo = next((header.index(kw) for kw in ['CODIGO', 'CÓDIGO', 'NUMERO', 'NÚMERO'] if kw in header), 4)
    col_ingreso = header.index('INGRESO') if 'INGRESO' in header else 5
    col_gastos = header.index('GASTOS') if 'GASTOS' in header else 6
    col_saldo = header.index('SALDO') if 'SALDO' in header else 7

    filename_date_match = re.search(r'(\d{2}-\d{2}-\d{4})', uploaded_file.name)
    filename_date = datetime.strptime(filename_date_match.group(1), "%d-%m-%Y").strftime("%Y-%m-%d") if filename_date_match else None

    extracted_date = None
    transactions = []

    for row in data[header_idx+1:]:
        if row[col_concepto] is None and row[col_ingreso] is None and row[col_gastos] is None:
            continue
        code = row[col_codigo]
        if code is None or str(code).strip() == '':
            continue

        if row[col_fecha] and not extracted_date:
            extracted_date = clean_date(row[col_fecha], filename_date)
        concepto = str(row[col_concepto]).strip() if row[col_concepto] else ''
        try:
            cant = int(float(str(row[col_cantidad]).strip())) if row[col_cantidad] else 1
        except Exception:
            cant = 1

        ingreso = float(row[col_ingreso]) if row[col_ingreso] else 0.0
        gastos = float(row[col_gastos]) if row[col_gastos] else 0.0
        saldo = float(row[col_saldo]) if row[col_saldo] else 0.0

        transactions.append({
            'concepto': concepto,
            'cantidad': cant,
            'codigo': int(float(str(code).strip())) if str(code).strip().replace('.','',1).isdigit() else 1,
            'ingreso': ingreso,
            'gastos': gastos,
            'saldo': saldo
        })

    if not extracted_date:
        extracted_date = filename_date if filename_date else date.today().strftime("%Y-%m-%d")

    saldo_efectivo = sum(t['ingreso'] - t['gastos'] for t in transactions if t['codigo'] == 1)
    saldo_daviplata = sum(t['ingreso'] - t['gastos'] for t in transactions if t['codigo'] == 2)
    saldo_nequi = sum(t['ingreso'] - t['gastos'] for t in transactions if t['codigo'] == 3)
    saldo_banco = sum(t['ingreso'] - t['gastos'] for t in transactions if t['codigo'] == 4)
    total_caja = saldo_efectivo + saldo_daviplata + saldo_nequi + saldo_banco

    summary = {'fecha': extracted_date, 'efectivo': saldo_efectivo, 'daviplata': saldo_daviplata, 'nequi': saldo_nequi, 'banco': saldo_banco, 'total': total_caja}
    return summary, pd.DataFrame(transactions)

# -----------------------------------------------------------------------------
# CABECERA PRINCIPAL PAPELERÍA SALEXITO
# -----------------------------------------------------------------------------
col_hdr1, col_hdr2 = st.columns([5, 1])
with col_hdr1:
    logo_html = get_logo_html()
    header_html = (
        f'<div class="salexito-header">'
        f'<div class="salexito-brand">'
        f'{logo_html}'
        f'<div>'
        f'<h1 class="salexito-title">Papelería Salexito — Gestión Contable</h1>'
        f'<p class="salexito-subtitle">Control de Caja, Balance General, Gastos y Cuentas por Pagar • Pereira</p>'
        f'</div>'
        f'</div>'
        f'<div class="status-pill">🟢 {db_type.upper()} • Sincronizado</div>'
        f'</div>'
    )
    st.markdown(header_html, unsafe_allow_html=True)

with col_hdr2:
    st.write("")
    if st.button("🔄 Actualizar Datos", use_container_width=True, help="Refresca los datos más recientes sincronizados desde Gmail/Supabase"):
        st.cache_data.clear()
        st.rerun()

tabs = st.tabs([
    "📊 Recuento Mensual",
    "📥 Cargar Caja Diaria",
    "💸 Gastos y Balance",
    "📋 Presupuestos",
    "📈 Métricas y Balance General",
    "⚙️ Edición / Histórico",
    "📓 Cuentas por Pagar"
])

# =============================================================================
# TAB 0: RECUENTO MENSUAL
# =============================================================================
with tabs[0]:
    df_cierres = load_cierres_diarios()
    df_gastos = load_gastos_ligeros()

    if df_cierres.empty:
        st.info("Aún no hay cierres cargados en la base de datos.")
    else:
        df_cierres['mes_año'] = pd.to_datetime(df_cierres['fecha']).dt.strftime('%Y-%m')
        meses_disponibles = sorted(df_cierres['mes_año'].unique())

        col_m1, col_m2 = st.columns([1.2, 1])
        with col_m1:
            mes_sel = st.selectbox("📅 Selecciona el Mes:", meses_disponibles, index=len(meses_disponibles)-1, key="recuento_mes_sel")

        df_c_mes = df_cierres[df_cierres['mes_año'] == mes_sel].copy()
        tot_efectivo = float(df_c_mes['efectivo'].sum())
        tot_nequi = float(df_c_mes['nequi'].sum())
        tot_davi = float(df_c_mes['daviplata'].sum())
        tot_banco = float(df_c_mes['banco'].sum())
        tot_caja = float(df_c_mes['total'].sum())

        if not df_gastos.empty:
            df_gastos['mes_año'] = pd.to_datetime(df_gastos['fecha']).dt.strftime('%Y-%m')
            df_g_mes = df_gastos[df_gastos['mes_año'] == mes_sel].sort_values('fecha', ascending=True).copy()
            tot_gastos_grandes = float(df_g_mes['monto'].abs().sum())
        else:
            df_g_mes = pd.DataFrame()
            tot_gastos_grandes = 0.0

        liquidez_neta = tot_caja - tot_gastos_grandes

        with col_m2:
            st.write("")
            pdf_bytes = generate_pdf_report(mes_sel, df_c_mes, df_g_mes, tot_efectivo, tot_nequi, tot_davi + tot_banco, tot_caja, tot_gastos_grandes, liquidez_neta)
            st.download_button(
                label=f"📄 Descargar PDF ({mes_sel})",
                data=pdf_bytes,
                file_name=f"Recuento_Salexito_{mes_sel}.pdf",
                mime="application/pdf"
            )

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.markdown(f'<div class="kpi-card kpi-green"><div class="kpi-label">💵 Efectivo</div><div class="kpi-value">{format_cop(tot_efectivo)}</div></div>', unsafe_allow_html=True)
        k2.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">🟣 Nequi</div><div class="kpi-value">{format_cop(tot_nequi)}</div></div>', unsafe_allow_html=True)
        k3.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">🔴 Daviplata / Banco</div><div class="kpi-value">{format_cop(tot_davi + tot_banco)}</div></div>', unsafe_allow_html=True)
        k4.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">📦 Total Ingresos Mes</div><div class="kpi-value">{format_cop(tot_caja)}</div></div>', unsafe_allow_html=True)
        color_liq = "kpi-green" if liquidez_neta >= 0 else "kpi-rose"
        k5.markdown(f'<div class="kpi-card {color_liq}"><div class="kpi-label">📊 Resultado del Mes</div><div class="kpi-value">{format_cop(liquidez_neta)}</div><div class="kpi-sub">Gastos: {format_cop(tot_gastos_grandes)}</div></div>', unsafe_allow_html=True)

        st.write("")
        col_t1, col_t2 = st.columns([3, 2])

        with col_t1:
            st.markdown("##### 📋 Recuento Diario de Caja")
            rows_daily = []
            for _, r in df_c_mes.iterrows():
                dav_ban = float(r['daviplata']) + float(r['banco'])
                rows_daily.append(
                    f'<tr>'
                    f'<td style="font-weight:600;">{r["fecha"]}</td>'
                    f'<td style="text-align:right;">{format_cop(r["efectivo"])}</td>'
                    f'<td style="text-align:right;">{format_cop(r["nequi"])}</td>'
                    f'<td style="text-align:right;">{format_cop(dav_ban)}</td>'
                    f'<td style="text-align:right; font-weight:700; color:#0369a1;">{format_cop(r["total"])}</td>'
                    f'</tr>'
                )
            html_daily = (
                '<div class="salexito-table-wrap"><table class="salexito-table">'
                '<thead><tr style="background-color:#0284c7; color:#ffffff;">'
                '<th>Fecha</th>'
                '<th style="text-align:right;">Efectivo</th>'
                '<th style="text-align:right;">Nequi</th>'
                '<th style="text-align:right;">Daviplata/Banco</th>'
                '<th style="text-align:right;">Total Día</th>'
                '</tr></thead><tbody>'
                + "".join(rows_daily) +
                f'<tr style="background-color:#e0f2fe; color:#0369a1; font-weight:800;">'
                f'<td>TOTAL MES</td>'
                f'<td style="text-align:right;">{format_cop(tot_efectivo)}</td>'
                f'<td style="text-align:right;">{format_cop(tot_nequi)}</td>'
                f'<td style="text-align:right;">{format_cop(tot_davi + tot_banco)}</td>'
                f'<td style="text-align:right; font-size:15px;">{format_cop(tot_caja)}</td>'
                f'</tr></tbody></table></div>'
            )
            st.markdown(html_daily, unsafe_allow_html=True)

        with col_t2:
            st.markdown("##### 💸 Gastos y Compras del Mes")
            if df_g_mes.empty:
                st.info("No hay gastos registrados en este mes.")
            else:
                rows_gastos = []
                for _, r in df_g_mes.iterrows():
                    has_comp = " 📎" if r['tiene_comprobante'] == 1 else ""
                    rows_gastos.append(
                        f'<tr>'
                        f'<td style="font-weight:600; white-space:nowrap;">{r["fecha"]}</td>'
                        f'<td>{r["concepto"]}{has_comp}</td>'
                        f'<td style="text-align:right; font-weight:700; color:#be123c;">{format_cop(abs(r["monto"]))}</td>'
                        f'</tr>'
                    )
                html_gastos = (
                    '<div class="salexito-table-wrap"><table class="salexito-table">'
                    '<thead><tr style="background-color:#e11d48; color:#ffffff;">'
                    '<th>Fecha</th>'
                    '<th>Concepto</th>'
                    '<th style="text-align:right;">Monto</th>'
                    '</tr></thead><tbody>'
                    + "".join(rows_gastos) +
                    f'<tr style="background-color:#ffe4e6; color:#be123c; font-weight:800;">'
                    f'<td colspan="2">TOTAL GASTOS MES</td>'
                    f'<td style="text-align:right; font-size:15px;">{format_cop(tot_gastos_grandes)}</td>'
                    f'</tr></tbody></table></div>'
                )
                st.markdown(html_gastos, unsafe_allow_html=True)

# =============================================================================
# TAB 1: CARGAR CAJA DIARIA
# =============================================================================
with tabs[1]:
    st.subheader("📥 Cargar Reporte Diario Manual (Excel)")
    uploaded_file = st.file_uploader("Adjunta el archivo Excel diario (ej. 28-07-2026.xlsx)", type=["xlsx"])

    if uploaded_file:
        summary, df_trans = parse_daily_excel(uploaded_file)
        if isinstance(df_trans, str):
            st.error(df_trans)
        else:
            st.success("✅ Archivo procesado correctamente.")
            col_f1, _ = st.columns([1, 2])
            with col_f1:
                fecha_final = st.date_input("Fecha del Cierre:", value=datetime.strptime(summary['fecha'], "%Y-%m-%d").date())
            fecha_str = fecha_final.strftime("%Y-%m-%d")

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.markdown(f'<div class="kpi-card kpi-green"><div class="kpi-label">💵 Efectivo</div><div class="kpi-value">{format_cop(summary["efectivo"])}</div></div>', unsafe_allow_html=True)
            c2.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">🟣 Nequi</div><div class="kpi-value">{format_cop(summary["nequi"])}</div></div>', unsafe_allow_html=True)
            c3.markdown(f'<div class="kpi-card kpi-rose"><div class="kpi-label">🔴 Daviplata</div><div class="kpi-value">{format_cop(summary["daviplata"])}</div></div>', unsafe_allow_html=True)
            c4.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">🏦 Banco</div><div class="kpi-value">{format_cop(summary["banco"])}</div></div>', unsafe_allow_html=True)
            c5.markdown(f'<div class="kpi-card kpi-green"><div class="kpi-label">💰 Total Día</div><div class="kpi-value">{format_cop(summary["total"])}</div></div>', unsafe_allow_html=True)

            st.write("")
            df_edited = st.data_editor(
                df_trans, num_rows="dynamic", use_container_width=True,
                column_config={"codigo": st.column_config.SelectboxColumn("Código Pago", options=[1, 2, 3, 4])}
            )

            if st.button("💾 Guardar e Integrar en la Caja Mensual", type="primary"):
                eff = float(sum(row['ingreso'] - row['gastos'] for _, row in df_edited.iterrows() if row['codigo'] == 1))
                dav = float(sum(row['ingreso'] - row['gastos'] for _, row in df_edited.iterrows() if row['codigo'] == 2))
                neq = float(sum(row['ingreso'] - row['gastos'] for _, row in df_edited.iterrows() if row['codigo'] == 3))
                ban = float(sum(row['ingreso'] - row['gastos'] for _, row in df_edited.iterrows() if row['codigo'] == 4))
                tot = eff + dav + neq + ban

                trans_payload = [
                    {
                        "fecha": fecha_str,
                        "concepto": str(row['concepto']),
                        "cantidad": int(row['cantidad']),
                        "codigo": int(row['codigo']),
                        "ingreso": float(row['ingreso']),
                        "gastos": float(row['gastos']),
                        "saldo": float(row['saldo'])
                    }
                    for _, row in df_edited.iterrows()
                ]

                with engine.begin() as conn:
                    if db_type == "postgres":
                        conn.execute(text("""
                            INSERT INTO cierres_diarios (fecha, efectivo, nequi, daviplata, banco, total, observaciones)
                            VALUES (:fecha, :efectivo, :nequi, :daviplata, :banco, :total, :obs)
                            ON CONFLICT (fecha) DO UPDATE SET
                                efectivo = EXCLUDED.efectivo,
                                nequi = EXCLUDED.nequi,
                                daviplata = EXCLUDED.daviplata,
                                banco = EXCLUDED.banco,
                                total = EXCLUDED.total,
                                observaciones = EXCLUDED.observaciones;
                        """), {"fecha": fecha_str, "efectivo": eff, "nequi": neq, "daviplata": dav, "banco": ban, "total": tot, "obs": f"Cargado desde {uploaded_file.name}"})
                    else:
                        conn.execute(text("INSERT OR REPLACE INTO cierres_diarios VALUES (:fecha, :efectivo, :nequi, :daviplata, :banco, :total, :obs)"),
                                     {"fecha": fecha_str, "efectivo": eff, "nequi": neq, "daviplata": dav, "banco": ban, "total": tot, "obs": f"Cargado desde {uploaded_file.name}"})

                    conn.execute(text("DELETE FROM transacciones_diarias WHERE fecha = :fecha"), {"fecha": fecha_str})
                    if trans_payload:
                        conn.execute(text("""
                            INSERT INTO transacciones_diarias (fecha, concepto, cantidad, codigo, ingreso, gastos, saldo)
                            VALUES (:fecha, :concepto, :cantidad, :codigo, :ingreso, :gastos, :saldo);
                        """), trans_payload)

                st.cache_data.clear()
                st.success(f"🎉 ¡Cierre del día {fecha_str} guardado al instante!")

# =============================================================================
# TAB 2: GASTOS MENSUALES Y BALANCE DE ARRASTRE
# =============================================================================
with tabs[2]:
    df_cierres_bal = load_cierres_diarios()
    df_gastos_all = load_gastos_ligeros()
    df_deudas_bal = load_cuentas_por_pagar()

    meses_bal = set([date.today().strftime('%Y-%m')])
    if not df_cierres_bal.empty:
        meses_bal.update(pd.to_datetime(df_cierres_bal['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if not df_gastos_all.empty:
        meses_bal.update(pd.to_datetime(df_gastos_all['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    meses_bal_sorted = sorted(list(meses_bal))

    col_b_hdr1, col_b_hdr2 = st.columns([2.5, 1])
    with col_b_hdr1:
        st.subheader("🏦 Estado de Ahorro y Balance General Acumulado")
    with col_b_hdr2:
        mes_balance_sel = st.selectbox("Mes de corte para balance:", meses_bal_sorted, index=len(meses_bal_sorted)-1, key="mes_corte_gastos")

    bal = calcular_resumen_balance_general(df_cierres_bal, df_gastos_all, df_deudas_bal, mes_corte=mes_balance_sel)

    b1, b2, b3, b4, b5 = st.columns(5)
    color_prev = "kpi-green" if bal['saldo_anterior'] >= 0 else "kpi-rose"
    b1.markdown(f'<div class="kpi-card {color_prev}"><div class="kpi-label">⏪ Arrastre Meses Previos</div><div class="kpi-value">{format_cop(bal["saldo_anterior"])}</div><div class="kpi-sub">Saldo antes de {mes_balance_sel}</div></div>', unsafe_allow_html=True)

    color_mes = "kpi-green" if bal['flujo_mes'] >= 0 else "kpi-rose"
    b2.markdown(f'<div class="kpi-card {color_mes}"><div class="kpi-label">📅 Balance Solo {mes_balance_sel}</div><div class="kpi-value">{format_cop(bal["flujo_mes"])}</div><div class="kpi-sub">Ing: {format_cop(bal["ingresos_mes"])} | Gas: {format_cop(bal["gastos_mes"])}</div></div>', unsafe_allow_html=True)

    b3.markdown(f'<div class="kpi-card kpi-teal"><div class="kpi-label">✨ Total Meses Positivos</div><div class="kpi-value">{format_cop(bal["total_meses_positivos_corte"])}</div><div class="kpi-sub">Suma de {bal["cant_meses_positivos_corte"]} mes(es) en verde</div></div>', unsafe_allow_html=True)

    color_acum = "kpi-blue" if bal['acumulado_al_cierre_mes'] >= 0 else "kpi-rose"
    b4.markdown(f'<div class="kpi-card {color_acum}"><div class="kpi-label">💰 Balance Global (Sin Deudas)</div><div class="kpi-value">{format_cop(bal["acumulado_al_cierre_mes"])}</div><div class="kpi-sub">Todos los meses (+ y -)</div></div>', unsafe_allow_html=True)

    color_neto_real = "kpi-purple" if bal['balance_neto_con_deudas'] >= 0 else "kpi-rose"
    b5.markdown(f'<div class="kpi-card {color_neto_real}"><div class="kpi-label">⚖️ Balance Neto Real</div><div class="kpi-value">{format_cop(bal["balance_neto_con_deudas"])}</div><div class="kpi-sub">Descontando deudas: -{format_cop(bal["deudas_pendientes_total"])}</div></div>', unsafe_allow_html=True)

    # Desglose rápido de meses positivos vs negativos sin cambiar de pestaña
    df_m_corte = bal["df_mensual"]
    if not df_m_corte.empty:
        df_m_corte = df_m_corte[df_m_corte['mes_año'] <= mes_balance_sel].copy()
        st.write("")
        with st.expander(f"📊 Ver desglose mes a mes hasta {mes_balance_sel} (Meses en positivo vs. negativo)"):
            rows_mini = []
            for _, rm in df_m_corte.iterrows():
                flujo_v = float(rm['Flujo_Mes'])
                es_pos = flujo_v > 0
                c_flujo = "#059669" if es_pos else "#e11d48"
                estado_txt = "✅ Positivo" if es_pos else "🔻 Negativo"
                rows_mini.append(
                    f'<tr>'
                    f'<td style="font-weight:700;">{rm["mes_año"]}</td>'
                    f'<td style="text-align:right;">{format_cop(rm["Ingresos"])}</td>'
                    f'<td style="text-align:right;">{format_cop(rm["Gastos"])}</td>'
                    f'<td style="text-align:right; font-weight:700; color:{c_flujo};">{format_cop(flujo_v)}</td>'
                    f'<td style="text-align:right; font-weight:800; color:#0d9488;">{format_cop(rm["Acum_Meses_Positivos"])}</td>'
                    f'<td style="text-align:center; font-size:12px;">{estado_txt}</td>'
                    f'</tr>'
                )
            html_mini = (
                '<div class="salexito-table-wrap"><table class="salexito-table">'
                '<thead><tr style="background-color:#0f172a; color:#ffffff;">'
                '<th>Mes</th>'
                '<th style="text-align:right;">Ingresos</th>'
                '<th style="text-align:right;">Gastos</th>'
                '<th style="text-align:right;">Resultado Mes</th>'
                '<th style="text-align:right;">Acumulado Solo Positivos</th>'
                '<th style="text-align:center;">Estado</th>'
                '</tr></thead><tbody>'
                + "".join(rows_mini) +
                '</tbody></table></div>'
            )
            st.markdown(html_mini, unsafe_allow_html=True)

    st.divider()
    st.subheader("💸 Registrar Gasto Mensual o Compra Grande")
    with st.form("form_gastos_clean", clear_on_submit=True):
        col_g1, col_g2, col_g3 = st.columns(3)
        with col_g1:
            fecha_gasto = st.date_input("Fecha:", value=date.today())
        with col_g2:
            categoria_gasto = st.selectbox("Categoría:", ["Arriendo", "Servicios (Agua/Luz/Gas)", "Internet/Teléfono", "Mercancía/Proveedores", "Pago Deuda/Terceros", "Otro"])
        with col_g3:
            monto_gasto = st.number_input(
                "Monto en Pesos ($):",
                min_value=0.0,
                step=1000.0,
                value=None,
                placeholder="Ej: 50000"
            )

        col_g4, col_g5 = st.columns([2, 2])
        with col_g4:
            concepto_gasto = st.text_input("Concepto / Proveedor:")
        with col_g5:
            uploaded_comprobante = st.file_uploader("📎 Adjuntar Comprobante (Opcional - Imagen o PDF):", type=["pdf", "png", "jpg", "jpeg", "webp"])

        submitted = st.form_submit_button("➕ Registrar Gasto Mensual", type="primary")

        if submitted and monto_gasto is not None and monto_gasto > 0 and concepto_gasto.strip():
            comprobante_json = encode_file_to_json(uploaded_comprobante)
            with engine.begin() as conn:
                conn.execute(text("""
                    INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria, comprobante)
                    VALUES (:fecha, :concepto, :monto, :categoria, :comprobante);
                """), {
                    "fecha": fecha_gasto.strftime("%Y-%m-%d"),
                    "concepto": concepto_gasto.upper().strip(),
                    "monto": -abs(float(monto_gasto)),
                    "categoria": categoria_gasto,
                    "comprobante": comprobante_json
                })
            st.cache_data.clear()
            st.success(f"✅ Gasto '{concepto_gasto}' registrado exitosamente.")
            st.rerun()

    st.divider()

    @fragment_decorator
    def render_gastos_editor_y_visor():
        df_g_local = load_gastos_ligeros()
        st.subheader("✏️ Edición Rápida, Filtros y Comprobantes de Gastos")

        if df_g_local.empty:
            st.info("No hay gastos registrados todavía.")
            return

        df_gastos_display = df_g_local.copy()
        df_gastos_display['tiene_comprobante_str'] = df_gastos_display['tiene_comprobante'].map({1: "📎 Sí", 0: "❌ No"})
        df_gastos_display['fecha_dt'] = pd.to_datetime(df_gastos_display['fecha'], errors='coerce')

        hoy = date.today()
        primer_dia_mes = hoy.replace(day=1)

        col_flt1, col_flt2, col_flt3 = st.columns([1.5, 2, 1.5])
        with col_flt1:
            cats_list = ["Todas"] + sorted([str(c) for c in df_gastos_display['categoria'].unique() if pd.notna(c)])
            cat_filtro = st.selectbox("🔍 Filtrar por Categoría:", cats_list, key="filtro_cat_gastos")

        with col_flt2:
            rango_fechas = st.date_input(
                "📅 Rango de Fechas (Inicio - Fin):",
                value=(primer_dia_mes, hoy),
                key="filtro_fechas_gastos"
            )

        df_gastos_filtrado = df_gastos_display.copy()
        if cat_filtro != "Todas":
            df_gastos_filtrado = df_gastos_filtrado[df_gastos_filtrado['categoria'] == cat_filtro]

        if isinstance(rango_fechas, (tuple, list)) and len(rango_fechas) == 2:
            f_inicio, f_fin = rango_fechas[0], rango_fechas[1]
            df_gastos_filtrado = df_gastos_filtrado[
                (df_gastos_filtrado['fecha_dt'].dt.date >= f_inicio) &
                (df_gastos_filtrado['fecha_dt'].dt.date <= f_fin)
            ]
        elif isinstance(rango_fechas, (tuple, list)) and len(rango_fechas) == 1:
            f_inicio = rango_fechas[0]
            df_gastos_filtrado = df_gastos_filtrado[df_gastos_filtrado['fecha_dt'].dt.date >= f_inicio]

        tot_filtrado = df_gastos_filtrado['monto'].abs().sum() if not df_gastos_filtrado.empty else 0.0

        with col_flt3:
            st.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">💰 Total Filtrado</div><div class="kpi-value">{format_cop(tot_filtrado)}</div></div>', unsafe_allow_html=True)

        st.write("")
        df_gastos_edited = st.data_editor(
            df_gastos_filtrado[['id', 'fecha', 'concepto', 'monto', 'categoria', 'tiene_comprobante_str']],
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "id": st.column_config.NumberColumn("ID", disabled=True),
                "fecha": st.column_config.TextColumn("Fecha (AAAA-MM-DD)", required=True),
                "concepto": st.column_config.TextColumn("Concepto / Proveedor", required=True),
                "monto": st.column_config.NumberColumn("Monto ($)", format="$%d", required=True),
                "categoria": st.column_config.SelectboxColumn("Categoría", options=["Arriendo", "Servicios (Agua/Luz/Gas)", "Internet/Teléfono", "Mercancía/Proveedores", "Pago Deuda/Terceros", "Otro"], required=True),
                "tiene_comprobante_str": st.column_config.TextColumn("Comprobante", disabled=True)
            },
            key="gastos_editor_table"
        )

        col_e1, col_e2 = st.columns([1.2, 2])
        with col_e1:
            if st.button("💾 Guardar Cambios en Gastos", type="primary", use_container_width=True):
                original_ids = set(df_gastos_filtrado['id'].dropna().astype(int).tolist())
                edited_ids = set(df_gastos_edited['id'].dropna().astype(int).tolist())
                gastos_eliminados = [{"id": int(x)} for x in (original_ids - edited_ids)]

                updates_list = []
                inserts_list = []
                for _, r in df_gastos_edited.iterrows():
                    g_id = r['id']
                    m_val = float(r['monto']) if pd.notna(r['monto']) else 0.0
                    if m_val > 0:
                        m_val = -m_val

                    if pd.notna(g_id):
                        updates_list.append({
                            "fecha": str(r['fecha']).strip(),
                            "concepto": str(r['concepto']).upper().strip(),
                            "monto": m_val,
                            "categoria": str(r['categoria']).strip(),
                            "id": int(g_id)
                        })
                    else:
                        inserts_list.append({
                            "fecha": str(r['fecha']).strip(),
                            "concepto": str(r['concepto']).upper().strip(),
                            "monto": m_val,
                            "categoria": str(r['categoria']).strip()
                        })

                with engine.begin() as conn:
                    if gastos_eliminados:
                        conn.execute(text("DELETE FROM gastos_mensuales WHERE id = :id;"), gastos_eliminados)
                    if updates_list:
                        conn.execute(text("""
                            UPDATE gastos_mensuales
                            SET fecha = :fecha, concepto = :concepto, monto = :monto, categoria = :categoria
                            WHERE id = :id;
                        """), updates_list)
                    if inserts_list:
                        conn.execute(text("""
                            INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria)
                            VALUES (:fecha, :concepto, :monto, :categoria);
                        """), inserts_list)

                st.cache_data.clear()
                st.success("✅ ¡Gastos actualizados al instante!")
                st.rerun()

        with col_e2:
            with st.expander("🖼️ Ver, Descargar o Adjuntar Comprobantes"):
                df_con_comp = df_g_local[df_g_local['tiene_comprobante'] == 1]
                if not df_con_comp.empty:
                    options_dict = {f"[{r['fecha']}] {r['concepto']} ({format_cop(abs(r['monto']))})": int(r['id']) for _, r in df_con_comp.iterrows()}
                    selected_label = st.selectbox("Ver comprobante adjunto:", list(options_dict.keys()), key="ver_comp_sel")
                    selected_id = options_dict[selected_label]
                    raw_comp_str = load_single_comprobante(selected_id)
                    file_info = decode_comprobante_json(raw_comp_str)
                    if file_info:
                        st.download_button(
                            label=f"⬇️ Descargar {file_info['name']}",
                            data=file_info['bytes'],
                            file_name=file_info['name'],
                            mime=file_info['type']
                        )
                        if file_info['type'].startswith("image/"):
                            st.image(file_info['bytes'], caption=file_info['name'], use_container_width=True)

                st.markdown("---")
                options_edit = {f"[{r['fecha']}] {r['concepto']} ({format_cop(abs(r['monto']))})": int(r['id']) for _, r in df_g_local.iterrows()}
                selected_edit_label = st.selectbox("Adjuntar/reemplazar comprobante a gasto:", list(options_edit.keys()), key="adj_comp_sel")
                new_file = st.file_uploader("Archivo comprobante:", type=["pdf", "png", "jpg", "jpeg", "webp"], key="edit_uploader")
                if st.button("📎 Guardar Comprobante"):
                    if new_file:
                        new_json = encode_file_to_json(new_file)
                        with engine.begin() as conn:
                            conn.execute(text("UPDATE gastos_mensuales SET comprobante = :comp WHERE id = :id;"), {"comp": new_json, "id": options_edit[selected_edit_label]})
                        st.cache_data.clear()
                        st.success("✅ Comprobante guardado.")
                        st.rerun()

    render_gastos_editor_y_visor()

# =============================================================================
# TAB 3: PRESUPUESTOS
# =============================================================================
with tabs[3]:
    st.subheader("📋 Presupuesto de Gastos Mensuales")
    df_pres_all = load_presupuestos_all()
    df_cierres_aux = load_cierres_diarios()

    meses_disponibles = []
    if not df_cierres_aux.empty and 'fecha' in df_cierres_aux.columns:
        df_cierres_aux['mes_año'] = pd.to_datetime(df_cierres_aux['fecha']).dt.strftime('%Y-%m')
        meses_disponibles = list(df_cierres_aux['mes_año'].unique())

    mes_actual_str = date.today().strftime('%Y-%m')
    if mes_actual_str not in meses_disponibles:
        meses_disponibles.append(mes_actual_str)

    if not df_pres_all.empty and 'mes' in df_pres_all.columns:
        for m in df_pres_all['mes'].unique():
            if m and str(m) not in meses_disponibles:
                meses_disponibles.append(str(m))

    col_p1, col_p2 = st.columns([1.2, 1])
    with col_p1:
        mes_pres_sel = st.selectbox("Selecciona el Mes del Presupuesto:", sorted(meses_disponibles, reverse=True), key="sb_mes_presupuesto")

    df_pres_mes = df_pres_all[df_pres_all['mes'] == mes_pres_sel].copy() if (not df_pres_all.empty and 'mes' in df_pres_all.columns) else pd.DataFrame()

    if df_pres_mes.empty or 'concepto' not in df_pres_mes.columns:
        default_concepts = ["Renta", "Servicios", "Internet", "Abono deuda 5,5M Ana", "Pago Juancho", "Pago Ana", "Mercancia", "Fotocopiadora abono"]
        df_pres_input = pd.DataFrame({
            "concepto": default_concepts,
            "valor_inicial": [0.0] * len(default_concepts),
            "valor_final": [0.0] * len(default_concepts)
        })
    else:
        df_pres_input = df_pres_mes[['concepto', 'valor_inicial', 'valor_final']].copy()

    df_pres_edited = st.data_editor(
        df_pres_input,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "concepto": st.column_config.TextColumn("Concepto / Rubro", required=True),
            "valor_inicial": st.column_config.NumberColumn("Valor Inicial ($)", format="$%d", min_value=0.0, default=0.0),
            "valor_final": st.column_config.NumberColumn("Valor Final ($)", format="$%d", min_value=0.0, default=0.0)
        },
        key="presupuesto_data_editor"
    )

    tot_pres_inicial = float(df_pres_edited['valor_inicial'].sum()) if not df_pres_edited.empty else 0.0
    tot_pres_final = float(df_pres_edited['valor_final'].sum()) if not df_pres_edited.empty else 0.0
    tot_pres_diff = tot_pres_final - tot_pres_inicial

    col_btn1, _ = st.columns([1, 1])
    with col_btn1:
        if st.button("💾 Guardar Presupuesto del Mes", type="primary"):
            pres_payload = []
            for _, r in df_pres_edited.iterrows():
                c_nom = str(r['concepto']).strip()
                if c_nom:
                    pres_payload.append({
                        "mes": mes_pres_sel,
                        "concepto": c_nom,
                        "valor_inicial": float(r['valor_inicial']) if pd.notna(r['valor_inicial']) else 0.0,
                        "valor_final": float(r['valor_final']) if pd.notna(r['valor_final']) else 0.0
                    })
            with engine.begin() as conn:
                conn.execute(text("DELETE FROM presupuestos_mensuales WHERE mes = :mes"), {"mes": mes_pres_sel})
                if pres_payload:
                    conn.execute(text("""
                        INSERT INTO presupuestos_mensuales (mes, concepto, valor_inicial, valor_final)
                        VALUES (:mes, :concepto, :valor_inicial, :valor_final);
                    """), pres_payload)
            st.cache_data.clear()
            st.success(f"✅ ¡Presupuesto para {mes_pres_sel} guardado!")
            st.rerun()

    with col_p2:
        st.write("")
        pdf_pres_bytes = generate_pdf_presupuesto(mes_pres_sel, df_pres_edited, tot_pres_inicial, tot_pres_final, tot_pres_diff)
        st.download_button(
            label="📄 Descargar Presupuesto en PDF",
            data=pdf_pres_bytes,
            file_name=f"Presupuesto_Salexito_{mes_pres_sel}.pdf",
            mime="application/pdf"
        )

    st.divider()
    p1, p2, p3 = st.columns(3)
    p1.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">📌 Total Presupuestado</div><div class="kpi-value">{format_cop(tot_pres_inicial)}</div></div>', unsafe_allow_html=True)
    p2.markdown(f'<div class="kpi-card kpi-green"><div class="kpi-label">🎯 Total Ejecutado</div><div class="kpi-value">{format_cop(tot_pres_final)}</div></div>', unsafe_allow_html=True)
    p3.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">📊 Diferencia / Variación</div><div class="kpi-value">{format_cop(tot_pres_diff)}</div></div>', unsafe_allow_html=True)

# =============================================================================
# TAB 4: MÉTRICAS Y BALANCE GENERAL INTEGRADO
# =============================================================================
with tabs[4]:
    st.subheader("📈 Balance General, Solvencia y Analítica del Negocio")

    df_cierres_m = load_cierres_diarios()
    df_gastos_m = load_gastos_ligeros()
    df_deudas_m = load_cuentas_por_pagar()

    bal_global = calcular_resumen_balance_general(df_cierres_m, df_gastos_m, df_deudas_m)

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">📥 Ingresos Históricos</div><div class="kpi-value">{format_cop(bal_global["ingresos_totales"])}</div><div class="kpi-sub">Gastos: {format_cop(bal_global["gastos_totales"])}</div></div>', unsafe_allow_html=True)
    m2.markdown(f'<div class="kpi-card kpi-teal"><div class="kpi-label">✨ Acum. Meses Positivos</div><div class="kpi-value">{format_cop(bal_global["total_meses_positivos_global"])}</div><div class="kpi-sub">{bal_global["cant_meses_positivos_global"]} mes(es) en positivo</div></div>', unsafe_allow_html=True)

    c_bruto = "kpi-green" if bal_global['balance_bruto_total'] >= 0 else "kpi-rose"
    m3.markdown(f'<div class="kpi-card {c_bruto}"><div class="kpi-label">🏦 Balance Sin Deudas</div><div class="kpi-value">{format_cop(bal_global["balance_bruto_total"])}</div><div class="kpi-sub">Arrastre neto (+ y -)</div></div>', unsafe_allow_html=True)
    m4.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">⏳ Deudas Pendientes</div><div class="kpi-value">{format_cop(bal_global["deudas_pendientes_total"])}</div><div class="kpi-sub">Saldo por pagar</div></div>', unsafe_allow_html=True)

    c_neto = "kpi-purple" if bal_global['balance_neto_con_deudas'] >= 0 else "kpi-rose"
    m5.markdown(f'<div class="kpi-card {c_neto}"><div class="kpi-label">💎 Balance Neto Real</div><div class="kpi-value">{format_cop(bal_global["balance_neto_con_deudas"])}</div><div class="kpi-sub">Balance global - Deudas</div></div>', unsafe_allow_html=True)

    st.write("")

    df_flujo = bal_global["df_mensual"]
    if not df_flujo.empty:
        st.markdown("#### 🧾 Histórico Mensual: Ganancias por Mes vs. Balance Acumulado")
        rows_flujo = []
        for _, r in df_flujo.iterrows():
            c_f = "#059669" if r['Flujo_Mes'] >= 0 else "#e11d48"
            c_a = "#0284c7" if r['Ahorro_Acumulado_Global'] >= 0 else "#e11d48"
            signo = "+" if r['Flujo_Mes'] > 0 else ""
            rows_flujo.append(
                f'<tr>'
                f'<td style="font-weight:700;">{r["mes_año"]}</td>'
                f'<td style="text-align:right;">{format_cop(r["Ingresos"])}</td>'
                f'<td style="text-align:right;">{format_cop(r["Gastos"])}</td>'
                f'<td style="text-align:right; font-weight:700; color:{c_f};">{signo}{format_cop(r["Flujo_Mes"])}</td>'
                f'<td style="text-align:right; font-weight:800; color:#0d9488;">{format_cop(r["Acum_Meses_Positivos"])}</td>'
                f'<td style="text-align:right; font-weight:800; color:{c_a};">{format_cop(r["Ahorro_Acumulado_Global"])}</td>'
                f'</tr>'
            )

        html_flujo = (
            '<div class="salexito-table-wrap"><table class="salexito-table">'
            '<thead><tr style="background-color:#0f172a; color:#ffffff;">'
            '<th>Mes</th>'
            '<th style="text-align:right;">Ingresos Caja</th>'
            '<th style="text-align:right;">Gastos Mes</th>'
            '<th style="text-align:right;">Resultado del Mes (+/-)</th>'
            '<th style="text-align:right;">Acum. Solo Meses Positivos</th>'
            '<th style="text-align:right;">Balance Acumulado Global</th>'
            '</tr></thead><tbody>'
            + "".join(rows_flujo) +
            '</tbody></table></div>'
        )
        st.markdown(html_flujo, unsafe_allow_html=True)

        st.divider()

        col_g_left, col_g_right = st.columns([1.4, 1])
        with col_g_left:
            st.markdown("#### 📊 Evolución Mensual: Ingresos, Gastos y Acumulado Positivo")
            fig_evo = go.Figure()
            fig_evo.add_trace(go.Bar(x=df_flujo['mes_año'], y=df_flujo['Ingresos'], name='Ingresos', marker_color='#10b981'))
            fig_evo.add_trace(go.Bar(x=df_flujo['mes_año'], y=df_flujo['Gastos'], name='Gastos', marker_color='#f43f5e'))
            fig_evo.add_trace(go.Scatter(x=df_flujo['mes_año'], y=df_flujo['Acum_Meses_Positivos'], name='Acum. Meses Positivos', mode='lines+markers', line=dict(color='#0d9488', width=3)))
            fig_evo.update_layout(
                barmode='group', plot_bgcolor='white', paper_bgcolor='white',
                font=dict(color='#0f172a'), margin=dict(l=10, r=10, t=25, b=10),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
            )
            st.plotly_chart(fig_evo, use_container_width=True)

        with col_g_right:
            st.markdown("#### 🍩 Distribución de Gastos por Categoría")
            if not df_gastos_m.empty:
                df_cat_sum = df_gastos_m.assign(monto_abs=df_gastos_m['monto'].abs()).groupby('categoria')['monto_abs'].sum().reset_index()
                fig_pie = px.pie(df_cat_sum, values='monto_abs', names='categoria', hole=0.45, color_discrete_sequence=px.colors.qualitative.Set2)
                fig_pie.update_layout(plot_bgcolor='white', paper_bgcolor='white', font=dict(color='#0f172a'), margin=dict(l=10, r=10, t=25, b=10))
                st.plotly_chart(fig_pie, use_container_width=True)
            else:
                st.info("Sin gastos registrados para categorizar.")

        if not df_cierres_m.empty:
            st.divider()
            c_tmp = df_cierres_m.copy()
            c_tmp['mes'] = pd.to_datetime(c_tmp['fecha'], errors='coerce').dt.strftime('%Y-%m')
            meses_m_disp = sorted(c_tmp['mes'].dropna().unique())
            mes_sel_graf = st.selectbox("📅 Ver Facturación Día a Día del Mes:", meses_m_disp, index=len(meses_m_disp)-1, key="metricas_mes_diario")
            df_c_graf = c_tmp[c_tmp['mes'] == mes_sel_graf].copy()
            prom_dia = df_c_graf['total'].mean() if not df_c_graf.empty else 0.0

            fig_bar = px.bar(
                df_c_graf, x="fecha", y="total", text_auto='.2s',
                title=f"Facturación Diaria ({mes_sel_graf}) • Promedio Diario: {format_cop(prom_dia)}",
                labels={"fecha": "Día", "total": "Facturación ($)"},
                color_discrete_sequence=['#10b981']
            )
            if prom_dia > 0:
                fig_bar.add_hline(y=prom_dia, line_dash="dash", line_color="#0284c7", annotation_text="Promedio")
            fig_bar.update_layout(plot_bgcolor='white', paper_bgcolor='white', font=dict(color='#0f172a'), yaxis=dict(showgrid=True, gridcolor='#f1f5f9'))
            st.plotly_chart(fig_bar, use_container_width=True)

    st.divider()
    st.markdown("#### 📓 Estado de Cuentas por Pagar Activas")
    if not df_deudas_m.empty:
        df_d_pend = df_deudas_m[df_deudas_m['estado'] != 'Saldada'].copy()
        if not df_d_pend.empty:
            df_d_pend['monto_total'] = df_d_pend['monto_total'].astype(float)
            df_d_pend['monto_abonado'] = df_d_pend['monto_abonado'].astype(float)
            df_d_pend['Pendiente'] = (df_d_pend['monto_total'] - df_d_pend['monto_abonado']).clip(lower=0)

            fig_deudas = px.bar(
                df_d_pend,
                x="concepto",
                y=["monto_abonado", "Pendiente"],
                title="Deudas Pendientes: Pagado vs. Saldo Restante",
                labels={"value": "Monto ($)", "concepto": "Acreedor / Concepto", "variable": "Estado"},
                color_discrete_map={"monto_abonado": "#10b981", "Pendiente": "#f43f5e"}
            )
            fig_deudas.update_layout(plot_bgcolor='white', paper_bgcolor='white', font=dict(color='#0f172a'))
            st.plotly_chart(fig_deudas, use_container_width=True)
        else:
            st.success("🎉 ¡Excelente! No tienes deudas pendientes por pagar.")
    else:
        st.info("No hay deudas registradas.")

# =============================================================================
# TAB 5: EDICIÓN / HISTÓRICO DE CIERRES
# =============================================================================
with tabs[5]:
    st.subheader("⚙️ Edición Rápida de Cierres Diarios e Ingresos")
    st.write("Modifica directamente cualquier cierre diario si hubo un error en fecha, efectivo, Nequi, Daviplata o Banco.")

    df_all = load_cierres_diarios().sort_values(by="fecha", ascending=False)

    if not df_all.empty:
        df_edit_hist = st.data_editor(
            df_all[['fecha', 'efectivo', 'nequi', 'daviplata', 'banco', 'total', 'observaciones']],
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "fecha": st.column_config.TextColumn("Fecha (AAAA-MM-DD)", required=True),
                "efectivo": st.column_config.NumberColumn("Efectivo ($)", format="$%d"),
                "nequi": st.column_config.NumberColumn("Nequi ($)", format="$%d"),
                "daviplata": st.column_config.NumberColumn("Daviplata ($)", format="$%d"),
                "banco": st.column_config.NumberColumn("Banco ($)", format="$%d"),
                "total": st.column_config.NumberColumn("Total ($)", format="$%d", disabled=True),
                "observaciones": st.column_config.TextColumn("Observaciones")
            },
            key="historico_editor"
        )

        if st.button("💾 Guardar Cambios en Cierres Diarios", type="primary"):
            cierres_payload = []
            for _, r in df_edit_hist.iterrows():
                if pd.notna(r['fecha']) and str(r['fecha']).strip():
                    eff = float(r['efectivo']) if pd.notna(r['efectivo']) else 0.0
                    neq = float(r['nequi']) if pd.notna(r['nequi']) else 0.0
                    dav = float(r['daviplata']) if pd.notna(r['daviplata']) else 0.0
                    ban = float(r['banco']) if pd.notna(r['banco']) else 0.0
                    tot = eff + neq + dav + ban
                    cierres_payload.append({
                        "fecha": str(r['fecha']).strip(),
                        "efectivo": eff,
                        "nequi": neq,
                        "daviplata": dav,
                        "banco": ban,
                        "total": tot,
                        "obs": str(r['observaciones']) if pd.notna(r['observaciones']) else ''
                    })

            with engine.begin() as conn:
                conn.execute(text("DELETE FROM cierres_diarios;"))
                if cierres_payload:
                    conn.execute(text("""
                        INSERT INTO cierres_diarios (fecha, efectivo, nequi, daviplata, banco, total, observaciones)
                        VALUES (:fecha, :efectivo, :nequi, :daviplata, :banco, :total, :obs);
                    """), cierres_payload)

            st.cache_data.clear()
            st.success("✅ ¡Cierres de caja actualizados al instante!")
            st.rerun()

# =============================================================================
# TAB 6: CUENTAS POR PAGAR (FILTROS AVANZADOS, PDF FILTRADO Y ZERO DUPLICADOS)
# =============================================================================
with tabs[6]:
    st.subheader("📓 Control de Cuentas por Pagar (Deudas)")

    with st.expander("➕ Registrar Nueva Deuda"):
        with st.form("form_nueva_deuda", clear_on_submit=True):
            c_d1, c_d2, c_d3 = st.columns(3)
            with c_d1:
                mes_origen = st.text_input("Mes de Origen (Ej: 2026-12):", value=date.today().strftime('%Y-%m'))
            with c_d2:
                concepto_deuda = st.text_input("Concepto / A quién se le debe:")
            with c_d3:
                monto_total_deuda = st.number_input("Monto Total ($):", min_value=0.0, step=1000.0, format="%d", value=None)

            if st.form_submit_button("💾 Guardar Deuda", type="primary"):
                if concepto_deuda and concepto_deuda.strip() and monto_total_deuda is not None and monto_total_deuda > 0:
                    with engine.begin() as conn:
                        if db_type == "postgres":
                            conn.execute(text("SET search_path TO public;"))
                        conn.execute(text("""
                            INSERT INTO cuentas_por_pagar (mes_origen, concepto, monto_total, monto_abonado, estado, historial_pagos)
                            VALUES (:mes, :concepto, :monto, 0, 'Pendiente', '')
                        """), {
                            "mes": str(mes_origen).strip(),
                            "concepto": str(concepto_deuda).upper().strip(),
                            "monto": float(monto_total_deuda)
                        })
                    st.cache_data.clear()
                    st.success("✅ Deuda registrada correctamente.")
                    st.rerun()

    df_deudas = load_cuentas_por_pagar()

    if df_deudas.empty:
        st.info("No hay deudas registradas todavía.")
    else:
        df_pendientes = df_deudas[df_deudas['estado'] != 'Saldada'].copy()

        if not df_pendientes.empty:
            st.markdown("##### 💸 Registrar Abono a Deuda Activa")
            opciones_selector = []
            pendientes_records = df_pendientes.to_dict('records')
            for r in pendientes_records:
                falta = max(0.0, float(r['monto_total']) - float(r['monto_abonado']))
                opciones_selector.append(f"[{r['mes_origen']}] {r['concepto']} — Falta: {format_cop(falta)}")

            with st.form("form_registro_abono", clear_on_submit=True):
                col_ab1, col_ab2 = st.columns([2, 1])
                with col_ab1:
                    deuda_sel = st.selectbox("Selecciona la deuda a abonar:", opciones_selector)
                    col_ab_in1, col_ab_in2 = st.columns(2)
                    with col_ab_in1:
                        monto_abono = st.number_input("Monto a abonar ($):", min_value=0.0, step=1000.0, format="%d", value=None)
                    with col_ab_in2:
                        fecha_abono = st.date_input("Fecha del abono (Salida de caja):", value=date.today())

                with col_ab2:
                    st.write("")
                    st.write("")
                    submit_abono = st.form_submit_button("💸 Aplicar Abono", type="primary", use_container_width=True)

                if submit_abono and monto_abono is not None and monto_abono > 0:
                    idx_sel = opciones_selector.index(deuda_sel)
                    deuda_actual = pendientes_records[idx_sel]

                    deuda_id = int(deuda_actual['id'])
                    deuda_total = float(deuda_actual['monto_total'])
                    fecha_str = fecha_abono.strftime("%Y-%m-%d")
                    monto_val = float(monto_abono)

                    pagos_existentes = parse_historial_pagos(deuda_actual.get('historial_pagos', ''))
                    clave_nueva = (fecha_str, round(monto_val, 2))

                    if clave_nueva in {(f, round(m, 2)) for f, m in pagos_existentes}:
                        st.warning(f"⚠️ Ya existe un abono registrado el {fecha_str} por {format_cop(monto_val)} para esta deuda. No se duplicó.")
                    else:
                        pagos_existentes.append((fecha_str, monto_val))
                        pagos_existentes.sort(key=lambda x: x[0])

                        nuevo_historial = format_historial_pagos(pagos_existentes)
                        nuevo_abonado = float(sum(m for _, m in pagos_existentes))
                        nuevo_estado = "Saldada" if nuevo_abonado >= (deuda_total - 0.01) else "Pendiente"

                        concepto_gasto = f"Abono a deuda: {str(deuda_actual['concepto']).strip()} (Origen: {str(deuda_actual['mes_origen']).strip()})"

                        with engine.begin() as conn:
                            if db_type == "postgres":
                                conn.execute(text("SET search_path TO public;"))

                            conn.execute(text("""
                                UPDATE cuentas_por_pagar
                                SET monto_abonado = :abonado, estado = :estado, historial_pagos = :hist, fecha_ultimo_abono = :f_ult
                                WHERE id = :id
                            """), {
                                "abonado": nuevo_abonado,
                                "estado": nuevo_estado,
                                "hist": nuevo_historial,
                                "f_ult": fecha_str,
                                "id": deuda_id
                            })

                            conn.execute(text("""
                                INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria)
                                VALUES (:fecha, :concepto, :monto, 'Pago Deuda/Terceros');
                            """), {
                                "fecha": fecha_str,
                                "concepto": concepto_gasto,
                                "monto": -abs(monto_val)
                            })

                        st.cache_data.clear()
                        st.success("✅ Abono aplicado y sincronizado con Gastos Mensuales.")
                        st.rerun()

        st.divider()

        @fragment_decorator
        def render_explorador_deudas():
            df_d_base = load_cuentas_por_pagar()
            st.markdown("##### 🔍 Explorador y Filtros de Cuentas por Pagar")

            meses_deudas = ["Todos"] + sorted([str(m) for m in df_d_base['mes_origen'].dropna().unique() if str(m).strip()], reverse=True)

            f_col1, f_col2, f_col3, f_col4 = st.columns([1.2, 1.2, 1.6, 1.2])
            with f_col1:
                filtro_mes_d = st.selectbox("📅 Mes de Origen:", meses_deudas, key="filtro_deudas_mes")
            with f_col2:
                filtro_estado_d = st.selectbox("📌 Estado:", ["Todas", "Pendiente", "Saldada"], key="filtro_deudas_estado")
            with f_col3:
                filtro_texto_d = st.text_input("🔎 Buscar Concepto:", placeholder="Ej: Ana, Fotocopiadora...", key="filtro_deudas_txt")

            df_filtrado = df_d_base.copy()
            if filtro_mes_d != "Todos":
                df_filtrado = df_filtrado[df_filtrado['mes_origen'].astype(str).str.strip() == filtro_mes_d]
            if filtro_estado_d != "Todas":
                df_filtrado = df_filtrado[df_filtrado['estado'].astype(str).str.strip() == filtro_estado_d]
            if filtro_texto_d.strip():
                df_filtrado = df_filtrado[df_filtrado['concepto'].astype(str).str.contains(filtro_texto_d.strip(), case=False, na=False)]

            filtro_etiqueta = f"Mes: {filtro_mes_d} | Estado: {filtro_estado_d}" + (f" | Búsqueda: '{filtro_texto_d.strip()}'" if filtro_texto_d.strip() else "")

            with f_col4:
                st.write("")
                if not df_filtrado.empty:
                    pdf_filtrado_bytes = generate_pdf_deudas(df_filtrado, filtro_desc=filtro_etiqueta)
                    nombre_pdf = f"Deudas_{filtro_mes_d}_{filtro_estado_d}.pdf".replace(" ", "_")
                    st.download_button(
                        label="📄 Exportar Filtro PDF",
                        data=pdf_filtrado_bytes,
                        file_name=nombre_pdf,
                        mime="application/pdf",
                        use_container_width=True
                    )

            if df_filtrado.empty:
                st.warning("No se encontraron deudas con los filtros seleccionados.")
                return

            tot_f_global = float(df_filtrado['monto_total'].astype(float).sum())
            tot_f_abonado = float(df_filtrado['monto_abonado'].astype(float).sum())
            tot_f_pendiente = max(0.0, tot_f_global - tot_f_abonado)
            pct_pagado = (tot_f_abonado / tot_f_global * 100.0) if tot_f_global > 0 else 100.0

            d1, d2, d3, d4 = st.columns(4)
            d1.markdown(f'<div class="kpi-card kpi-blue"><div class="kpi-label">📋 Total Filtrado</div><div class="kpi-value">{format_cop(tot_f_global)}</div><div class="kpi-sub">{len(df_filtrado)} obligación(es)</div></div>', unsafe_allow_html=True)
            d2.markdown(f'<div class="kpi-card kpi-green"><div class="kpi-label">✅ Total Abonado</div><div class="kpi-value">{format_cop(tot_f_abonado)}</div><div class="kpi-sub">Avance: {pct_pagado:.1f}%</div></div>', unsafe_allow_html=True)
            d3.markdown(f'<div class="kpi-card kpi-rose"><div class="kpi-label">⏳ Saldo Pendiente</div><div class="kpi-value">{format_cop(tot_f_pendiente)}</div><div class="kpi-sub">Por pagar según filtro</div></div>', unsafe_allow_html=True)
            d4.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">📊 Progreso Pago</div><div class="kpi-value">{pct_pagado:.1f}%</div><div class="kpi-sub">{filtro_mes_d} • {filtro_estado_d}</div></div>', unsafe_allow_html=True)

            st.write("")

            rows_deudas = []
            for _, r in df_filtrado.iterrows():
                tot = float(r['monto_total'])
                abo = float(r['monto_abonado'])
                pen = max(0.0, tot - abo)
                pagos_list = parse_historial_pagos(r.get('historial_pagos', ''))
                if pagos_list:
                    hist_badges = " ".join([
                        f'<span style="display:inline-block; background:#f1f5f9; border:1px solid #cbd5e1; border-radius:6px; padding:2px 7px; margin:2px 2px 2px 0; font-size:12px;">{f}: <b>{format_cop(m)}</b></span>'
                        for f, m in pagos_list
                    ])
                else:
                    hist_badges = '<span style="color:#94a3b8; font-size:12px;">Sin abonos</span>'

                es_saldada = str(r['estado']).strip() == 'Saldada'
                badge_bg = "#dcfce7" if es_saldada else "#ffe4e6"
                badge_fg = "#15803d" if es_saldada else "#be123c"
                estado_badge = f'<span style="background-color:{badge_bg}; color:{badge_fg}; font-weight:700; padding:4px 10px; border-radius:999px; font-size:12px;">{r["estado"]}</span>'

                rows_deudas.append(
                    f'<tr>'
                    f'<td style="font-weight:700; white-space:nowrap;">{r["mes_origen"]}</td>'
                    f'<td style="font-weight:600;">{r["concepto"]}</td>'
                    f'<td style="text-align:right;">{format_cop(tot)}</td>'
                    f'<td style="text-align:right; color:#059669; font-weight:600;">{format_cop(abo)}</td>'
                    f'<td style="text-align:right; font-weight:800; color:#be123c;">{format_cop(pen)}</td>'
                    f'<td>{hist_badges}</td>'
                    f'<td style="text-align:center;">{estado_badge}</td>'
                    f'</tr>'
                )

            html_deudas = (
                '<div class="salexito-table-wrap"><table class="salexito-table">'
                '<thead><tr style="background-color:#0284c7; color:#ffffff;">'
                '<th>Mes</th>'
                '<th>Concepto</th>'
                '<th style="text-align:right;">Monto Total</th>'
                '<th style="text-align:right;">Abonado</th>'
                '<th style="text-align:right;">Pendiente</th>'
                '<th>Historial de Abonos</th>'
                '<th style="text-align:center;">Estado</th>'
                '</tr></thead><tbody>'
                + "".join(rows_deudas) +
                f'<tr style="background-color:#f0f9ff; color:#0369a1; font-weight:800;">'
                f'<td colspan="2">TOTALES DE LA SELECCIÓN</td>'
                f'<td style="text-align:right;">{format_cop(tot_f_global)}</td>'
                f'<td style="text-align:right; color:#059669;">{format_cop(tot_f_abonado)}</td>'
                f'<td style="text-align:right; color:#be123c;">{format_cop(tot_f_pendiente)}</td>'
                f'<td colspan="2"></td>'
                f'</tr></tbody></table></div>'
            )

            st.markdown(html_deudas, unsafe_allow_html=True)

        render_explorador_deudas()

        st.write("")
        with st.expander("✏️ Modo Edición de Deudas (Corregir montos, fechas o eliminar abonos)"):
            st.info("💡 **Sincronización Inteligente:** Al guardar, el sistema depura automáticamente cualquier abono repetido en la misma fecha y valor, recalcula el saldo y actualiza tus Gastos Mensuales en un solo lote.")

            df_editor_deudas = st.data_editor(
                df_deudas[['id', 'mes_origen', 'concepto', 'monto_total', 'monto_abonado', 'historial_pagos', 'estado']],
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "id": st.column_config.NumberColumn("ID", disabled=True),
                    "mes_origen": st.column_config.TextColumn("Mes Origen", required=True),
                    "concepto": st.column_config.TextColumn("Concepto", required=True),
                    "monto_total": st.column_config.NumberColumn("Total ($)", format="%d", required=True),
                    "monto_abonado": st.column_config.NumberColumn("Abonado (Auto)", disabled=True),
                    "historial_pagos": st.column_config.TextColumn("Historial Abonos (AAAA-MM-DD: $Valor)"),
                    "estado": st.column_config.TextColumn("Estado (Auto)", disabled=True)
                },
                key="tabla_edicion_deudas"
            )

            col_ed_btn1, col_ed_btn2 = st.columns([1.5, 1.5])
            with col_ed_btn1:
                if st.button("💾 Guardar Cambios en Deudas", type="primary", use_container_width=True):
                    original_ids = set(df_deudas['id'].dropna().astype(int).tolist())
                    edited_ids = set(df_editor_deudas['id'].dropna().astype(int).tolist())
                    deudas_eliminadas = original_ids - edited_ids

                    with engine.begin() as conn:
                        if db_type == "postgres":
                            conn.execute(text("SET search_path TO public;"))

                        for d_id in deudas_eliminadas:
                            row_del = df_deudas[df_deudas['id'] == d_id].iloc[0]
                            c_old = f"Abono a deuda: {str(row_del['concepto']).strip()} (Origen: {str(row_del['mes_origen']).strip()})"
                            conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_old})
                            conn.execute(text("DELETE FROM cuentas_por_pagar WHERE id = :id;"), {"id": int(d_id)})

                        gastos_a_insertar = []
                        for _, r in df_editor_deudas.iterrows():
                            mes_norm = str(r['mes_origen']).strip()
                            conc_norm = str(r['concepto']).upper().strip()
                            if not conc_norm:
                                continue

                            v_tot = float(r['monto_total']) if pd.notna(r['monto_total']) else 0.0
                            pagos_unicos = parse_historial_pagos(r.get('historial_pagos', ''))
                            v_hist_limpio = format_historial_pagos(pagos_unicos)
                            v_abo = float(sum(m for _, m in pagos_unicos))
                            v_est = "Saldada" if v_abo >= (v_tot - 0.01) and v_tot > 0 else "Pendiente"

                            c_nuevo = f"Abono a deuda: {conc_norm} (Origen: {mes_norm})"

                            if pd.notna(r['id']):
                                old_row = df_deudas[df_deudas['id'] == int(r['id'])].iloc[0]
                                c_anterior = f"Abono a deuda: {str(old_row['concepto']).strip()} (Origen: {str(old_row['mes_origen']).strip()})"
                                conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_anterior})

                            conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_nuevo})

                            for f_str, m_val in pagos_unicos:
                                gastos_a_insertar.append({
                                    "f": f_str,
                                    "c": c_nuevo,
                                    "m": -abs(m_val)
                                })

                            if pd.notna(r['id']):
                                conn.execute(text("""
                                    UPDATE cuentas_por_pagar
                                    SET mes_origen = :mes, concepto = :concepto, monto_total = :tot, monto_abonado = :abo, estado = :est, historial_pagos = :hist
                                    WHERE id = :id;
                                """), {
                                    "mes": mes_norm,
                                    "concepto": conc_norm,
                                    "tot": v_tot,
                                    "abo": v_abo,
                                    "est": v_est,
                                    "hist": v_hist_limpio,
                                    "id": int(r['id'])
                                })
                            else:
                                conn.execute(text("""
                                    INSERT INTO cuentas_por_pagar (mes_origen, concepto, monto_total, monto_abonado, estado, historial_pagos)
                                    VALUES (:mes, :concepto, :tot, :abo, :est, :hist);
                                """), {
                                    "mes": mes_norm,
                                    "concepto": conc_norm,
                                    "tot": v_tot,
                                    "abo": v_abo,
                                    "est": v_est,
                                    "hist": v_hist_limpio
                                })

                        if gastos_a_insertar:
                            conn.execute(text("""
                                INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria)
                                VALUES (:f, :c, :m, 'Pago Deuda/Terceros');
                            """), gastos_a_insertar)

                    st.cache_data.clear()
                    st.success("✅ Cambios guardados sin duplicados y sincronizados con Gastos Mensuales.")
                    st.rerun()

            with col_ed_btn2:
                if st.button("🧹 Ejecutar Limpieza Profunda de Duplicados", use_container_width=True):
                    limpiar_abonos_duplicados_db()
                    st.cache_data.clear()
                    st.success("✅ Base de datos auditada y duplicados eliminados.")
                    st.rerun()
