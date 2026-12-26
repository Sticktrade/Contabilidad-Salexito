import streamlit as st
import pandas as pd
import openpyxl
import re
import os
import json
import html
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
    page_title="Papelería Salexito | Panel Contable",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

fragment_decorator = getattr(st, "fragment", lambda fn: fn)


def esc(val):
    """Escapa texto dinámico para renderizado seguro en tablas HTML."""
    return html.escape("" if val is None or pd.isna(val) else str(val))


def pdf_esc(val):
    """Escapa texto para Paragraph de ReportLab evitando errores por &, < o >."""
    return html.escape("" if val is None or pd.isna(val) else str(val))


def safe_float(val, default=0.0):
    """Convierte valores arbitrarios (incluyendo NaN/None/strings) a float seguro."""
    try:
        if val is None or pd.isna(val):
            return default
        s = str(val).strip()
        if not s:
            return default
        return float(s)
    except (ValueError, TypeError):
        return default


def safe_int(val, default=1):
    """Convierte valores arbitrarios (incluyendo NaN/None/strings) a int seguro."""
    try:
        if val is None or pd.isna(val):
            return default
        s = str(val).strip()
        if not s:
            return default
        return int(float(s))
    except (ValueError, TypeError):
        return default


def es_pago_deuda(categoria, concepto=""):
    """Determina si un movimiento de gastos corresponde a un abono/pago de deuda."""
    cat = str(categoria or "").strip().lower()
    conc = str(concepto or "").strip().lower()
    return cat == "pago deuda/terceros" or conc.startswith("abono a deuda:")


def get_available_months(df_cierres, df_gastos, df_deudas=None):
    """Obtiene la lista ordenada de meses (YYYY-MM) presentes en cierres, gastos y deudas."""
    meses = set()
    if df_cierres is not None and not df_cierres.empty and 'fecha' in df_cierres.columns:
        meses.update(pd.to_datetime(df_cierres['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if df_gastos is not None and not df_gastos.empty and 'fecha' in df_gastos.columns:
        meses.update(pd.to_datetime(df_gastos['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if df_deudas is not None and not df_deudas.empty and 'mes_origen' in df_deudas.columns:
        for m in df_deudas['mes_origen'].dropna().unique():
            m_s = str(m).strip()
            if re.match(r'^\d{4}-\d{2}$', m_s):
                meses.add(m_s)
    return sorted(meses)


def filter_from_start_month(df, date_col, start_month):
    """Filtra un DataFrame para incluir solo registros desde start_month (YYYY-MM) en adelante."""
    if df is None or df.empty or not start_month or start_month == "Todos":
        return df
    out = df.copy()
    if date_col == "mes_origen":
        mes_series = out[date_col].astype(str).str.strip()
        return out[mes_series >= start_month].copy()
    mes_series = pd.to_datetime(out[date_col], errors='coerce').dt.strftime('%Y-%m')
    return out[mes_series >= start_month].copy()


def format_cop(val):
    """Formato contable COP con signo correcto (-$50.000)."""
    try:
        num = float(val)
        if abs(num) < 0.5:
            return "$0"
        sign = "-" if num < 0 else ""
        return f"{sign}${abs(num):,.0f}".replace(",", ".")
    except Exception:
        return "$0"


def get_logo_html(compact=False):
    """Carga Logo.jpeg desde el repositorio si existe, o muestra el monograma PS."""
    candidates = [
        "Logo.jpeg", "logo.jpeg", "logo.png", "Logo.png",
        "assets/Logo.jpeg", "public/logo.jpeg", "public/Logo.jpeg"
    ]
    cls_frame = "sx-logo-frame sx-logo-sm" if compact else "sx-logo-frame"
    cls_mono = "sx-logo-monogram sx-logo-sm" if compact else "sx-logo-monogram"
    for candidate in candidates:
        if os.path.exists(candidate):
            try:
                with open(candidate, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode("utf-8")
                ext = "png" if candidate.lower().endswith(".png") else "jpeg"
                return (
                    f'<div class="{cls_frame}">'
                    f'<img src="data:image/{ext};base64,{b64}" alt="Papelería Salexito" />'
                    f'</div>'
                )
            except Exception:
                pass
    return f'<div class="{cls_mono}">PS</div>'


def get_kpi_icon_svg(accent):
    """Iconos SVG minimalistas para enriquecer visualmente las tarjetas KPI."""
    icons = {
        "green": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2v20M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg>',
        "coral": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/></svg>',
        "blue": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/></svg>',
        "yellow": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 21h18M3 10h18M5 6l7-3 7 3M4 10v11M20 10v11M8 14v3M12 14v3M16 14v3"/></svg>',
        "amber": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 21h18M3 10h18M5 6l7-3 7 3M4 10v11M20 10v11M8 14v3M12 14v3M16 14v3"/></svg>',
        "teal": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>',
        "rose": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 18 13.5 8.5 8.5 13.5 1 6"/><polyline points="17 18 23 18 23 12"/></svg>',
        "slate": '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12V7H5a2 2 0 0 1 0-4h14v4"/><path d="M3 5v14a2 2 0 0 0 2 2h16v-5"/><path d="M18 12a2 2 0 0 0 0 4h4v-4Z"/></svg>',
    }
    return icons.get(accent, icons["slate"])


def render_kpi_grid(cards, cols_class="kpi-grid-5"):
    """Renderiza tarjetas KPI estilo hPanel adaptadas a la paleta Salexito."""
    parts = [f'<div class="kpi-grid {cols_class}">']
    for c in cards:
        accent = c.get("accent", "slate")
        label = esc(c.get("label", ""))
        value = esc(c.get("value", "$0"))
        sub = c.get("sub", "")
        val_color = c.get("value_color", "#1e1e24")
        icon_svg = get_kpi_icon_svg(accent)
        sub_html = f'<div class="kpi-sub">{esc(sub)}</div>' if sub else '<div class="kpi-sub-spacer"></div>'
        parts.append(
            f'<div class="kpi-card kpi-{accent}">'
            f'<div class="kpi-top">'
            f'<div class="kpi-label">{label}</div>'
            f'<div class="kpi-icon-badge icon-{accent}">{icon_svg}</div>'
            f'</div>'
            f'<div class="kpi-value" style="color:{val_color};">{value}</div>'
            f'{sub_html}'
            f'</div>'
        )
    parts.append('</div>')
    st.markdown("".join(parts), unsafe_allow_html=True)


def render_card_header(title, subtitle="", badge="", badge_tone="neutral"):
    """Encabezado modular tipo tarjeta Hostinger."""
    badge_html = f'<span class="sx-card-badge badge-{badge_tone}">{esc(badge)}</span>' if badge else ""
    sub_html = f'<div class="sx-card-sub">{esc(subtitle)}</div>' if subtitle else ""
    st.markdown(
        f'<div class="sx-card-hdr">'
        f'<div><div class="sx-card-title">{esc(title)}</div>{sub_html}</div>'
        f'{badge_html}'
        f'</div>',
        unsafe_allow_html=True
    )


def apply_chart_theme(fig, height=340, legend_top=True):
    """Aplica estilo visual unificado limpio y cálido a gráficos Plotly."""
    layout_kwargs = dict(
        height=height,
        plot_bgcolor="rgba(0,0,0,0)",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Plus Jakarta Sans, Inter, sans-serif", color="#3a3b45", size=12),
        margin=dict(l=8, r=8, t=36 if legend_top else 24, b=12),
        xaxis=dict(showgrid=False, linecolor="#ece8df", tickfont=dict(color="#5a5b66", size=11)),
        yaxis=dict(showgrid=True, gridcolor="#f2efe8", zerolinecolor="#dcd6ca", tickfont=dict(color="#5a5b66", size=11)),
        hoverlabel=dict(bgcolor="#1e1e24", bordercolor="#1e1e24", font=dict(color="#ffffff", size=12))
    )
    if legend_top:
        layout_kwargs["legend"] = dict(
            orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1,
            font=dict(size=11.5, color="#5a5b66"), bgcolor="rgba(0,0,0,0)"
        )
    fig.update_layout(**layout_kwargs)
    return fig


# -----------------------------------------------------------------------------
# SISTEMA DE DISEÑO HOSTINGER hPANEL ADAPTADO A PAPELERÍA SALEXITO
# Paleta local: Coral (#ff5a52), Amarillo (#ffd54f), Tinta (#1e1e24), Crema (#f7f5f0)
# -----------------------------------------------------------------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@500;600;700;800&display=swap');

:root {
    --sx-bg: #f7f5f0;
    --sx-surface: #ffffff;
    --sx-surface-subtle: #fbf9f5;
    --sx-border: #ece8df;
    --sx-border-strong: #dcd6ca;
    --sx-ink: #1e1e24;
    --sx-text: #1e1e24;
    --sx-text-secondary: #4a4b55;
    --sx-text-muted: #70727f;

    /* Paleta de marca Papelería Salexito */
    --sx-coral: #ff5a52;
    --sx-coral-dark: #e0443c;
    --sx-coral-soft: #fff0ef;
    --sx-coral-border: #ffd5d2;
    --sx-yellow: #ffd54f;
    --sx-yellow-deep: #d99b00;
    --sx-yellow-soft: #fff9e2;

    /* Semánticos contables */
    --sx-emerald: #15803d;
    --sx-emerald-soft: #dcfce7;
    --sx-rose: #be123c;
    --sx-rose-soft: #fff1f2;
    --sx-teal: #0f766e;

    --sx-radius: 16px;
    --sx-radius-sm: 10px;
    --sx-shadow-sm: 0 1px 3px rgba(30, 30, 36, 0.04), 0 4px 14px rgba(30, 30, 36, 0.025);
    --sx-shadow-md: 0 8px 24px rgba(30, 30, 36, 0.07), 0 2px 6px rgba(30, 30, 36, 0.04);
    color-scheme: light !important;
}

html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main, .stApp {
    background-color: var(--sx-bg) !important;
    background-image: none !important;
    color: var(--sx-text) !important;
    font-family: 'Plus Jakarta Sans', 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
    overflow-x: hidden !important;
    -webkit-font-smoothing: antialiased;
}

[data-testid="stDecoration"] {
    display: none !important;
}

[data-testid="stHeader"] {
    background: transparent !important;
    height: 2.2rem !important;
}

.block-container,
[data-testid="stMainBlockContainer"],
[data-testid="stAppViewBlockContainer"],
.main .block-container {
    width: 100% !important;
    max-width: 1520px !important;
    margin: 0 auto !important;
    padding: 1.25rem clamp(1rem, 2.2vw, 2.2rem) 3rem clamp(1rem, 2.2vw, 2.2rem) !important;
    box-sizing: border-box !important;
}

h1, h2, h3, h4, h5 {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
    color: var(--sx-ink) !important;
}

/* ------------------------------------------------------------------------- */
/* SIDEBAR ESTILO HOSTINGER hPANEL                                           */
/* ------------------------------------------------------------------------- */
[data-testid="stSidebar"] {
    background-color: var(--sx-surface) !important;
    border-right: 1px solid var(--sx-border) !important;
    box-shadow: 2px 0 12px rgba(30, 30, 36, 0.025) !important;
}

[data-testid="stSidebar"] > div:first-child {
    padding-top: 0.75rem !important;
    padding-left: 0.85rem !important;
    padding-right: 0.85rem !important;
}

.sx-sb-brand {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 2px 4px 10px 4px;
    margin-bottom: 6px;
    border-bottom: 1px solid var(--sx-border);
}

.sx-sb-name {
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-size: 1rem;
    font-weight: 800;
    color: var(--sx-ink);
    line-height: 1.15;
    letter-spacing: -0.02em;
}

.sx-sb-tag {
    display: inline-block;
    margin-top: 4px;
    background: var(--sx-yellow-soft);
    color: #926000;
    border: 1px solid #f6df8c;
    font-size: 0.63rem;
    font-weight: 700;
    padding: 1px 7px;
    border-radius: 999px;
    letter-spacing: 0.04em;
    text-transform: uppercase;
}

.sx-sb-group {
    font-size: 0.65rem;
    font-weight: 700;
    color: #8c8d99;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    padding: 10px 10px 4px 10px;
    margin: 0;
}

/* Compactar espacio entre botones del sidebar y alinearlos a la izquierda */
[data-testid="stSidebar"] [data-testid="stElementContainer"] {
    margin-bottom: -4px !important;
}

[data-testid="stSidebar"] div.stButton > button {
    width: 100% !important;
    display: flex !important;
    justify-content: flex-start !important;
    align-items: center !important;
    text-align: left !important;
    border-radius: 10px !important;
    padding: 0.48rem 0.85rem !important;
    font-size: 0.84rem !important;
    margin-bottom: 2px !important;
    box-shadow: none !important;
    transition: all 0.15s ease !important;
}

[data-testid="stSidebar"] div.stButton > button > div,
[data-testid="stSidebar"] div.stButton > button p {
    width: 100% !important;
    text-align: left !important;
    justify-content: flex-start !important;
    display: flex !important;
    align-items: center !important;
    margin: 0 !important;
}

[data-testid="stSidebar"] div.stButton > button[kind="secondary"],
[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"] {
    background-color: transparent !important;
    border: 1px solid transparent !important;
    color: #4a4b55 !important;
    font-weight: 500 !important;
}

[data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover,
[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"]:hover {
    background-color: #faf7f2 !important;
    color: var(--sx-ink) !important;
}

[data-testid="stSidebar"] div.stButton > button[kind="primary"],
[data-testid="stSidebar"] button[data-testid="stBaseButton-primary"] {
    background-color: var(--sx-coral-soft) !important;
    border: 1px solid var(--sx-coral-border) !important;
    color: var(--sx-coral-dark) !important;
    font-weight: 700 !important;
}

[data-testid="stSidebar"] div.stButton > button[kind="primary"] *,
[data-testid="stSidebar"] button[data-testid="stBaseButton-primary"] * {
    color: var(--sx-coral-dark) !important;
}

.sx-sb-footer-card {
    background: var(--sx-surface-subtle);
    border: 1px solid var(--sx-border);
    border-radius: 12px;
    padding: 10px 12px;
    margin-top: 16px;
    margin-bottom: 10px;
}

.sx-sb-footer-title {
    font-size: 0.67rem;
    font-weight: 700;
    color: var(--sx-text-muted);
    text-transform: uppercase;
    letter-spacing: 0.05em;
    margin-bottom: 6px;
}

/* ------------------------------------------------------------------------- */
/* TOP BAR DEL ÁREA PRINCIPAL                                                */
/* ------------------------------------------------------------------------- */
.sx-topbar {
    background: var(--sx-surface);
    border: 1px solid var(--sx-border);
    border-radius: var(--sx-radius);
    padding: 14px 20px;
    margin-bottom: 16px;
    box-shadow: var(--sx-shadow-sm);
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
    flex-wrap: wrap;
}

.sx-breadcrumb {
    font-size: 0.72rem;
    font-weight: 600;
    color: var(--sx-text-muted);
    margin-bottom: 2px;
    display: flex;
    align-items: center;
    gap: 6px;
}

.sx-breadcrumb span.active {
    color: var(--sx-coral-dark);
    font-weight: 700;
}

.sx-page-title {
    font-family: 'Plus Jakarta Sans', sans-serif !important;
    font-size: clamp(1.18rem, 1.45vw, 1.42rem) !important;
    font-weight: 800 !important;
    color: var(--sx-ink) !important;
    letter-spacing: -0.025em !important;
    line-height: 1.2 !important;
    margin: 0 !important;
}

.sx-page-sub {
    font-size: 0.8rem;
    color: var(--sx-text-muted);
    margin-top: 2px;
}

.sx-topbar-right {
    display: flex;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
}

.sx-logo-frame {
    height: 48px;
    width: 48px;
    border-radius: 12px;
    background: #ffffff;
    border: 2px solid var(--sx-yellow);
    padding: 2px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    overflow: hidden;
}

.sx-logo-frame.sx-logo-sm {
    height: 56px;
    width: 56px;
    border-radius: 12px;
    padding: 2px;
}

.sx-logo-frame img {
    width: 100%;
    height: 100%;
    object-fit: contain;
    border-radius: 9px;
}

.sx-logo-monogram {
    width: 52px;
    height: 52px;
    border-radius: 12px;
    background: var(--sx-coral);
    color: #ffffff;
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-size: 16px;
    font-weight: 800;
    flex-shrink: 0;
}

.sx-status-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background-color: var(--sx-emerald-soft);
    color: var(--sx-emerald) !important;
    border: 1px solid #bbf7d0;
    padding: 5px 11px;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 700;
    white-space: nowrap;
}

.sx-status-dot {
    width: 7px;
    height: 7px;
    border-radius: 50%;
    background-color: #16a34a;
    display: inline-block;
}

.sx-loc-pill {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background-color: var(--sx-yellow-soft);
    color: #8a5a00 !important;
    border: 1px solid #f7df8d;
    padding: 5px 11px;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 700;
    white-space: nowrap;
}

/* ------------------------------------------------------------------------- */
/* CONTENEDORES TIPO TARJETA HOSTINGER (st.container(border=True))           */
/* ------------------------------------------------------------------------- */
[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: var(--sx-surface) !important;
    border: 1px solid var(--sx-border) !important;
    border-radius: var(--sx-radius) !important;
    box-shadow: var(--sx-shadow-sm) !important;
    overflow: hidden !important;
    box-sizing: border-box !important;
}

.sx-card-hdr {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
    padding-bottom: 10px;
    margin-bottom: 10px;
    border-bottom: 1px solid #f1ede4;
}

.sx-card-title {
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-size: 0.96rem;
    font-weight: 700;
    color: var(--sx-ink);
    letter-spacing: -0.015em;
}

.sx-card-sub {
    font-size: 0.77rem;
    color: var(--sx-text-muted);
    margin-top: 2px;
}

.sx-card-badge {
    display: inline-flex;
    align-items: center;
    padding: 3px 10px;
    border-radius: 999px;
    font-size: 0.7rem;
    font-weight: 700;
    white-space: nowrap;
}

.badge-neutral { background: #f3f1ec; color: #4a4b55; border: 1px solid #e6e2d8; }
.badge-coral { background: var(--sx-coral-soft); color: var(--sx-coral-dark); border: 1px solid var(--sx-coral-border); }
.badge-yellow { background: var(--sx-yellow-soft); color: #8a5a00; border: 1px solid #f7df8d; }
.badge-green { background: var(--sx-emerald-soft); color: var(--sx-emerald); border: 1px solid #bbf7d0; }

/* ------------------------------------------------------------------------- */
/* GRILLA KPI ESTILO hPANEL                                                  */
/* ------------------------------------------------------------------------- */
.kpi-grid {
    display: grid;
    gap: 14px;
    width: 100%;
    margin: 0.2rem 0 1.1rem 0;
}

.kpi-grid-5 { grid-template-columns: repeat(auto-fit, minmax(195px, 1fr)); }
.kpi-grid-4 { grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); }
.kpi-grid-3 { grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); }
.kpi-grid-1 { grid-template-columns: 1fr; margin: 0; }

@media (min-width: 1360px) {
    .kpi-grid-5 { grid-template-columns: repeat(5, minmax(0, 1fr)); }
    .kpi-grid-4 { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    .kpi-grid-3 { grid-template-columns: repeat(3, minmax(0, 1fr)); }
}

.kpi-card {
    position: relative;
    background: var(--sx-surface);
    border: 1px solid var(--sx-border);
    border-radius: var(--sx-radius);
    padding: 15px 17px 14px 17px;
    box-shadow: var(--sx-shadow-sm);
    min-width: 0;
    overflow: hidden;
    transition: transform 0.16s ease, box-shadow 0.16s ease, border-color 0.16s ease;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
}

.kpi-card::before {
    content: "";
    position: absolute;
    top: 0;
    left: 0;
    right: 0;
    height: 3.5px;
}

.kpi-coral::before { background: var(--sx-coral); }
.kpi-yellow::before { background: var(--sx-yellow); }
.kpi-green::before { background: #16a34a; }
.kpi-blue::before { background: #2563eb; }
.kpi-amber::before { background: #f59e0b; }
.kpi-teal::before { background: #0d9488; }
.kpi-rose::before { background: #e11d48; }
.kpi-slate::before { background: var(--sx-ink); }

.kpi-card:hover {
    transform: translateY(-2px);
    border-color: var(--sx-border-strong);
    box-shadow: var(--sx-shadow-md);
}

.kpi-top {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 10px;
}

.kpi-label {
    font-size: 0.7rem;
    font-weight: 700;
    color: var(--sx-text-muted) !important;
    text-transform: uppercase;
    letter-spacing: 0.055em;
    line-height: 1.25;
}

.kpi-icon-badge {
    width: 30px;
    height: 30px;
    border-radius: 9px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
}

.icon-coral { background-color: var(--sx-coral-soft); color: var(--sx-coral-dark); }
.icon-yellow { background-color: var(--sx-yellow-soft); color: #a16207; }
.icon-green { background-color: var(--sx-emerald-soft); color: var(--sx-emerald); }
.icon-blue { background-color: #eff6ff; color: #2563eb; }
.icon-amber { background-color: var(--sx-yellow-soft); color: #b45309; }
.icon-teal { background-color: #f0fdfa; color: #0f766e; }
.icon-rose { background-color: var(--sx-rose-soft); color: var(--sx-rose); }
.icon-slate { background-color: #f3f1ec; color: var(--sx-ink); }

.kpi-value {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
    font-size: clamp(1.2rem, 1.42vw, 1.48rem);
    font-weight: 800;
    color: var(--sx-ink);
    font-variant-numeric: tabular-nums;
    letter-spacing: -0.025em;
    line-height: 1.18;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}

.kpi-sub {
    font-size: 0.73rem;
    color: var(--sx-text-muted) !important;
    margin-top: 9px;
    font-weight: 500;
    font-variant-numeric: tabular-nums;
    line-height: 1.3;
    padding-top: 7px;
    border-top: 1px solid #f4f0e8;
}

.kpi-sub-spacer { height: 3px; }

/* ------------------------------------------------------------------------- */
/* TABLAS CONTABLES                                                          */
/* ------------------------------------------------------------------------- */
.salexito-table-wrap {
    background: var(--sx-surface);
    border: 1px solid #f0ece3;
    border-radius: 10px;
    overflow-x: auto;
    overflow-y: auto;
    max-height: 450px;
    width: 100%;
    box-sizing: border-box;
    margin-bottom: 4px;
}

.salexito-table {
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    font-size: 0.82rem;
    color: var(--sx-text);
}

.salexito-table thead th {
    position: sticky;
    top: 0;
    z-index: 2;
    background-color: #faf8f4;
    color: #5a5b66;
    padding: 10px 14px;
    font-weight: 700;
    text-align: left;
    font-size: 0.68rem;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    border-bottom: 1px solid #e6e0d4;
    white-space: nowrap;
}

.salexito-table tbody td {
    padding: 10px 14px;
    border-bottom: 1px solid #f4f0e8;
    font-variant-numeric: tabular-nums;
    color: var(--sx-ink);
    vertical-align: middle;
}

.salexito-table tbody tr:last-child td { border-bottom: none; }
.salexito-table tbody tr:hover td { background-color: #fcfaf6; }

.salexito-table tfoot td {
    position: sticky;
    bottom: 0;
    z-index: 1;
    background-color: #faf8f4;
    border-top: 1.5px solid #dcd6ca;
    padding: 11px 14px;
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-weight: 800;
    font-size: 0.82rem;
    font-variant-numeric: tabular-nums;
    color: var(--sx-ink);
    white-space: nowrap;
}

.num-right { text-align: right !important; white-space: nowrap; }

.date-text {
    font-weight: 600;
    color: #4a4b55;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
    font-size: 0.8rem;
}

.badge-ok {
    display: inline-flex;
    align-items: center;
    background-color: var(--sx-emerald-soft);
    color: var(--sx-emerald);
    border: 1px solid #bbf7d0;
    font-weight: 700;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 0.7rem;
    white-space: nowrap;
}

.badge-pending {
    display: inline-flex;
    align-items: center;
    background-color: var(--sx-coral-soft);
    color: var(--sx-coral-dark);
    border: 1px solid var(--sx-coral-border);
    font-weight: 700;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 0.7rem;
    white-space: nowrap;
}

.badge-file {
    display: inline-block;
    background-color: var(--sx-yellow-soft);
    color: #8a5a00;
    border: 1px solid #f7df8d;
    font-weight: 700;
    padding: 1px 7px;
    border-radius: 6px;
    font-size: 0.66rem;
    margin-left: 6px;
    vertical-align: middle;
}

.abono-chip {
    display: inline-block;
    background-color: #faf8f4;
    border: 1px solid var(--sx-border);
    border-radius: 6px;
    padding: 2px 7px;
    margin: 2px 4px 2px 0;
    font-size: 0.72rem;
    color: var(--sx-text-secondary);
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
}

/* ------------------------------------------------------------------------- */
/* WIDGETS STREAMLIT (INPUTS, BOTONES, EXPANDERS, GRÁFICOS)                  */
/* ------------------------------------------------------------------------- */
[data-testid="stPlotlyChart"],
[data-testid="stDataFrame"],
[data-testid="stDataEditor"] {
    background-color: var(--sx-surface);
    border: 1px solid var(--sx-border);
    border-radius: 12px;
    overflow: hidden;
}

[data-testid="stForm"] {
    background: transparent !important;
    border: none !important;
    padding: 0 !important;
    box-shadow: none !important;
}

[data-testid="stExpander"] {
    background-color: var(--sx-surface) !important;
    border: 1px solid var(--sx-border) !important;
    border-radius: var(--sx-radius) !important;
    box-shadow: var(--sx-shadow-sm) !important;
    overflow: hidden;
}

[data-testid="stExpander"] summary {
    padding: 12px 16px !important;
    font-weight: 700 !important;
    font-size: 0.85rem !important;
    color: var(--sx-ink) !important;
    background-color: var(--sx-surface) !important;
}

[data-testid="stExpander"] summary:hover {
    background-color: #fcfaf6 !important;
}

div[data-baseweb="input"],
div[data-baseweb="base-input"],
div[data-baseweb="select"] > div,
div[data-testid="stDateInput"] > div > div {
    background-color: var(--sx-surface) !important;
    border: 1px solid var(--sx-border-strong) !important;
    border-radius: var(--sx-radius-sm) !important;
    box-shadow: none !important;
    transition: border-color 0.15s ease, box-shadow 0.15s ease !important;
}

div[data-baseweb="input"]:focus-within,
div[data-baseweb="base-input"]:focus-within,
div[data-baseweb="select"] > div:focus-within {
    border-color: var(--sx-coral) !important;
    box-shadow: 0 0 0 3px rgba(255, 90, 82, 0.14) !important;
}

div[data-baseweb="input"] input,
div[data-baseweb="base-input"] input,
div[data-testid="stDateInput"] input,
input, textarea {
    border: none !important;
    box-shadow: none !important;
    background-color: transparent !important;
    color: var(--sx-ink) !important;
    font-size: 0.83rem !important;
}

div[data-baseweb="select"] span,
div[data-baseweb="select"] div {
    color: var(--sx-ink) !important;
    font-size: 0.83rem !important;
}

div[data-baseweb="popover"],
div[data-baseweb="calendar"],
div[data-baseweb="menu"],
div[role="dialog"] {
    background-color: #ffffff !important;
    color: var(--sx-ink) !important;
    border: 1px solid var(--sx-border) !important;
    border-radius: 12px !important;
    box-shadow: 0 12px 28px -6px rgba(30, 30, 36, 0.14) !important;
}

div[data-baseweb="calendar"] * {
    color: var(--sx-ink) !important;
    background-color: transparent !important;
}

div[data-baseweb="calendar"] button:hover {
    background-color: var(--sx-coral-soft) !important;
    color: var(--sx-coral-dark) !important;
}

div[data-baseweb="calendar"] [aria-selected="true"] {
    background-color: var(--sx-coral) !important;
    color: #ffffff !important;
}

label, [data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p {
    color: #4a4b55 !important;
    font-weight: 600 !important;
    font-size: 0.76rem !important;
    margin-bottom: 4px !important;
}

/* Botones principales en área de contenido (Coral Salexito) */
[data-testid="stMain"] div.stButton > button[kind="primary"],
[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-primary"],
[data-testid="stFormSubmitButton"] button,
[data-testid="stBaseButton-primaryFormSubmit"] {
    background-color: var(--sx-coral) !important;
    color: #ffffff !important;
    border: 1px solid var(--sx-coral) !important;
    border-radius: var(--sx-radius-sm) !important;
    font-weight: 700 !important;
    font-size: 0.82rem !important;
    padding: 0.5rem 1.05rem !important;
    box-shadow: 0 2px 6px rgba(255, 90, 82, 0.24) !important;
    white-space: nowrap !important;
    transition: background-color 0.15s ease, transform 0.12s ease !important;
}

[data-testid="stMain"] div.stButton > button[kind="primary"]:hover,
[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-primary"]:hover,
[data-testid="stFormSubmitButton"] button:hover,
[data-testid="stBaseButton-primaryFormSubmit"]:hover {
    background-color: var(--sx-coral-dark) !important;
    border-color: var(--sx-coral-dark) !important;
    transform: translateY(-1px);
}

[data-testid="stMain"] div.stButton > button[kind="primary"] *,
[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-primary"] *,
[data-testid="stFormSubmitButton"] button * {
    color: #ffffff !important;
}

/* Botones secundarios (solo div.stButton, nunca stDownloadButton) */
[data-testid="stMain"] div.stButton > button[kind="secondary"],
[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-secondary"] {
    background-color: #ffffff !important;
    color: var(--sx-ink) !important;
    border: 1px solid var(--sx-border-strong) !important;
    border-radius: var(--sx-radius-sm) !important;
    font-weight: 600 !important;
    font-size: 0.81rem !important;
    padding: 0.48rem 0.95rem !important;
    white-space: nowrap !important;
}

[data-testid="stMain"] div.stButton > button[kind="secondary"]:hover,
[data-testid="stMain"] div.stButton > button[data-testid="stBaseButton-secondary"]:hover {
    background-color: #faf8f4 !important;
    border-color: var(--sx-ink) !important;
}

/* Botones de descarga (Exportar PDF en Tinta Oscura Salexito con texto blanco visible) */
[data-testid="stDownloadButton"] button,
[data-testid="stDownloadButton"] button[data-testid="stBaseButton-secondary"],
[data-testid="stMain"] [data-testid="stDownloadButton"] button {
    background-color: var(--sx-ink) !important;
    color: #ffffff !important;
    border: 1px solid var(--sx-ink) !important;
    border-radius: var(--sx-radius-sm) !important;
    font-weight: 700 !important;
    font-size: 0.82rem !important;
    padding: 0.5rem 1.05rem !important;
    white-space: nowrap !important;
    box-shadow: 0 2px 6px rgba(30, 30, 36, 0.16) !important;
    transition: background-color 0.15s ease, transform 0.12s ease !important;
}

[data-testid="stDownloadButton"] button:hover,
[data-testid="stMain"] [data-testid="stDownloadButton"] button:hover {
    background-color: #31323b !important;
    border-color: #31323b !important;
    transform: translateY(-1px);
}

[data-testid="stDownloadButton"] button *,
[data-testid="stMain"] [data-testid="stDownloadButton"] button * {
    color: #ffffff !important;
}

[data-testid="stFileUploaderDropzone"] {
    background-color: #fcfaf6 !important;
    border: 1.5px dashed #d6cfc2 !important;
    border-radius: 12px !important;
    padding: 18px !important;
    transition: all 0.15s ease !important;
}

[data-testid="stFileUploaderDropzone"]:hover {
    border-color: var(--sx-coral) !important;
    background-color: var(--sx-coral-soft) !important;
}

hr {
    border: none !important;
    border-top: 1px solid var(--sx-border) !important;
    margin: 1.15rem 0 !important;
}

[data-testid="stAlert"] {
    border-radius: 12px !important;
    border: 1px solid var(--sx-border) !important;
    font-size: 0.82rem !important;
}

.salexito-table-wrap::-webkit-scrollbar { width: 6px; height: 6px; }
.salexito-table-wrap::-webkit-scrollbar-thumb { background: #d6cfc2; border-radius: 999px; }
.salexito-table-wrap::-webkit-scrollbar-track { background: transparent; }

@media (max-width: 960px) {
    [data-testid="stHorizontalBlock"] { flex-wrap: wrap !important; }
    [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
    [data-testid="stHorizontalBlock"] > [data-testid="column"] {
        min-width: 100% !important;
        width: 100% !important;
        flex: 1 1 100% !important;
    }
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
    st.error(f"Error al conectar a Supabase:\n\n{conn_error}")


# -----------------------------------------------------------------------------
# UTILIDADES DE NORMALIZACIÓN Y DEDUPLICACIÓN DE ABONOS
# -----------------------------------------------------------------------------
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
    """Limpia abonos duplicados históricos en `cuentas_por_pagar` y `gastos_mensuales` preservando comprobantes."""
    try:
        with engine.begin() as conn:
            if db_type == "postgres":
                conn.execute(text("SET search_path TO public;"))

            rows = conn.execute(text(
                "SELECT id, mes_origen, concepto, monto_total, monto_abonado, historial_pagos, estado "
                "FROM cuentas_por_pagar ORDER BY id ASC"
            )).fetchall()
            for r in rows:
                d_id, mes_orig, concepto, m_tot, m_abo, hist_raw, est_actual = r
                m_tot = float(m_tot or 0.0)
                pagos_unicos = parse_historial_pagos(hist_raw)
                nuevo_hist = format_historial_pagos(pagos_unicos)
                nuevo_abo = float(sum(m for _, m in pagos_unicos)) if pagos_unicos else float(m_abo or 0.0)
                nuevo_est = "Saldada" if nuevo_abo >= (m_tot - 0.01) and m_tot > 0 else "Pendiente"

                if pagos_unicos and (
                    nuevo_hist != (hist_raw or "")
                    or abs(nuevo_abo - float(m_abo or 0.0)) > 0.01
                    or nuevo_est != est_actual
                ):
                    conn.execute(text("""
                        UPDATE cuentas_por_pagar
                        SET monto_abonado = :abo, estado = :est, historial_pagos = :hist
                        WHERE id = :id
                    """), {"abo": nuevo_abo, "est": nuevo_est, "hist": nuevo_hist, "id": int(d_id)})

                c_base = f"Abono a deuda: {str(concepto).strip()} (Origen: {str(mes_orig).strip()})"
                # Preservar comprobantes existentes antes de limpiar duplicados
                comp_rows = conn.execute(text("""
                    SELECT fecha, monto, comprobante FROM gastos_mensuales
                    WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c))
                      AND comprobante IS NOT NULL AND length(comprobante) > 5
                """), {"c": c_base}).fetchall()
                comp_map = {}
                for cf, cm, ccomp in comp_rows:
                    clave_c = (str(cf).strip(), round(abs(float(cm or 0.0)), 2))
                    if clave_c not in comp_map:
                        comp_map[clave_c] = ccomp

                conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_base})
                if pagos_unicos:
                    conn.execute(text("""
                        INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria, comprobante)
                        VALUES (:f, :c, :m, 'Pago Deuda/Terceros', :comp);
                    """), [
                        {
                            "f": f_p,
                            "c": c_base,
                            "m": -abs(m_p),
                            "comp": comp_map.get((str(f_p).strip(), round(abs(m_p), 2)), "")
                        }
                        for f_p, m_p in pagos_unicos
                    ])

            gastos_deuda = conn.execute(text("""
                SELECT id, fecha, LOWER(TRIM(concepto)) as c_norm, ROUND(CAST(monto AS numeric), 2) as m_norm,
                       CASE WHEN comprobante IS NOT NULL AND length(comprobante) > 5 THEN 1 ELSE 0 END as has_comp
                FROM gastos_mensuales
                WHERE categoria = 'Pago Deuda/Terceros' OR LOWER(concepto) LIKE 'abono a deuda:%'
                ORDER BY has_comp DESC, id ASC
            """)).fetchall()

            vistos_gastos = set()
            ids_borrar = []
            for gid, gfecha, gconc, gmonto, _has_comp in gastos_deuda:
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
                    with engine.begin() as conn2:
                        conn2.execute(text(col_sql))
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
    c_df = df_cierres.copy() if not df_cierres.empty else pd.DataFrame(columns=['fecha', 'total'])
    g_df = df_gastos.copy() if not df_gastos.empty else pd.DataFrame(columns=['fecha', 'monto', 'categoria', 'concepto'])
    d_df = df_deudas.copy() if not df_deudas.empty else pd.DataFrame(columns=['mes_origen', 'monto_total', 'monto_abonado', 'estado'])

    if not c_df.empty:
        c_df['mes_año'] = pd.to_datetime(c_df['fecha'], errors='coerce').dt.strftime('%Y-%m')
    else:
        c_df['mes_año'] = pd.Series(dtype=str)

    if not g_df.empty:
        g_df['mes_año'] = pd.to_datetime(g_df['fecha'], errors='coerce').dt.strftime('%Y-%m')
        g_df['monto_abs'] = g_df['monto'].abs()
        cat_col = g_df['categoria'] if 'categoria' in g_df.columns else pd.Series([""] * len(g_df), index=g_df.index)
        conc_col = g_df['concepto'] if 'concepto' in g_df.columns else pd.Series([""] * len(g_df), index=g_df.index)
        g_df['es_deuda'] = [es_pago_deuda(cat, conc) for cat, conc in zip(cat_col, conc_col)]
    else:
        g_df['mes_año'] = pd.Series(dtype=str)
        g_df['monto_abs'] = pd.Series(dtype=float)
        g_df['es_deuda'] = pd.Series(dtype=bool)

    ing_m = c_df.groupby('mes_año')['total'].sum().reset_index().rename(columns={'total': 'Ingresos'}) if not c_df.empty else pd.DataFrame(columns=['mes_año', 'Ingresos'])
    gas_m = g_df.groupby('mes_año')['monto_abs'].sum().reset_index().rename(columns={'monto_abs': 'Gastos'}) if not g_df.empty else pd.DataFrame(columns=['mes_año', 'Gastos'])
    gas_op_m = g_df[~g_df['es_deuda']].groupby('mes_año')['monto_abs'].sum().reset_index().rename(columns={'monto_abs': 'Gastos_Op'}) if not g_df.empty else pd.DataFrame(columns=['mes_año', 'Gastos_Op'])
    gas_deu_m = g_df[g_df['es_deuda']].groupby('mes_año')['monto_abs'].sum().reset_index().rename(columns={'monto_abs': 'Pagos_Deuda'}) if not g_df.empty else pd.DataFrame(columns=['mes_año', 'Pagos_Deuda'])

    df_mensual = pd.merge(ing_m, gas_m, on='mes_año', how='outer')
    df_mensual = pd.merge(df_mensual, gas_op_m, on='mes_año', how='left')
    df_mensual = pd.merge(df_mensual, gas_deu_m, on='mes_año', how='left')
    df_mensual = df_mensual.fillna(0.0).sort_values('mes_año')
    if not df_mensual.empty:
        df_mensual['Flujo_Mes'] = df_mensual['Ingresos'] - df_mensual['Gastos']
        df_mensual['Resultado_Operativo'] = df_mensual['Ingresos'] - df_mensual['Gastos_Op']
        df_mensual['Positivo_Mes'] = df_mensual['Flujo_Mes'].clip(lower=0.0)
        df_mensual['Acum_Meses_Positivos'] = df_mensual['Positivo_Mes'].cumsum()
        df_mensual['Ahorro_Acumulado_Global'] = df_mensual['Flujo_Mes'].cumsum()
    else:
        df_mensual = pd.DataFrame(columns=['mes_año', 'Ingresos', 'Gastos', 'Gastos_Op', 'Pagos_Deuda', 'Flujo_Mes', 'Resultado_Operativo', 'Positivo_Mes', 'Acum_Meses_Positivos', 'Ahorro_Acumulado_Global'])

    ingresos_totales = float(c_df['total'].sum()) if not c_df.empty else 0.0
    gastos_totales = float(g_df['monto_abs'].sum()) if not g_df.empty else 0.0
    gastos_operativos_total = float(g_df[~g_df['es_deuda']]['monto_abs'].sum()) if not g_df.empty else 0.0
    pagos_deuda_total = float(g_df[g_df['es_deuda']]['monto_abs'].sum()) if not g_df.empty else 0.0
    margen_operativo_global_pct = ((ingresos_totales - gastos_operativos_total) / ingresos_totales * 100.0) if ingresos_totales > 0 else 0.0
    balance_bruto_total = ingresos_totales - gastos_totales

    meses_pos_all = df_mensual[df_mensual['Flujo_Mes'] > 0] if not df_mensual.empty else pd.DataFrame()
    total_meses_positivos_global = float(meses_pos_all['Flujo_Mes'].sum()) if not meses_pos_all.empty else 0.0
    cant_meses_positivos_global = int(len(meses_pos_all))

    deudas_pendientes_total = 0.0
    deudas_pendientes_corte = 0.0
    deuda_nueva_mes = 0.0
    if not d_df.empty:
        d_df['mes_norm'] = d_df['mes_origen'].astype(str).str.strip() if 'mes_origen' in d_df.columns else ""
        pend_df = d_df[d_df['estado'] != 'Saldada'].copy()
        if not pend_df.empty:
            pend_df['saldo_pend'] = (pend_df['monto_total'].astype(float) - pend_df['monto_abonado'].astype(float)).clip(lower=0)
            deudas_pendientes_total = float(pend_df['saldo_pend'].sum())
            if mes_corte:
                deudas_pendientes_corte = float(pend_df[pend_df['mes_norm'] <= mes_corte]['saldo_pend'].sum())
            else:
                deudas_pendientes_corte = deudas_pendientes_total
        if mes_corte:
            deuda_nueva_mes = float(d_df[d_df['mes_norm'] == mes_corte]['monto_total'].astype(float).sum())

    balance_neto_con_deudas = balance_bruto_total - deudas_pendientes_total

    saldo_anterior = 0.0
    ingresos_mes = 0.0
    gastos_mes = 0.0
    gastos_operativos_mes = 0.0
    pagos_deuda_mes = 0.0
    total_meses_positivos_corte = total_meses_positivos_global
    cant_meses_positivos_corte = cant_meses_positivos_global

    if mes_corte:
        ing_prev = float(c_df[c_df['mes_año'] < mes_corte]['total'].sum()) if not c_df.empty else 0.0
        gas_prev = float(g_df[g_df['mes_año'] < mes_corte]['monto_abs'].sum()) if not g_df.empty else 0.0
        saldo_anterior = ing_prev - gas_prev

        ingresos_mes = float(c_df[c_df['mes_año'] == mes_corte]['total'].sum()) if not c_df.empty else 0.0
        g_mes_df = g_df[g_df['mes_año'] == mes_corte] if not g_df.empty else pd.DataFrame()
        gastos_mes = float(g_mes_df['monto_abs'].sum()) if not g_mes_df.empty else 0.0
        gastos_operativos_mes = float(g_mes_df[~g_mes_df['es_deuda']]['monto_abs'].sum()) if not g_mes_df.empty else 0.0
        pagos_deuda_mes = float(g_mes_df[g_mes_df['es_deuda']]['monto_abs'].sum()) if not g_mes_df.empty else 0.0

        df_hasta_corte = df_mensual[df_mensual['mes_año'] <= mes_corte] if not df_mensual.empty else pd.DataFrame()
        meses_pos_corte = df_hasta_corte[df_hasta_corte['Flujo_Mes'] > 0] if not df_hasta_corte.empty else pd.DataFrame()
        total_meses_positivos_corte = float(meses_pos_corte['Flujo_Mes'].sum()) if not meses_pos_corte.empty else 0.0
        cant_meses_positivos_corte = int(len(meses_pos_corte))

    flujo_mes = ingresos_mes - gastos_mes
    resultado_operativo_mes = ingresos_mes - gastos_operativos_mes
    margen_operativo_mes_pct = (resultado_operativo_mes / ingresos_mes * 100.0) if ingresos_mes > 0 else 0.0
    acumulado_al_cierre_mes = saldo_anterior + flujo_mes
    balance_neto_al_corte = acumulado_al_cierre_mes - deudas_pendientes_corte

    return {
        "ingresos_totales": ingresos_totales,
        "gastos_totales": gastos_totales,
        "gastos_operativos_total": gastos_operativos_total,
        "pagos_deuda_total": pagos_deuda_total,
        "margen_operativo_global_pct": margen_operativo_global_pct,
        "balance_bruto_total": balance_bruto_total,
        "deudas_pendientes_total": deudas_pendientes_total,
        "deudas_pendientes_corte": deudas_pendientes_corte,
        "deuda_nueva_mes": deuda_nueva_mes,
        "balance_neto_con_deudas": balance_neto_con_deudas,
        "balance_neto_al_corte": balance_neto_al_corte,
        "saldo_anterior": saldo_anterior,
        "ingresos_mes": ingresos_mes,
        "gastos_mes": gastos_mes,
        "gastos_operativos_mes": gastos_operativos_mes,
        "pagos_deuda_mes": pagos_deuda_mes,
        "resultado_operativo_mes": resultado_operativo_mes,
        "margen_operativo_mes_pct": margen_operativo_mes_pct,
        "flujo_mes": flujo_mes,
        "acumulado_al_cierre_mes": acumulado_al_cierre_mes,
        "total_meses_positivos_global": total_meses_positivos_global,
        "cant_meses_positivos_global": cant_meses_positivos_global,
        "total_meses_positivos_corte": total_meses_positivos_corte,
        "cant_meses_positivos_corte": cant_meses_positivos_corte,
        "df_mensual": df_mensual
    }


# -----------------------------------------------------------------------------
# GENERACIÓN DE REPORTES PDF (PALETA SALEXITO)
# -----------------------------------------------------------------------------
@st.cache_data(ttl=600)
def generate_pdf_report(mes_nombre, df_cierres_mes, df_gastos_mes, tot_efectivo, tot_nequi, tot_davi, tot_caja, tot_gastos, liquidez_neta):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#1e1e24'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#5a5b66'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#1e1e24'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, textColor=colors.HexColor('#3a3b45'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.HexColor('#1e1e24'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Recuento Mensual ({pdf_esc(mes_nombre)})", title_style))
    story.append(Paragraph("Reporte consolidado de caja y liquidez", subtitle_style))

    summary_data = [
        [Paragraph("Efectivo", header_cell), Paragraph("Nequi", header_cell), Paragraph("Daviplata/Banco", header_cell), Paragraph("Total Caja", header_cell), Paragraph("Liquidez Neta", header_cell)],
        [Paragraph(format_cop(tot_efectivo), cell_bold), Paragraph(format_cop(tot_nequi), cell_bold), Paragraph(format_cop(tot_davi), cell_bold), Paragraph(format_cop(tot_caja), cell_bold), Paragraph(format_cop(liquidez_neta), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[104, 104, 112, 110, 110])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#faf8f4')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#dcd6ca')),
    ]))
    story.append(t_summary)
    story.append(Spacer(1, 10))

    story.append(Paragraph("Recuento Diario de Caja", h2_style))
    daily_rows = [[Paragraph("Fecha", header_cell), Paragraph("Efectivo", header_cell), Paragraph("Nequi", header_cell), Paragraph("Daviplata / Banco", header_cell), Paragraph("Total Día", header_cell)]]
    for _, r in df_cierres_mes.iterrows():
        dav_ban = safe_float(r.get('daviplata', 0)) + safe_float(r.get('banco', 0))
        daily_rows.append([
            Paragraph(pdf_esc(r['fecha']), cell_style), Paragraph(format_cop(r['efectivo']), cell_style),
            Paragraph(format_cop(r['nequi']), cell_style), Paragraph(format_cop(dav_ban), cell_style),
            Paragraph(format_cop(r['total']), cell_bold)
        ])
    daily_rows.append([
        Paragraph("TOTAL", header_cell), Paragraph(format_cop(tot_efectivo), header_cell),
        Paragraph(format_cop(tot_nequi), header_cell), Paragraph(format_cop(tot_davi), header_cell),
        Paragraph(format_cop(tot_caja), header_cell)
    ])

    t_daily = Table(daily_rows, colWidths=[108, 108, 108, 112, 104])
    t_daily.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#faf8f4')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e0443c')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#ece8df')),
    ]))
    story.append(t_daily)

    if not df_gastos_mes.empty:
        story.append(Spacer(1, 10))
        story.append(Paragraph("Gastos Mensuales y Compras", h2_style))
        gastos_rows = [[Paragraph("Fecha", header_cell), Paragraph("Concepto", header_cell), Paragraph("Monto ($)", header_cell)]]
        for _, r in df_gastos_mes.iterrows():
            gastos_rows.append([Paragraph(pdf_esc(r['fecha']), cell_style), Paragraph(pdf_esc(r['concepto']), cell_style), Paragraph(format_cop(abs(r['monto'])), cell_bold)])
        gastos_rows.append([Paragraph("TOTAL GASTOS", header_cell), Paragraph("", header_cell), Paragraph(format_cop(tot_gastos), header_cell)])
        t_gastos = Table(gastos_rows, colWidths=[110, 290, 140])
        t_gastos.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e0443c')),
            ('TOPPADDING', (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#faf8f4')]),
            ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#1e1e24')),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#ece8df')),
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
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#1e1e24'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#5a5b66'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#1e1e24'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, textColor=colors.HexColor('#3a3b45'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.HexColor('#1e1e24'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Presupuesto ({pdf_esc(mes_nombre)})", title_style))
    story.append(Paragraph("Planeación y ejecución presupuestal", subtitle_style))

    summary_data = [
        [Paragraph("Valor Inicial (Presupuestado)", header_cell), Paragraph("Valor Final (Ejecutado)", header_cell), Paragraph("Diferencia / Variación", header_cell)],
        [Paragraph(format_cop(total_inicial), cell_bold), Paragraph(format_cop(total_final), cell_bold), Paragraph(format_cop(diferencia), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[180, 180, 180])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#faf8f4')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#dcd6ca')),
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
            Paragraph(pdf_esc(r['concepto']), cell_style),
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
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#faf8f4')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e0443c')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#ece8df')),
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
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#1e1e24'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#5a5b66'), spaceAfter=12)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#1e1e24'), spaceBefore=8, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8, textColor=colors.HexColor('#3a3b45'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.HexColor('#1e1e24'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.white)

    story.append(Paragraph("Papelería Salexito — Cuentas por Pagar", title_style))
    story.append(Paragraph(f"Filtro aplicado: {pdf_esc(filtro_desc)} | Generado: {date.today().strftime('%Y-%m-%d')}", subtitle_style))

    tot_global = float(df_deudas['monto_total'].astype(float).sum()) if not df_deudas.empty else 0.0
    tot_abonado_global = float(df_deudas['monto_abonado'].astype(float).sum()) if not df_deudas.empty else 0.0
    tot_pendiente_global = max(0.0, tot_global - tot_abonado_global)

    summary_data = [
        [Paragraph("Total Deudas (Filtro)", header_cell), Paragraph("Total Abonado", header_cell), Paragraph("Saldo Pendiente", header_cell)],
        [Paragraph(format_cop(tot_global), cell_bold), Paragraph(format_cop(tot_abonado_global), cell_bold), Paragraph(format_cop(tot_pendiente_global), cell_bold)]
    ]
    t_sum = Table(summary_data, colWidths=[180, 180, 180])
    t_sum.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#faf8f4')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#dcd6ca')),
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
            Paragraph(pdf_esc(r['mes_origen']), cell_style),
            Paragraph(pdf_esc(r['concepto']), cell_style),
            Paragraph(format_cop(total), cell_style),
            Paragraph(format_cop(abonado), cell_style),
            Paragraph(format_cop(pendiente), cell_bold),
            Paragraph(pdf_esc(hist), cell_style),
            Paragraph(pdf_esc(r['estado']), cell_bold)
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
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e1e24')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#faf8f4')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e0443c')),
        ('SPAN', (0, -1), (1, -1)),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#ece8df')),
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
    match = re.search(r'(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})', val_str)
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

    filename_date = None
    m_dmy = re.search(r'(\d{2})[-_](\d{2})[-_](\d{4})', uploaded_file.name)
    m_ymd = re.search(r'(\d{4})[-_](\d{2})[-_](\d{2})', uploaded_file.name)
    if m_ymd:
        try:
            filename_date = datetime.strptime(f"{m_ymd.group(1)}-{m_ymd.group(2)}-{m_ymd.group(3)}", "%Y-%m-%d").strftime("%Y-%m-%d")
        except ValueError:
            pass
    elif m_dmy:
        try:
            filename_date = datetime.strptime(f"{m_dmy.group(1)}-{m_dmy.group(2)}-{m_dmy.group(3)}", "%d-%m-%Y").strftime("%Y-%m-%d")
        except ValueError:
            pass

    extracted_date = None
    transactions = []

    for row in data[header_idx + 1:]:
        if row[col_concepto] is None and row[col_ingreso] is None and row[col_gastos] is None:
            continue
        code = row[col_codigo]
        if code is None or str(code).strip() == '':
            continue

        if row[col_fecha] and not extracted_date:
            extracted_date = clean_date(row[col_fecha], filename_date)
        concepto = str(row[col_concepto]).strip() if row[col_concepto] else ''
        cant = safe_int(row[col_cantidad], default=1)
        ingreso = safe_float(row[col_ingreso], default=0.0)
        gastos = safe_float(row[col_gastos], default=0.0)
        saldo = safe_float(row[col_saldo], default=0.0)

        transactions.append({
            'concepto': concepto,
            'cantidad': cant,
            'codigo': safe_int(code, default=1),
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

    summary = {
        'fecha': extracted_date,
        'efectivo': saldo_efectivo,
        'daviplata': saldo_daviplata,
        'nequi': saldo_nequi,
        'banco': saldo_banco,
        'total': total_caja
    }
    return summary, pd.DataFrame(transactions)


# -----------------------------------------------------------------------------
# NAVEGACIÓN LATERAL ESTILO HOSTINGER hPANEL
# -----------------------------------------------------------------------------
NAV_SECTIONS = [
    ("PRINCIPAL", [
        ("Recuento Mensual", "◫", "Resumen mensual de caja, canales y liquidez neta"),
    ]),
    ("OPERACIONES DIARIAS", [
        ("Cargar Caja", "⇪", "Importar y validar archivo diario en formato Excel (.xlsx)"),
        ("Gastos y Balance", "▤", "Arrastre histórico, registro de gastos y comprobantes"),
        ("Cuentas por Pagar", "◈", "Obligaciones activas, abonos parciales y exportación"),
    ]),
    ("PLANEACIÓN Y ANÁLISIS", [
        ("Presupuestos", "◎", "Comparativo planeado vs. ejecutado por rubro"),
        ("Balance y Métricas", "◔", "Analítica histórica, categorías y evolución mensual"),
        ("Histórico", "☰", "Edición directa de cierres diarios registrados"),
    ]),
]

PAGE_DESCRIPTIONS = {
    item[0]: item[2]
    for _, items in NAV_SECTIONS
    for item in items
}

if "nav_page" not in st.session_state:
    st.session_state["nav_page"] = "Recuento Mensual"

with st.sidebar:
    st.markdown(
        f'<div class="sx-sb-brand">'
        f'{get_logo_html(compact=True)}'
        f'<div>'
        f'<div class="sx-sb-name">Papelería Salexito</div>'
        f'<span class="sx-sb-tag">Panel Contable</span>'
        f'</div>'
        f'</div>',
        unsafe_allow_html=True
    )

    for group_name, items in NAV_SECTIONS:
        st.markdown(f'<p class="sx-sb-group">{esc(group_name)}</p>', unsafe_allow_html=True)
        for label, icon, _ in items:
            is_active = (st.session_state["nav_page"] == label)
            if st.button(
                f"{icon}  {label}",
                key=f"nav_btn_{label}",
                type="primary" if is_active else "secondary",
                use_container_width=True
            ):
                st.session_state["nav_page"] = label
                st.rerun()

    if "mes_arranque_limpio" not in st.session_state:
        st.session_state["mes_arranque_limpio"] = "Todos"

    _df_c_nav = load_cierres_diarios()
    _df_g_nav = load_gastos_ligeros()
    _df_d_nav = load_cuentas_por_pagar()
    _meses_nav = get_available_months(_df_c_nav, _df_g_nav, _df_d_nav)
    _opciones_arranque = ["Todos"] + _meses_nav
    if st.session_state["mes_arranque_limpio"] not in _opciones_arranque:
        st.session_state["mes_arranque_limpio"] = "Todos"
    if "sb_arranque_limpio" not in st.session_state or st.session_state["sb_arranque_limpio"] not in _opciones_arranque:
        st.session_state["sb_arranque_limpio"] = st.session_state["mes_arranque_limpio"]

    def _sync_arranque_from_sb():
        st.session_state["mes_arranque_limpio"] = st.session_state["sb_arranque_limpio"]

    def _reset_arranque_limpio():
        st.session_state["mes_arranque_limpio"] = "Todos"
        st.session_state["sb_arranque_limpio"] = "Todos"

    st.markdown('<p class="sx-sb-group">ARRANQUE LIMPIO</p>', unsafe_allow_html=True)
    st.selectbox(
        "Ver cuentas desde",
        _opciones_arranque,
        format_func=lambda x: "Todos los meses" if x == "Todos" else f"Desde {x}",
        key="sb_arranque_limpio",
        on_change=_sync_arranque_from_sb,
        help="Filtra reportes, arrastres y gráficas desde un mes en adelante para no mezclar meses anteriores."
    )

    if st.session_state["mes_arranque_limpio"] != "Todos":
        st.button(
            "Ver todo el histórico",
            key="sb_reset_arranque",
            type="secondary",
            use_container_width=True,
            on_click=_reset_arranque_limpio
        )

    st.markdown(
        f'<div class="sx-sb-footer-card">'
        f'<div class="sx-sb-footer-title">Estado de sincronización</div>'
        f'<span class="sx-status-pill"><span class="sx-status-dot"></span>{esc(db_type.upper())} · En línea</span>'
        f'</div>',
        unsafe_allow_html=True
    )

    if st.button("↻ Actualizar datos", key="sb_refresh_btn", type="secondary", use_container_width=True):
        st.cache_data.clear()
        st.rerun()


# -----------------------------------------------------------------------------
# CABECERA SUPERIOR DEL ÁREA DE TRABAJO
# -----------------------------------------------------------------------------
current_page = st.session_state["nav_page"]
current_desc = PAGE_DESCRIPTIONS.get(current_page, "")
mes_arranque = st.session_state.get("mes_arranque_limpio", "Todos")
arranque_pill = (
    f'<span class="sx-loc-pill" style="background:#fff0ef; color:#e0443c !important; border-color:#ffd5d2;">Filtro: Desde {esc(mes_arranque)}</span>'
    if mes_arranque != "Todos" else ""
)

st.markdown(
    f'<div class="sx-topbar">'
    f'<div>'
    f'<div class="sx-breadcrumb">Papelería Salexito <span>/</span> <span class="active">{esc(current_page)}</span></div>'
    f'<div class="sx-page-title">{esc(current_page)}</div>'
    f'<div class="sx-page-sub">{esc(current_desc)}</div>'
    f'</div>'
    f'<div class="sx-topbar-right">'
    f'{arranque_pill}'
    f'<span class="sx-loc-pill">Pereira · COP</span>'
    f'<span class="sx-status-pill"><span class="sx-status-dot"></span>{esc(db_type.upper())} · Sincronizado</span>'
    f'</div>'
    f'</div>',
    unsafe_allow_html=True
)


# =============================================================================
# VISTA 0: RECUENTO MENSUAL
# =============================================================================
if current_page == "Recuento Mensual":
    df_cierres = filter_from_start_month(load_cierres_diarios(), "fecha", mes_arranque)
    df_gastos = filter_from_start_month(load_gastos_ligeros(), "fecha", mes_arranque)

    if df_cierres.empty:
        with st.container(border=True):
            st.info("Aún no hay cierres cargados en la base de datos. Usa 'Cargar Caja' en el menú lateral para empezar.")
    else:
        df_cierres['mes_año'] = pd.to_datetime(df_cierres['fecha']).dt.strftime('%Y-%m')
        meses_disponibles = sorted(df_cierres['mes_año'].unique())

        with st.container(border=True):
            col_m1, col_m2, col_m3 = st.columns([1.4, 2.8, 1.4], vertical_alignment="bottom")
            with col_m1:
                mes_sel = st.selectbox("Período contable", meses_disponibles, index=len(meses_disponibles) - 1, key="recuento_mes_sel")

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
                df_g_mes['es_deuda'] = [es_pago_deuda(cat, conc) for cat, conc in zip(df_g_mes['categoria'], df_g_mes['concepto'])]
                tot_gastos_operativos = float(df_g_mes[~df_g_mes['es_deuda']]['monto'].abs().sum())
                tot_abonos_deuda = float(df_g_mes[df_g_mes['es_deuda']]['monto'].abs().sum())
            else:
                df_g_mes = pd.DataFrame()
                tot_gastos_grandes = 0.0
                tot_gastos_operativos = 0.0
                tot_abonos_deuda = 0.0

            liquidez_neta = tot_caja - tot_gastos_grandes
            resultado_operativo = tot_caja - tot_gastos_operativos
            margen_op_pct = (resultado_operativo / tot_caja * 100.0) if tot_caja > 0 else 0.0

            with col_m2:
                st.markdown(
                    f'<div style="display:flex; gap:8px; flex-wrap:wrap; padding-bottom:6px;">'
                    f'<span class="sx-card-badge badge-neutral">{len(df_c_mes)} cierres diarios</span>'
                    f'<span class="sx-card-badge badge-yellow">Operativos: {format_cop(tot_gastos_operativos)}</span>'
                    f'<span class="sx-card-badge badge-coral">Abonos deuda: {format_cop(tot_abonos_deuda)}</span>'
                    f'<span class="sx-card-badge badge-{"green" if liquidez_neta >= 0 else "coral"}">'
                    f'Margen op.: {margen_op_pct:.1f}%</span>'
                    f'</div>',
                    unsafe_allow_html=True
                )

            with col_m3:
                pdf_bytes = generate_pdf_report(
                    mes_sel, df_c_mes, df_g_mes,
                    tot_efectivo, tot_nequi, tot_davi + tot_banco,
                    tot_caja, tot_gastos_grandes, liquidez_neta
                )
                st.download_button(
                    label=f"Exportar PDF ({mes_sel})",
                    data=pdf_bytes,
                    file_name=f"Recuento_Salexito_{mes_sel}.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )

        render_kpi_grid([
            {"label": "Efectivo", "value": format_cop(tot_efectivo), "accent": "green", "sub": "Caja física del mes"},
            {"label": "Nequi", "value": format_cop(tot_nequi), "accent": "coral", "sub": "Transferencias Nequi"},
            {"label": "Daviplata / Banco", "value": format_cop(tot_davi + tot_banco), "accent": "yellow", "sub": "Otros canales digitales"},
            {"label": "Ingresos del mes", "value": format_cop(tot_caja), "accent": "slate", "sub": f"{len(df_c_mes)} cierre(s) registrados"},
            {
                "label": "Resultado neto",
                "value": format_cop(liquidez_neta),
                "accent": "teal" if liquidez_neta >= 0 else "rose",
                "value_color": "#15803d" if liquidez_neta >= 0 else "#be123c",
                "sub": f"Gastos: {format_cop(tot_gastos_grandes)}"
            }
        ], cols_class="kpi-grid-5")

        col_t1, col_t2 = st.columns([3, 2])

        with col_t1:
            with st.container(border=True):
                render_card_header("Recuento diario de caja", f"Desglose por canal · {mes_sel}", f"{len(df_c_mes)} días", "neutral")
                rows_daily = []
                for _, r in df_c_mes.iterrows():
                    dav_ban = float(r['daviplata']) + float(r['banco'])
                    rows_daily.append(
                        f'<tr>'
                        f'<td class="date-text">{esc(r["fecha"])}</td>'
                        f'<td class="num-right">{format_cop(r["efectivo"])}</td>'
                        f'<td class="num-right">{format_cop(r["nequi"])}</td>'
                        f'<td class="num-right">{format_cop(dav_ban)}</td>'
                        f'<td class="num-right" style="font-weight:700; color:#1e1e24;">{format_cop(r["total"])}</td>'
                        f'</tr>'
                    )
                html_daily = (
                    '<div class="salexito-table-wrap"><table class="salexito-table">'
                    '<thead><tr>'
                    '<th>Fecha</th>'
                    '<th class="num-right">Efectivo</th>'
                    '<th class="num-right">Nequi</th>'
                    '<th class="num-right">Daviplata / Banco</th>'
                    '<th class="num-right">Total día</th>'
                    '</tr></thead>'
                    '<tbody>' + "".join(rows_daily) + '</tbody>'
                    '<tfoot><tr>'
                    '<td>TOTAL MES</td>'
                    f'<td class="num-right">{format_cop(tot_efectivo)}</td>'
                    f'<td class="num-right">{format_cop(tot_nequi)}</td>'
                    f'<td class="num-right">{format_cop(tot_davi + tot_banco)}</td>'
                    f'<td class="num-right" style="color:#e0443c;">{format_cop(tot_caja)}</td>'
                    '</tr></tfoot></table></div>'
                )
                st.markdown(html_daily, unsafe_allow_html=True)

        with col_t2:
            with st.container(border=True):
                render_card_header("Gastos y compras del mes", f"Movimientos registrados · {mes_sel}", format_cop(tot_gastos_grandes), "coral")
                if df_g_mes.empty:
                    st.info("No hay gastos registrados en este mes.")
                else:
                    rows_gastos = []
                    for _, r in df_g_mes.iterrows():
                        comp_badge = '<span class="badge-file">Adjunto</span>' if r['tiene_comprobante'] == 1 else ""
                        rows_gastos.append(
                            f'<tr>'
                            f'<td class="date-text">{esc(r["fecha"])}</td>'
                            f'<td>{esc(r["concepto"])}{comp_badge}</td>'
                            f'<td class="num-right" style="font-weight:700; color:#be123c;">{format_cop(abs(r["monto"]))}</td>'
                            f'</tr>'
                        )
                    html_gastos = (
                        '<div class="salexito-table-wrap"><table class="salexito-table">'
                        '<thead><tr>'
                        '<th>Fecha</th>'
                        '<th>Concepto</th>'
                        '<th class="num-right">Monto</th>'
                        '</tr></thead>'
                        '<tbody>' + "".join(rows_gastos) + '</tbody>'
                        '<tfoot><tr>'
                        '<td colspan="2">TOTAL GASTOS MES</td>'
                        f'<td class="num-right" style="color:#be123c;">{format_cop(tot_gastos_grandes)}</td>'
                        '</tr></tfoot></table></div>'
                    )
                    st.markdown(html_gastos, unsafe_allow_html=True)


# =============================================================================
# VISTA 1: CARGAR CAJA DIARIA
# =============================================================================
elif current_page == "Cargar Caja":
    with st.container(border=True):
        render_card_header(
            "Paso 1 · Subir reporte diario",
            "Adjunta el archivo de cierre diario en formato estándar (ej. 28-07-2026.xlsx).",
            "Formato .xlsx",
            "yellow"
        )
        uploaded_file = st.file_uploader("Archivo de cierre diario (.xlsx)", type=["xlsx"])

    if uploaded_file:
        summary, df_trans = parse_daily_excel(uploaded_file)
        if isinstance(df_trans, str):
            st.error(df_trans)
        else:
            st.success("Archivo procesado correctamente. Verifica la fecha, los totales y edita si es necesario antes de guardar.")

            with st.container(border=True):
                render_card_header(
                    "Paso 2 · Previsualización e integración",
                    "Confirma los códigos de pago (1: Efectivo, 2: Daviplata, 3: Nequi, 4: Banco) y guarda el cierre.",
                    uploaded_file.name,
                    "green"
                )
                col_f1, _ = st.columns([1.3, 3.7])
                with col_f1:
                    fecha_final = st.date_input("Fecha del cierre", value=datetime.strptime(summary['fecha'], "%Y-%m-%d").date())
                    fecha_str = fecha_final.strftime("%Y-%m-%d")

                render_kpi_grid([
                    {"label": "Efectivo", "value": format_cop(summary["efectivo"]), "accent": "green"},
                    {"label": "Nequi", "value": format_cop(summary["nequi"]), "accent": "coral"},
                    {"label": "Daviplata", "value": format_cop(summary["daviplata"]), "accent": "yellow"},
                    {"label": "Banco", "value": format_cop(summary["banco"]), "accent": "slate"},
                    {"label": "Total día", "value": format_cop(summary["total"]), "accent": "teal", "value_color": "#15803d"}
                ], cols_class="kpi-grid-5")

                df_edited = st.data_editor(
                    df_trans, num_rows="dynamic", use_container_width=True,
                    column_config={"codigo": st.column_config.SelectboxColumn("Código pago", options=[1, 2, 3, 4])}
                )

                st.write("")
                col_btn_save, _ = st.columns([1.8, 3.2])
                with col_btn_save:
                    if st.button("Guardar e integrar en caja mensual", type="primary", use_container_width=True):
                        trans_payload = []
                        eff = dav = neq = ban = 0.0
                        for _, row in df_edited.iterrows():
                            conc_raw = row.get('concepto')
                            ing_val = safe_float(row.get('ingreso'), 0.0)
                            gas_val = safe_float(row.get('gastos'), 0.0)
                            if (conc_raw is None or pd.isna(conc_raw) or not str(conc_raw).strip()) and ing_val == 0.0 and gas_val == 0.0:
                                continue
                            cod_val = safe_int(row.get('codigo'), 1)
                            if cod_val not in (1, 2, 3, 4):
                                cod_val = 1
                            cant_val = safe_int(row.get('cantidad'), 1)
                            sal_val = safe_float(row.get('saldo'), 0.0)
                            neto = ing_val - gas_val
                            if cod_val == 1:
                                eff += neto
                            elif cod_val == 2:
                                dav += neto
                            elif cod_val == 3:
                                neq += neto
                            elif cod_val == 4:
                                ban += neto
                            trans_payload.append({
                                "fecha": fecha_str,
                                "concepto": str(conc_raw).strip() if (conc_raw is not None and pd.notna(conc_raw)) else "",
                                "cantidad": cant_val,
                                "codigo": cod_val,
                                "ingreso": ing_val,
                                "gastos": gas_val,
                                "saldo": sal_val
                            })
                        tot = eff + dav + neq + ban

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
                        st.success(f"Cierre del día {fecha_str} guardado correctamente.")


# =============================================================================
# VISTA 2: GASTOS MENSUALES Y BALANCE DE ARRASTRE
# =============================================================================
elif current_page == "Gastos y Balance":
    df_cierres_bal = filter_from_start_month(load_cierres_diarios(), "fecha", mes_arranque)
    df_gastos_all = filter_from_start_month(load_gastos_ligeros(), "fecha", mes_arranque)
    df_deudas_bal = filter_from_start_month(load_cuentas_por_pagar(), "mes_origen", mes_arranque)

    meses_bal = set([date.today().strftime('%Y-%m')])
    if not df_cierres_bal.empty:
        meses_bal.update(pd.to_datetime(df_cierres_bal['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if not df_gastos_all.empty:
        meses_bal.update(pd.to_datetime(df_gastos_all['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if mes_arranque != "Todos":
        meses_bal = {m for m in meses_bal if m >= mes_arranque} or {mes_arranque}
    meses_bal_sorted = sorted(list(meses_bal))

    with st.container(border=True):
        col_b_hdr1, col_b_hdr2 = st.columns([3.5, 1.3], vertical_alignment="bottom")
        with col_b_hdr1:
            sub_arranque = f" · Arranque limpio desde {mes_arranque}" if mes_arranque != "Todos" else ""
            st.markdown(
                '<div class="sx-card-title">Estado de ahorro y balance acumulado</div>'
                f'<div class="sx-card-sub">Arrastre, resultado del período y balance real descontando cuentas por pagar{esc(sub_arranque)}.</div>',
                unsafe_allow_html=True
            )
        with col_b_hdr2:
            mes_balance_sel = st.selectbox("Mes de corte", meses_bal_sorted, index=len(meses_bal_sorted) - 1, key="mes_corte_gastos")

    bal = calcular_resumen_balance_general(df_cierres_bal, df_gastos_all, df_deudas_bal, mes_corte=mes_balance_sel)

    render_kpi_grid([
        {
            "label": "Arrastre meses previos",
            "value": format_cop(bal["saldo_anterior"]),
            "accent": "green" if bal['saldo_anterior'] >= 0 else "rose",
            "value_color": "#1e1e24" if bal['saldo_anterior'] >= 0 else "#be123c",
            "sub": f"Saldo antes de {mes_balance_sel}"
        },
        {
            "label": f"Resultado {mes_balance_sel}",
            "value": format_cop(bal["flujo_mes"]),
            "accent": "green" if bal['flujo_mes'] >= 0 else "rose",
            "value_color": "#15803d" if bal['flujo_mes'] >= 0 else "#be123c",
            "sub": f"Ing: {format_cop(bal['ingresos_mes'])} · Op: {format_cop(bal['gastos_operativos_mes'])}"
        },
        {
            "label": f"Deuda nueva vs. pagada ({mes_balance_sel})",
            "value": f"+{format_cop(bal['deuda_nueva_mes'])} / -{format_cop(bal['pagos_deuda_mes'])}",
            "accent": "yellow",
            "sub": f"Adquirida: {format_cop(bal['deuda_nueva_mes'])} · Abonada: {format_cop(bal['pagos_deuda_mes'])}"
        },
        {
            "label": "Balance neto al corte",
            "value": format_cop(bal["balance_neto_al_corte"]),
            "accent": "slate" if bal['balance_neto_al_corte'] >= 0 else "rose",
            "value_color": "#1e1e24" if bal['balance_neto_al_corte'] >= 0 else "#be123c",
            "sub": f"Bruto: {format_cop(bal['acumulado_al_cierre_mes'])} · Deudas: -{format_cop(bal['deudas_pendientes_corte'])}"
        }
    ], cols_class="kpi-grid-4")

    df_m_corte = bal["df_mensual"]
    if not df_m_corte.empty:
        df_m_corte = df_m_corte[df_m_corte['mes_año'] <= mes_balance_sel].copy()
        with st.expander(f"Ver desglose mes a mes hasta {mes_balance_sel}"):
            rows_mini = []
            for _, rm in df_m_corte.iterrows():
                flujo_v = float(rm['Flujo_Mes'])
                es_pos = flujo_v > 0
                c_flujo = "#15803d" if es_pos else "#be123c"
                estado_html = '<span class="badge-ok">Positivo</span>' if es_pos else '<span class="badge-pending">Negativo</span>'
                rows_mini.append(
                    f'<tr>'
                    f'<td class="date-text">{esc(rm["mes_año"])}</td>'
                    f'<td class="num-right">{format_cop(rm["Ingresos"])}</td>'
                    f'<td class="num-right">{format_cop(rm["Gastos"])}</td>'
                    f'<td class="num-right" style="font-weight:700; color:{c_flujo};">{format_cop(flujo_v)}</td>'
                    f'<td class="num-right" style="font-weight:700;">{format_cop(rm["Ahorro_Acumulado_Global"])}</td>'
                    f'<td style="text-align:center;">{estado_html}</td>'
                    f'</tr>'
                )
            html_mini = (
                '<div class="salexito-table-wrap"><table class="salexito-table">'
                '<thead><tr>'
                '<th>Mes</th>'
                '<th class="num-right">Ingresos</th>'
                '<th class="num-right">Gastos</th>'
                '<th class="num-right">Resultado mes</th>'
                '<th class="num-right">Balance acumulado</th>'
                '<th style="text-align:center;">Estado</th>'
                '</tr></thead><tbody>' + "".join(rows_mini) + '</tbody></table></div>'
            )
            st.markdown(html_mini, unsafe_allow_html=True)

    st.write("")
    with st.container(border=True):
        render_card_header("Registrar gasto o compra", "Registra egresos operativos, mercancía o pagos con comprobante opcional.", "Nuevo egreso", "coral")
        with st.form("form_gastos_clean", clear_on_submit=True):
            col_g1, col_g2, col_g3 = st.columns(3)
            with col_g1:
                fecha_gasto = st.date_input("Fecha", value=date.today())
            with col_g2:
                categoria_gasto = st.selectbox("Categoría", ["Arriendo", "Servicios (Agua/Luz/Gas)", "Internet/Teléfono", "Mercancía/Proveedores", "Pago Deuda/Terceros", "Otro"])
            with col_g3:
                monto_gasto = st.number_input(
                    "Monto en pesos ($)",
                    min_value=0.0,
                    step=1000.0,
                    value=None,
                    placeholder="Ej: 50000"
                )

            col_g4, col_g5 = st.columns([2, 2])
            with col_g4:
                concepto_gasto = st.text_input("Concepto / Proveedor")
            with col_g5:
                uploaded_comprobante = st.file_uploader("Comprobante opcional (Imagen o PDF)", type=["pdf", "png", "jpg", "jpeg", "webp"])

            submitted = st.form_submit_button("Registrar gasto mensual", type="primary")

            if submitted and monto_gasto is not None and monto_gasto > 0 and concepto_gasto.strip():
                conc_upper = concepto_gasto.upper().strip()
                if "SALDO NEGATIVO" in conc_upper:
                    st.warning("Regla contable: evita registrar 'SALDO NEGATIVO' como gasto doble. Si el mes quedó en negativo o se cubrió con préstamo, regístralo en 'Cuentas por Pagar'.")
                if categoria_gasto == "Pago Deuda/Terceros":
                    st.info("Tip: los abonos registrados desde 'Cuentas por Pagar' se sincronizan automáticamente aquí para evitar duplicados.")
                comprobante_json = encode_file_to_json(uploaded_comprobante)
                with engine.begin() as conn:
                    conn.execute(text("""
                        INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria, comprobante)
                        VALUES (:fecha, :concepto, :monto, :categoria, :comprobante);
                    """), {
                        "fecha": fecha_gasto.strftime("%Y-%m-%d"),
                        "concepto": conc_upper,
                        "monto": -abs(float(monto_gasto)),
                        "categoria": categoria_gasto,
                        "comprobante": comprobante_json
                    })
                st.cache_data.clear()
                st.success(f"Gasto '{concepto_gasto}' registrado correctamente.")
                st.rerun()

    st.write("")

    @fragment_decorator
    def render_gastos_editor_y_visor():
        with st.container(border=True):
            render_card_header("Edición, filtros y comprobantes", "Filtra por categoría o rango de fechas, edita en tabla y gestiona soportes.", "Base de gastos", "neutral")
            df_g_local = load_gastos_ligeros()

            if df_g_local.empty:
                st.info("No hay gastos registrados todavía.")
                return

            df_gastos_display = df_g_local.copy()
            df_gastos_display['tiene_comprobante_str'] = df_gastos_display['tiene_comprobante'].map({1: "Adjunto", 0: "—"})
            df_gastos_display['fecha_dt'] = pd.to_datetime(df_gastos_display['fecha'], errors='coerce')

            hoy = date.today()
            primer_dia_mes = hoy.replace(day=1)

            col_flt1, col_flt2, col_flt3 = st.columns([1.5, 2, 1.4], vertical_alignment="bottom")
            with col_flt1:
                cats_list = ["Todas"] + sorted([str(c) for c in df_gastos_display['categoria'].unique() if pd.notna(c)])
                cat_filtro = st.selectbox("Categoría", cats_list, key="filtro_cat_gastos")

            with col_flt2:
                rango_fechas = st.date_input(
                    "Rango de fechas (Inicio – Fin)",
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
                render_kpi_grid([
                    {"label": "Total filtrado", "value": format_cop(tot_filtrado), "accent": "yellow"}
                ], cols_class="kpi-grid-1")

            st.write("")
            df_gastos_filtrado = df_gastos_filtrado.copy()
            df_gastos_filtrado['monto_abs'] = df_gastos_filtrado['monto'].abs()
            df_gastos_edited = st.data_editor(
                df_gastos_filtrado[['id', 'fecha', 'concepto', 'monto_abs', 'categoria', 'tiene_comprobante_str']],
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "id": st.column_config.NumberColumn("ID", disabled=True),
                    "fecha": st.column_config.TextColumn("Fecha (AAAA-MM-DD)", required=True),
                    "concepto": st.column_config.TextColumn("Concepto / Proveedor", required=True),
                    "monto_abs": st.column_config.NumberColumn("Monto ($)", format="$%d", min_value=0.0, required=True),
                    "categoria": st.column_config.SelectboxColumn("Categoría", options=["Arriendo", "Servicios (Agua/Luz/Gas)", "Internet/Teléfono", "Mercancía/Proveedores", "Pago Deuda/Terceros", "Otro"], required=True),
                    "tiene_comprobante_str": st.column_config.TextColumn("Comprobante", disabled=True)
                },
                key="gastos_editor_table"
            )

            st.write("")
            col_e1, col_e2 = st.columns([1.3, 2.5])
            with col_e1:
                if st.button("Guardar cambios en gastos", type="primary", use_container_width=True):
                    original_ids = set(df_gastos_filtrado['id'].dropna().astype(int).tolist())
                    edited_ids = set(df_gastos_edited['id'].dropna().astype(int).tolist())
                    gastos_eliminados = [{"id": int(x)} for x in (original_ids - edited_ids)]

                    updates_list = []
                    inserts_list = []
                    for _, r in df_gastos_edited.iterrows():
                        g_id = r['id']
                        m_val = -abs(safe_float(r.get('monto_abs'), 0.0))

                        if pd.notna(g_id):
                            updates_list.append({
                                "fecha": str(r['fecha']).strip(),
                                "concepto": str(r['concepto']).upper().strip(),
                                "monto": m_val,
                                "categoria": str(r['categoria']).strip(),
                                "id": int(g_id)
                            })
                        elif str(r.get('concepto', '')).strip():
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
                    st.success("Gastos actualizados correctamente.")
                    st.rerun()

            with col_e2:
                with st.expander("Ver, descargar o adjuntar comprobantes"):
                    df_con_comp = df_g_local[df_g_local['tiene_comprobante'] == 1]
                    if not df_con_comp.empty:
                        options_dict = {f"[{r['fecha']}] {r['concepto']} ({format_cop(abs(r['monto']))})": int(r['id']) for _, r in df_con_comp.iterrows()}
                        selected_label = st.selectbox("Ver comprobante adjunto", list(options_dict.keys()), key="ver_comp_sel")
                        selected_id = options_dict[selected_label]
                        raw_comp_str = load_single_comprobante(selected_id)
                        file_info = decode_comprobante_json(raw_comp_str)
                        if file_info:
                            st.download_button(
                                label=f"Descargar {file_info['name']}",
                                data=file_info['bytes'],
                                file_name=file_info['name'],
                                mime=file_info['type']
                            )
                            if file_info['type'].startswith("image/"):
                                st.image(file_info['bytes'], caption=file_info['name'], use_container_width=True)

                    st.markdown("---")
                    options_edit = {f"[{r['fecha']}] {r['concepto']} ({format_cop(abs(r['monto']))})": int(r['id']) for _, r in df_g_local.iterrows()}
                    selected_edit_label = st.selectbox("Adjuntar o reemplazar comprobante", list(options_edit.keys()), key="adj_comp_sel")
                    new_file = st.file_uploader("Archivo comprobante", type=["pdf", "png", "jpg", "jpeg", "webp"], key="edit_uploader")
                    if st.button("Guardar comprobante"):
                        if new_file:
                            new_json = encode_file_to_json(new_file)
                            with engine.begin() as conn:
                                conn.execute(text("UPDATE gastos_mensuales SET comprobante = :comp WHERE id = :id;"), {"comp": new_json, "id": options_edit[selected_edit_label]})
                            st.cache_data.clear()
                            st.success("Comprobante guardado.")
                            st.rerun()

    render_gastos_editor_y_visor()


# =============================================================================
# VISTA 3: PRESUPUESTOS
# =============================================================================
elif current_page == "Presupuestos":
    df_pres_all = load_presupuestos_all()
    df_cierres_aux = load_cierres_diarios()

    meses_disponibles = []
    if not df_cierres_aux.empty and 'fecha' in df_cierres_aux.columns:
        df_cierres_aux['mes_año'] = pd.to_datetime(df_cierres_aux['fecha']).dt.strftime('%Y-%m')
        meses_disponibles = list(df_cierres_aux['mes_año'].unique())

    mes_actual_str = date.today().strftime('%Y-%m')
    if mes_actual_str not in meses_disponibles:
        meses_disponibles.append(mes_actual_str)

    # Incluir también el mes siguiente para poder crear el presupuesto
    # del próximo mes antes de que empiece (p. ej. enero en diciembre).
    _hoy = date.today()
    _anio_sig = _hoy.year + (1 if _hoy.month == 12 else 0)
    _mes_sig = 1 if _hoy.month == 12 else _hoy.month + 1
    mes_siguiente_str = f"{_anio_sig:04d}-{_mes_sig:02d}"
    if mes_siguiente_str not in meses_disponibles:
        meses_disponibles.append(mes_siguiente_str)

    if not df_pres_all.empty and 'mes' in df_pres_all.columns:
        for m in df_pres_all['mes'].unique():
            # Solo meses válidos YYYY-MM (evita valores nulos tipo 'nan'
            # de registros antiguos en el selector).
            if m and re.match(r'^\d{4}-\d{2}$', str(m).strip()) and str(m).strip() not in meses_disponibles:
                meses_disponibles.append(str(m).strip())

    with st.container(border=True):
        col_p1, col_p2 = st.columns([1.4, 3.6], vertical_alignment="bottom")
        with col_p1:
            mes_pres_sel = st.selectbox("Mes del presupuesto", sorted(meses_disponibles, reverse=True), key="sb_mes_presupuesto")
        with col_p2:
            st.markdown(
                f'<div style="padding-bottom:8px;">'
                f'<span class="sx-card-badge badge-yellow">Período seleccionado: {esc(mes_pres_sel)}</span>'
                f'</div>',
                unsafe_allow_html=True
            )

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

    with st.container(border=True):
        render_card_header("Detalle de rubros presupuestados", "Edita los valores planeados vs. ejecutados directamente en la tabla.", mes_pres_sel, "neutral")
        df_pres_edited = st.data_editor(
            df_pres_input,
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "concepto": st.column_config.TextColumn("Concepto / Rubro", required=True),
                "valor_inicial": st.column_config.NumberColumn("Valor inicial ($)", format="$%d", min_value=0.0, default=0.0),
                "valor_final": st.column_config.NumberColumn("Valor final ($)", format="$%d", min_value=0.0, default=0.0)
            },
            key="presupuesto_data_editor"
        )

        tot_pres_inicial = float(df_pres_edited['valor_inicial'].sum()) if not df_pres_edited.empty else 0.0
        tot_pres_final = float(df_pres_edited['valor_final'].sum()) if not df_pres_edited.empty else 0.0
        tot_pres_diff = tot_pres_final - tot_pres_inicial

        st.write("")
        col_pa1, col_pa2, _ = st.columns([1.4, 1.4, 2.2])
        with col_pa1:
            if st.button("Guardar presupuesto del mes", type="primary", use_container_width=True):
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
                # Asegurar la tabla de presupuestos con el esquema correcto
                # (mes/concepto/valor_inicial/valor_final) antes de guardar.
                # La tabla puede existir de una versión anterior sin alguna
                # de estas columnas, por eso se agregan si faltan.
                if db_type == "postgres":
                    with engine.begin() as conn:
                        conn.execute(text("CREATE TABLE IF NOT EXISTS presupuestos_mensuales (id SERIAL PRIMARY KEY, mes VARCHAR(20), concepto TEXT, valor_inicial FLOAT, valor_final FLOAT);"))
                        conn.execute(text("ALTER TABLE presupuestos_mensuales ADD COLUMN IF NOT EXISTS mes VARCHAR(20);"))
                        conn.execute(text("ALTER TABLE presupuestos_mensuales ADD COLUMN IF NOT EXISTS concepto TEXT;"))
                        conn.execute(text("ALTER TABLE presupuestos_mensuales ADD COLUMN IF NOT EXISTS valor_inicial FLOAT;"))
                        conn.execute(text("ALTER TABLE presupuestos_mensuales ADD COLUMN IF NOT EXISTS valor_final FLOAT;"))
                    try:
                        with engine.begin() as conn:
                            conn.execute(text("CREATE SEQUENCE IF NOT EXISTS presupuestos_mensuales_id_seq;"))
                            conn.execute(text("ALTER TABLE presupuestos_mensuales ALTER COLUMN id SET DEFAULT nextval('presupuestos_mensuales_id_seq');"))
                            conn.execute(text("SELECT setval('presupuestos_mensuales_id_seq', COALESCE((SELECT MAX(id) FROM presupuestos_mensuales), 0) + 1, false);"))
                    except Exception:
                        pass
                else:
                    with engine.begin() as conn:
                        conn.execute(text("CREATE TABLE IF NOT EXISTS presupuestos_mensuales (id INTEGER PRIMARY KEY AUTOINCREMENT, mes TEXT, concepto TEXT, valor_inicial REAL, valor_final REAL);"))
                with engine.begin() as conn:
                    conn.execute(text("DELETE FROM presupuestos_mensuales WHERE mes = :mes"), {"mes": mes_pres_sel})
                    if pres_payload:
                        conn.execute(text("""
                            INSERT INTO presupuestos_mensuales (mes, concepto, valor_inicial, valor_final)
                            VALUES (:mes, :concepto, :valor_inicial, :valor_final);
                        """), pres_payload)
                st.cache_data.clear()
                st.success(f"Presupuesto de {mes_pres_sel} guardado.")
                st.rerun()

        with col_pa2:
            pdf_pres_bytes = generate_pdf_presupuesto(mes_pres_sel, df_pres_edited, tot_pres_inicial, tot_pres_final, tot_pres_diff)
            st.download_button(
                label="Exportar PDF",
                data=pdf_pres_bytes,
                file_name=f"Presupuesto_Salexito_{mes_pres_sel}.pdf",
                mime="application/pdf",
                use_container_width=True
            )

    render_kpi_grid([
        {"label": "Total presupuestado", "value": format_cop(tot_pres_inicial), "accent": "yellow", "sub": "Monto planeado"},
        {"label": "Total ejecutado", "value": format_cop(tot_pres_final), "accent": "green", "sub": "Monto real"},
        {
            "label": "Variación",
            "value": format_cop(tot_pres_diff),
            "accent": "coral" if tot_pres_diff != 0 else "slate",
            "value_color": "#be123c" if tot_pres_diff > 0 else "#15803d",
            "sub": "Diferencia vs. presupuesto"
        }
    ], cols_class="kpi-grid-3")


# =============================================================================
# VISTA 4: BALANCE Y MÉTRICAS
# =============================================================================
elif current_page == "Balance y Métricas":
    df_cierres_m = filter_from_start_month(load_cierres_diarios(), "fecha", mes_arranque)
    df_gastos_m = filter_from_start_month(load_gastos_ligeros(), "fecha", mes_arranque)
    df_deudas_m = filter_from_start_month(load_cuentas_por_pagar(), "mes_origen", mes_arranque)

    bal_global = calcular_resumen_balance_general(df_cierres_m, df_gastos_m, df_deudas_m)

    render_kpi_grid([
        {
            "label": "Ingresos del período",
            "value": format_cop(bal_global["ingresos_totales"]),
            "accent": "coral",
            "sub": f"Gastos op.: {format_cop(bal_global['gastos_operativos_total'])} · Margen: {bal_global['margen_operativo_global_pct']:.1f}%"
        },
        {
            "label": "Balance sin deudas",
            "value": format_cop(bal_global["balance_bruto_total"]),
            "accent": "green" if bal_global['balance_bruto_total'] >= 0 else "rose",
            "sub": f"Abonos deuda: {format_cop(bal_global['pagos_deuda_total'])}"
        },
        {
            "label": "Deudas pendientes",
            "value": format_cop(bal_global["deudas_pendientes_total"]),
            "accent": "amber",
            "sub": "Saldo por pagar"
        },
        {
            "label": "Balance neto real",
            "value": format_cop(bal_global["balance_neto_con_deudas"]),
            "accent": "slate" if bal_global['balance_neto_con_deudas'] >= 0 else "rose",
            "value_color": "#15803d" if bal_global['balance_neto_con_deudas'] >= 0 else "#be123c",
            "sub": "Balance sin deudas − Deudas"
        }
    ], cols_class="kpi-grid-4")

    df_flujo = bal_global["df_mensual"]
    if not df_flujo.empty:
        col_g_left, col_g_right = st.columns([1.45, 1])
        with col_g_left:
            with st.container(border=True):
                render_card_header("Evolución mensual", "Ingresos, gastos y balance acumulado real", "Tendencia", "coral")
                fig_evo = go.Figure()
                fig_evo.add_trace(go.Bar(x=df_flujo['mes_año'], y=df_flujo['Ingresos'], name='Ingresos', marker_color='#16a34a'))
                fig_evo.add_trace(go.Bar(x=df_flujo['mes_año'], y=df_flujo['Gastos'], name='Gastos', marker_color='#ffd54f'))
                fig_evo.add_trace(go.Scatter(x=df_flujo['mes_año'], y=df_flujo['Ahorro_Acumulado_Global'], name='Balance acumulado', mode='lines+markers', line=dict(color='#ff5a52', width=2.5)))
                fig_evo.update_layout(barmode='group')
                apply_chart_theme(fig_evo, height=340, legend_top=True)
                st.plotly_chart(fig_evo, use_container_width=True)

        with col_g_right:
            with st.container(border=True):
                render_card_header("Gastos por categoría", "Distribución porcentual del gasto", "Categorías", "yellow")
                if not df_gastos_m.empty:
                    df_cat_sum = df_gastos_m.assign(monto_abs=df_gastos_m['monto'].abs()).groupby('categoria')['monto_abs'].sum().reset_index()
                    palette_salexito = ['#ff5a52', '#ffd54f', '#1e1e24', '#15803d', '#fb923c', '#94a3b8']
                    fig_pie = px.pie(df_cat_sum, values='monto_abs', names='categoria', hole=0.58, color_discrete_sequence=palette_salexito)
                    dark_text_colors = ['#1e1e24' if palette_salexito[i % len(palette_salexito)] in ('#ffd54f', '#94a3b8', '#fb923c') else '#ffffff' for i in range(len(df_cat_sum))]
                    fig_pie.update_traces(textposition='inside', textinfo='percent', textfont=dict(color=dark_text_colors, size=11, family="Plus Jakarta Sans, Inter, sans-serif"))
                    apply_chart_theme(fig_pie, height=340, legend_top=False)
                    fig_pie.update_layout(legend=dict(orientation="h", yanchor="top", y=-0.05, xanchor="center", x=0.5, font=dict(size=11)))
                    st.plotly_chart(fig_pie, use_container_width=True)
                else:
                    st.info("Sin gastos registrados para categorizar.")

        st.write("")
        with st.container(border=True):
            render_card_header("Histórico mensual: resultado vs. acumulado", "Consolidado histórico mes a mes", f"{len(df_flujo)} meses", "neutral")
            rows_flujo = []
            for _, r in df_flujo.iterrows():
                c_f = "#15803d" if r['Flujo_Mes'] >= 0 else "#be123c"
                c_a = "#1e1e24" if r['Ahorro_Acumulado_Global'] >= 0 else "#be123c"
                signo = "+" if r['Flujo_Mes'] > 0 else ""
                rows_flujo.append(
                    f'<tr>'
                    f'<td class="date-text">{esc(r["mes_año"])}</td>'
                    f'<td class="num-right">{format_cop(r["Ingresos"])}</td>'
                    f'<td class="num-right">{format_cop(r["Gastos"])}</td>'
                    f'<td class="num-right" style="font-weight:700; color:{c_f};">{signo}{format_cop(r["Flujo_Mes"])}</td>'
                    f'<td class="num-right" style="font-weight:700; color:{c_a};">{format_cop(r["Ahorro_Acumulado_Global"])}</td>'
                    f'</tr>'
                )

            html_flujo = (
                '<div class="salexito-table-wrap"><table class="salexito-table">'
                '<thead><tr>'
                '<th>Mes</th>'
                '<th class="num-right">Ingresos caja</th>'
                '<th class="num-right">Gastos mes</th>'
                '<th class="num-right">Resultado mes</th>'
                '<th class="num-right">Balance acumulado</th>'
                '</tr></thead><tbody>' + "".join(rows_flujo) + '</tbody></table></div>'
            )
            st.markdown(html_flujo, unsafe_allow_html=True)

    if not df_cierres_m.empty:
        st.write("")
        with st.container(border=True):
            c_tmp = df_cierres_m.copy()
            c_tmp['mes'] = pd.to_datetime(c_tmp['fecha'], errors='coerce').dt.strftime('%Y-%m')
            meses_m_disp = sorted(c_tmp['mes'].dropna().unique())
            col_sel_d1, col_sel_d2 = st.columns([3.5, 1.3], vertical_alignment="bottom")
            with col_sel_d2:
                mes_sel_graf = st.selectbox("Mes a inspeccionar", meses_m_disp, index=len(meses_m_disp) - 1, key="metricas_mes_diario")
            df_c_graf = c_tmp[c_tmp['mes'] == mes_sel_graf].copy()
            prom_dia = df_c_graf['total'].mean() if not df_c_graf.empty else 0.0
            with col_sel_d1:
                st.markdown(
                    f'<div class="sx-card-title">Facturación diaria ({esc(mes_sel_graf)})</div>'
                    f'<div class="sx-card-sub">Promedio diario: {format_cop(prom_dia)}</div>',
                    unsafe_allow_html=True
                )

            fig_bar = px.bar(
                df_c_graf, x="fecha", y="total", text_auto='.2s',
                labels={"fecha": "Día", "total": "Facturación ($)"},
                color_discrete_sequence=['#ff5a52']
            )
            if prom_dia > 0:
                fig_bar.add_hline(y=prom_dia, line_dash="dash", line_color="#15803d", annotation_text="Promedio")
            apply_chart_theme(fig_bar, height=310, legend_top=False)
            st.plotly_chart(fig_bar, use_container_width=True)

    st.write("")
    with st.container(border=True):
        render_card_header("Estado de cuentas por pagar activas", "Progreso de abonos vs. saldo pendiente", "Obligaciones", "coral")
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
                    labels={"value": "Monto ($)", "concepto": "Acreedor / Concepto", "variable": "Estado"},
                    color_discrete_map={"monto_abonado": "#16a34a", "Pendiente": "#ff5a52"}
                )
                apply_chart_theme(fig_deudas, height=320, legend_top=True)
                st.plotly_chart(fig_deudas, use_container_width=True)
            else:
                st.success("No hay deudas pendientes por pagar.")
        else:
            st.info("No hay deudas registradas.")


# =============================================================================
# VISTA 5: EDICIÓN / HISTÓRICO DE CIERRES
# =============================================================================
elif current_page == "Histórico":
    df_all = load_cierres_diarios().sort_values(by="fecha", ascending=False)

    with st.container(border=True):
        render_card_header(
            "Histórico de cierres diarios",
            "Edita directamente cualquier cierre diario si hubo un ajuste en fecha, efectivo, Nequi, Daviplata o banco.",
            f"{len(df_all)} registros",
            "neutral"
        )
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

            st.write("")
            col_hb1, _ = st.columns([1.8, 3.2])
            with col_hb1:
                if st.button("Guardar cambios en cierres diarios", type="primary", use_container_width=True):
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
                    st.success("Cierres de caja actualizados correctamente.")
                    st.rerun()
        else:
            st.info("No hay cierres registrados en el histórico.")


# =============================================================================
# VISTA 6: CUENTAS POR PAGAR (FILTROS AVANZADOS, PDF FILTRADO Y ZERO DUPLICADOS)
# =============================================================================
elif current_page == "Cuentas por Pagar":
    with st.expander("➕ Registrar nueva deuda (incluye préstamos o saldo faltante del mes)"):
        st.caption("Si un mes no alcanzó para pagar arriendo o servicios, o alguien prestó plata para cubrirlo, regístralo aquí (no como 'SALDO NEGATIVO' en gastos) para evitar doble conteo.")
        with st.form("form_nueva_deuda", clear_on_submit=True):
            c_d1, c_d2, c_d3 = st.columns(3)
            with c_d1:
                mes_origen = st.text_input("Mes de origen (Ej: 2026-12)", value=date.today().strftime('%Y-%m'))
            with c_d2:
                concepto_deuda = st.text_input("Concepto / Acreedor")
            with c_d3:
                monto_total_deuda = st.number_input("Monto total ($)", min_value=0.0, step=1000.0, format="%d", value=None)

            if st.form_submit_button("Guardar deuda", type="primary"):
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
                    st.success("Deuda registrada correctamente.")
                    st.rerun()

    df_deudas = load_cuentas_por_pagar()

    if df_deudas.empty:
        with st.container(border=True):
            st.info("No hay deudas registradas todavía.")
    else:
        df_pendientes = df_deudas[df_deudas['estado'] != 'Saldada'].copy()

        if not df_pendientes.empty:
            st.write("")
            with st.container(border=True):
                render_card_header("Registrar abono a deuda activa", "Aplica un abono parcial o total y sincronízalo con Gastos Mensuales.", f"{len(df_pendientes)} activas", "green")
                opciones_selector = []
                pendientes_records = df_pendientes.to_dict('records')
                for r in pendientes_records:
                    falta = max(0.0, float(r['monto_total']) - float(r['monto_abonado']))
                    opciones_selector.append(f"[{r['mes_origen']}] {r['concepto']} — Falta: {format_cop(falta)}")

                with st.form("form_registro_abono", clear_on_submit=True):
                    col_ab1, col_ab2, col_ab3, col_ab4 = st.columns([2.4, 1.1, 1.1, 1.1], vertical_alignment="bottom")
                    with col_ab1:
                        deuda_sel = st.selectbox("Deuda a abonar", opciones_selector)
                    with col_ab2:
                        monto_abono = st.number_input("Monto a abonar ($)", min_value=0.0, step=1000.0, format="%d", value=None)
                    with col_ab3:
                        fecha_abono = st.date_input("Fecha del abono", value=date.today())
                    with col_ab4:
                        submit_abono = st.form_submit_button("Aplicar abono", type="primary", use_container_width=True)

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
                            st.warning(f"Ya existe un abono el {fecha_str} por {format_cop(monto_val)} para esta deuda. No se duplicó.")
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
                            st.success("Abono aplicado y sincronizado con Gastos Mensuales.")
                            st.rerun()

        st.write("")

        @fragment_decorator
        def render_explorador_deudas():
            with st.container(border=True):
                render_card_header("Explorador y filtros de obligaciones", "Filtra por mes, estado o concepto y exporta el listado exacto a PDF.", "Control", "neutral")
                df_d_base = filter_from_start_month(load_cuentas_por_pagar(), "mes_origen", mes_arranque)

                meses_deudas = ["Todos"] + sorted([str(m) for m in df_d_base['mes_origen'].dropna().unique() if str(m).strip()], reverse=True)

                f_col1, f_col2, f_col3, f_col4 = st.columns([1.2, 1.2, 1.8, 1.2], vertical_alignment="bottom")
                with f_col1:
                    filtro_mes_d = st.selectbox("Mes de origen", meses_deudas, key="filtro_deudas_mes")
                with f_col2:
                    filtro_estado_d = st.selectbox("Estado", ["Todas", "Pendiente", "Saldada"], key="filtro_deudas_estado")
                with f_col3:
                    filtro_texto_d = st.text_input("Buscar concepto", placeholder="Ej: Ana, Fotocopiadora...", key="filtro_deudas_txt")

                df_filtrado = df_d_base.copy()
                if filtro_mes_d != "Todos":
                    df_filtrado = df_filtrado[df_filtrado['mes_origen'].astype(str).str.strip() == filtro_mes_d]
                if filtro_estado_d != "Todas":
                    df_filtrado = df_filtrado[df_filtrado['estado'].astype(str).str.strip() == filtro_estado_d]
                if filtro_texto_d.strip():
                    df_filtrado = df_filtrado[df_filtrado['concepto'].astype(str).str.contains(filtro_texto_d.strip(), case=False, na=False)]

                filtro_etiqueta = f"Mes: {filtro_mes_d} | Estado: {filtro_estado_d}" + (f" | Búsqueda: '{filtro_texto_d.strip()}'" if filtro_texto_d.strip() else "")

                with f_col4:
                    if not df_filtrado.empty:
                        pdf_filtrado_bytes = generate_pdf_deudas(df_filtrado, filtro_desc=filtro_etiqueta)
                        nombre_pdf = f"Deudas_{filtro_mes_d}_{filtro_estado_d}.pdf".replace(" ", "_")
                        st.download_button(
                            label="Exportar PDF",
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

                render_kpi_grid([
                    {"label": "Total filtrado", "value": format_cop(tot_f_global), "accent": "yellow", "sub": f"{len(df_filtrado)} obligación(es)"},
                    {"label": "Total abonado", "value": format_cop(tot_f_abonado), "accent": "green", "sub": f"Avance: {pct_pagado:.1f}%"},
                    {"label": "Saldo pendiente", "value": format_cop(tot_f_pendiente), "accent": "coral", "value_color": "#be123c", "sub": "Por pagar según filtro"},
                    {"label": "Progreso de pago", "value": f"{pct_pagado:.1f}%", "accent": "slate", "sub": f"{filtro_mes_d} · {filtro_estado_d}"}
                ], cols_class="kpi-grid-4")

                rows_deudas = []
                for _, r in df_filtrado.iterrows():
                    tot = float(r['monto_total'])
                    abo = float(r['monto_abonado'])
                    pen = max(0.0, tot - abo)
                    pagos_list = parse_historial_pagos(r.get('historial_pagos', ''))
                    if pagos_list:
                        hist_badges = "".join([
                            f'<span class="abono-chip">{esc(f)}: <b>{format_cop(m)}</b></span>'
                            for f, m in pagos_list
                        ])
                    else:
                        hist_badges = '<span style="color:#94a3b8; font-size:0.75rem;">Sin abonos</span>'

                    es_saldada = str(r['estado']).strip() == 'Saldada'
                    estado_badge = f'<span class="badge-ok">{esc(r["estado"])}</span>' if es_saldada else f'<span class="badge-pending">{esc(r["estado"])}</span>'

                    rows_deudas.append(
                        f'<tr>'
                        f'<td class="date-text">{esc(r["mes_origen"])}</td>'
                        f'<td style="font-weight:600;">{esc(r["concepto"])}</td>'
                        f'<td class="num-right">{format_cop(tot)}</td>'
                        f'<td class="num-right" style="color:#15803d; font-weight:600;">{format_cop(abo)}</td>'
                        f'<td class="num-right" style="color:#be123c; font-weight:700;">{format_cop(pen)}</td>'
                        f'<td>{hist_badges}</td>'
                        f'<td style="text-align:center;">{estado_badge}</td>'
                        f'</tr>'
                    )

                html_deudas = (
                    '<div class="salexito-table-wrap"><table class="salexito-table">'
                    '<thead><tr>'
                    '<th>Mes</th>'
                    '<th>Concepto</th>'
                    '<th class="num-right">Monto total</th>'
                    '<th class="num-right">Abonado</th>'
                    '<th class="num-right">Pendiente</th>'
                    '<th>Historial de abonos</th>'
                    '<th style="text-align:center;">Estado</th>'
                    '</tr></thead>'
                    '<tbody>' + "".join(rows_deudas) + '</tbody>'
                    '<tfoot><tr>'
                    '<td colspan="2">TOTALES DE LA SELECCIÓN</td>'
                    f'<td class="num-right">{format_cop(tot_f_global)}</td>'
                    f'<td class="num-right" style="color:#15803d;">{format_cop(tot_f_abonado)}</td>'
                    f'<td class="num-right" style="color:#be123c;">{format_cop(tot_f_pendiente)}</td>'
                    '<td colspan="2"></td>'
                    '</tr></tfoot></table></div>'
                )

                st.markdown(html_deudas, unsafe_allow_html=True)

        render_explorador_deudas()

        st.write("")
        with st.expander("Modo edición de deudas (corregir montos, fechas o eliminar abonos)"):
            st.caption("Al guardar, el sistema depura abonos repetidos en la misma fecha y valor, recalcula el saldo y sincroniza Gastos Mensuales en un solo lote.")

            df_editor_deudas = st.data_editor(
                df_deudas[['id', 'mes_origen', 'concepto', 'monto_total', 'monto_abonado', 'historial_pagos', 'estado']],
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "id": st.column_config.NumberColumn("ID", disabled=True),
                    "mes_origen": st.column_config.TextColumn("Mes origen", required=True),
                    "concepto": st.column_config.TextColumn("Concepto", required=True),
                    "monto_total": st.column_config.NumberColumn("Total ($)", format="%d", required=True),
                    "monto_abonado": st.column_config.NumberColumn("Abonado (Auto)", disabled=True),
                    "historial_pagos": st.column_config.TextColumn("Historial (AAAA-MM-DD: $Valor)"),
                    "estado": st.column_config.TextColumn("Estado (Auto)", disabled=True)
                },
                key="tabla_edicion_deudas"
            )

            st.write("")
            col_ed_btn1, col_ed_btn2 = st.columns([1.5, 1.5])
            with col_ed_btn1:
                if st.button("Guardar cambios en deudas", type="primary", use_container_width=True):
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
                            # Preservar comprobantes antes de reemplazar los abonos en gastos_mensuales
                            comp_map = {}
                            conceptos_buscar = [c_nuevo]
                            if pd.notna(r['id']):
                                old_row = df_deudas[df_deudas['id'] == int(r['id'])].iloc[0]
                                c_anterior = f"Abono a deuda: {str(old_row['concepto']).strip()} (Origen: {str(old_row['mes_origen']).strip()})"
                                if c_anterior.lower() != c_nuevo.lower():
                                    conceptos_buscar.append(c_anterior)

                            for c_busq in conceptos_buscar:
                                c_rows = conn.execute(text("""
                                    SELECT fecha, monto, comprobante FROM gastos_mensuales
                                    WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c))
                                      AND comprobante IS NOT NULL AND length(comprobante) > 5
                                """), {"c": c_busq}).fetchall()
                                for cf, cm, ccomp in c_rows:
                                    k_c = (str(cf).strip(), round(abs(float(cm or 0.0)), 2))
                                    if k_c not in comp_map:
                                        comp_map[k_c] = ccomp
                                conn.execute(text("DELETE FROM gastos_mensuales WHERE LOWER(TRIM(concepto)) = LOWER(TRIM(:c));"), {"c": c_busq})

                            for f_str, m_val in pagos_unicos:
                                gastos_a_insertar.append({
                                    "f": f_str,
                                    "c": c_nuevo,
                                    "m": -abs(m_val),
                                    "comp": comp_map.get((str(f_str).strip(), round(abs(m_val), 2)), "")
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
                                INSERT INTO gastos_mensuales (fecha, concepto, monto, categoria, comprobante)
                                VALUES (:f, :c, :m, 'Pago Deuda/Terceros', :comp);
                            """), gastos_a_insertar)

                    st.cache_data.clear()
                    st.success("Cambios guardados sin duplicados y sincronizados con Gastos Mensuales.")
                    st.rerun()

            with col_ed_btn2:
                if st.button("Limpiar duplicados en base de datos", use_container_width=True):
                    limpiar_abonos_duplicados_db()
                    st.cache_data.clear()
                    st.success("Base de datos auditada y duplicados eliminados.")
                    st.rerun()
