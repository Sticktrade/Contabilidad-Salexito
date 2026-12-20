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
    page_icon="📒",
    layout="wide",
    initial_sidebar_state="expanded"
)

fragment_decorator = getattr(st, "fragment", lambda fn: fn)


def esc(val):
    """Escapa texto dinámico para renderizado seguro en tablas HTML."""
    return html.escape("" if val is None or pd.isna(val) else str(val))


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


def get_logo_html(size="md"):
    """Carga Logo.jpeg desde el repositorio si existe, o muestra el monograma PS."""
    cls_frame = "hx-logo-frame-sm" if size == "sm" else "hx-logo-frame"
    cls_mono = "hx-logo-monogram-sm" if size == "sm" else "hx-logo-monogram"
    for candidate in ["Logo.jpeg", "logo.jpeg", "logo.png", "Logo.png", "assets/Logo.jpeg"]:
        if os.path.exists(candidate):
            try:
                with open(candidate, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode("utf-8")
                ext = "png" if candidate.lower().endswith(".png") else "jpeg"
                return f'<div class="{cls_frame}"><img src="data:image/{ext};base64,{b64}" alt="Logo Salexito" /></div>'
            except Exception:
                pass
    return f'<div class="{cls_mono}">PS</div>'


def get_icon_svg(name):
    """Iconos vectoriales outline estilo hPanel."""
    icons = {
        "cash": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/><path d="M6 12h.01M18 12h.01"/></svg>',
        "phone": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="2" width="14" height="20" rx="2"/><line x1="12" y1="18" x2="12.01" y2="18"/></svg>',
        "bank": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 21h18M3 10h18M5 6l7-3 7 3M4 10v11M20 10v11M8 14v3M12 14v3M16 14v3"/></svg>',
        "layers": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/></svg>',
        "trend_up": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>',
        "trend_down": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 18 13.5 8.5 8.5 13.5 1 6"/><polyline points="17 18 23 18 23 12"/></svg>',
        "wallet": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12V7H5a2 2 0 0 1 0-4h14v4"/><path d="M3 5v14a2 2 0 0 0 2 2h16v-5"/><path d="M18 12a2 2 0 0 0 0 4h4v-4Z"/></svg>',
        "alert": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>',
        "check": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>',
        "target": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/></svg>',
        "calendar": '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>',
    }
    return icons.get(name, icons["wallet"])


def render_kpi_grid(cards, cols_class="hx-kpi-grid-5"):
    """Tarjetas KPI estilo hPanel: fondo blanco limpio, icono cuadrado con punto de estado."""
    parts = [f'<div class="hx-kpi-grid {cols_class}">']
    for c in cards:
        tone = c.get("accent", "slate")
        icon_name = c.get("icon", "wallet")
        dot_color = c.get("dot", "")
        if not dot_color:
            dot_map = {"green": "#10b981", "blue": "#2563eb", "yellow": "#eab308", "amber": "#eab308", "coral": "#f87171", "rose": "#f87171", "teal": "#0d9488", "slate": "#94a3b8"}
            dot_color = dot_map.get(tone, "#94a3b8")
        label = esc(c.get("label", ""))
        value = esc(c.get("value", "$0"))
        sub = c.get("sub", "")
        val_color = c.get("value_color", "#1d1e20")
        sub_html = f'<div class="hx-kpi-sub">{esc(sub)}</div>' if sub else '<div class="hx-kpi-sub-spacer"></div>'
        parts.append(
            f'<div class="hx-kpi-card">'
            f'<div class="hx-kpi-head">'
            f'<div class="hx-icon-tile tile-{tone}">{get_icon_svg(icon_name)}<span class="hx-tile-dot" style="background:{dot_color};"></span></div>'
            f'<div class="hx-kpi-label">{label}</div>'
            f'</div>'
            f'<div class="hx-kpi-value" style="color:{val_color};">{value}</div>'
            f'{sub_html}'
            f'</div>'
        )
    parts.append('</div>')
    st.markdown("".join(parts), unsafe_allow_html=True)


def render_service_panel(title, badge_text, rows_data):
    """Panel de filas estilo Hostinger hPanel (icon tile + dot + nombre + badge + cifra)."""
    badge_html = f'<span class="hx-header-badge">{esc(badge_text)}</span>' if badge_text else ''
    items_html = []
    for r in rows_data:
        tone = r.get("tone", "slate")
        dot = r.get("dot", "#10b981")
        icon = get_icon_svg(r.get("icon", "wallet"))
        name = esc(r.get("name", ""))
        desc = esc(r.get("desc", ""))
        chip = r.get("chip", "")
        chip_cls = r.get("chip_cls", "hx-chip-neutral")
        val = esc(r.get("value", "$0"))
        val_color = r.get("value_color", "#1d1e20")
        chip_html = f'<span class="hx-chip {chip_cls}">{esc(chip)}</span>' if chip else ''
        items_html.append(
            f'<div class="hx-service-row">'
            f'<div class="hx-service-left">'
            f'<div class="hx-icon-tile tile-{tone}">{icon}<span class="hx-tile-dot" style="background:{dot};"></span></div>'
            f'<div class="hx-service-info">'
            f'<div class="hx-service-name">{name}</div>'
            f'<div class="hx-service-desc">{desc}</div>'
            f'</div>'
            f'</div>'
            f'<div class="hx-service-right">'
            f'{chip_html}'
            f'<div class="hx-service-val" style="color:{val_color};">{val}</div>'
            f'</div>'
            f'</div>'
        )
    panel_html = (
        f'<div class="hx-panel">'
        f'<div class="hx-panel-header">'
        f'<div class="hx-panel-title">{esc(title)}</div>'
        f'{badge_html}'
        f'</div>'
        f'<div class="hx-service-list">{"".join(items_html)}</div>'
        f'</div>'
    )
    st.markdown(panel_html, unsafe_allow_html=True)


def render_hero_card(title, main_value, is_positive, status_text, ing_val, gas_val, sub_label, bar_left_label, bar_right_label, pct_fill, bar_color_left="#059669", bar_color_right="#f87171"):
    """Tarjeta resumen protagonista estilo Hostinger Overview con barra de proporción."""
    pill_cls = "hx-status-live" if is_positive else "hx-status-warn"
    val_color = "#0f172a" if is_positive else "#be123c"
    pct_clamped = max(0.0, min(100.0, float(pct_fill)))
    html_hero = (
        f'<div class="hx-panel hx-hero-panel">'
        f'<div class="hx-panel-header">'
        f'<div class="hx-panel-title">{esc(title)}</div>'
        f'<span class="{pill_cls}"><span class="hx-dot"></span>{esc(status_text)}</span>'
        f'</div>'
        f'<div class="hx-hero-body">'
        f'<div class="hx-hero-kpi">'
        f'<div class="hx-hero-value" style="color:{val_color};">{esc(main_value)}</div>'
        f'<div class="hx-hero-caption">{esc(sub_label)}</div>'
        f'</div>'
        f'<div class="hx-hero-split">'
        f'<div class="hx-mini-stat"><span class="hx-mini-label">Ingresos caja</span><span class="hx-mini-val" style="color:#059669;">{esc(ing_val)}</span></div>'
        f'<div class="hx-mini-divider"></div>'
        f'<div class="hx-mini-stat"><span class="hx-mini-label">Egresos / compras</span><span class="hx-mini-val" style="color:#dc4a52;">{esc(gas_val)}</span></div>'
        f'</div>'
        f'<div class="hx-ratio-wrap">'
        f'<div class="hx-ratio-labels"><span>{esc(bar_left_label)}</span><span>{esc(bar_right_label)}</span></div>'
        f'<div class="hx-ratio-track" style="background:{bar_color_right}33;">'
        f'<div class="hx-ratio-fill" style="width:{pct_clamped:.1f}%; background:{bar_color_left};"></div>'
        f'</div>'
        f'</div>'
        f'</div>'
        f'</div>'
    )
    st.markdown(html_hero, unsafe_allow_html=True)


def render_section_card_header(title, subtitle="", badge=""):
    badge_html = f'<span class="hx-header-badge">{esc(badge)}</span>' if badge else ''
    sub_html = f'<div class="hx-section-sub-inline">{esc(subtitle)}</div>' if subtitle else ''
    st.markdown(
        f'<div class="hx-inline-header">'
        f'<div><div class="hx-inline-title">{esc(title)}</div>{sub_html}</div>'
        f'{badge_html}'
        f'</div>',
        unsafe_allow_html=True
    )


def apply_chart_theme(fig, height=340, legend_top=True):
    """Estilo gráfico alineado a hPanel + Papelería Salexito."""
    layout_kwargs = dict(
        height=height,
        plot_bgcolor="rgba(0,0,0,0)",
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, -apple-system, BlinkMacSystemFont, sans-serif", color="#334155", size=12),
        margin=dict(l=6, r=6, t=34 if legend_top else 20, b=10),
        xaxis=dict(showgrid=False, linecolor="#e5e7eb", tickfont=dict(color="#6b7280", size=11)),
        yaxis=dict(showgrid=True, gridcolor="#f1f5f9", zerolinecolor="#cbd5e1", tickfont=dict(color="#6b7280", size=11)),
        hoverlabel=dict(bgcolor="#0f172a", bordercolor="#0f172a", font=dict(color="#ffffff", size=12))
    )
    if legend_top:
        layout_kwargs["legend"] = dict(
            orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1,
            font=dict(size=11.5, color="#475569"), bgcolor="rgba(0,0,0,0)"
        )
    fig.update_layout(**layout_kwargs)
    return fig


# -----------------------------------------------------------------------------
# SISTEMA DE DISEÑO GLOBAL (ARQUITECTURA HOSTINGER hPANEL + PALETA SALEXITO)
# -----------------------------------------------------------------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@500;600;700&family=Inter:wght@400;500;600;700&display=swap');

:root {
    /* Paleta Papelería Salexito aplicada con sobriedad Hostinger hPanel */
    --hx-bg: #f5f6fa;
    --hx-surface: #ffffff;
    --hx-surface-soft: #f9fafb;
    --hx-border: #e5e7eb;
    --hx-border-strong: #d1d5db;
    --hx-text: #1d1e20;
    --hx-heading: #0f172a;
    --hx-muted: #6b7280;

    /* Identidad de marca: Amarillo lápiz + Coral */
    --sx-yellow: #facc15;
    --sx-yellow-soft: #fef9c3;
    --sx-yellow-border: #fde047;
    --sx-yellow-ink: #854d0e;
    --sx-coral: #f87171;
    --sx-coral-btn: #dc4a52;
    --sx-coral-btn-hover: #c43b43;
    --sx-coral-soft: #fff1f2;
    --sx-coral-border: #fecdd3;

    /* Semánticos contables */
    --sx-emerald: #059669;
    --sx-emerald-soft: #ecfdf5;
    --sx-blue: #2563eb;
    --sx-blue-soft: #eff6ff;
    --sx-rose-ink: #be123c;

    --hx-radius: 12px;
    --hx-radius-sm: 8px;
    --hx-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    --hx-shadow-hover: 0 4px 12px rgba(15, 23, 42, 0.06);
    color-scheme: light !important;
}

/* Lienzo general */
html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main, .stApp {
    background-color: var(--hx-bg) !important;
    background-image: none !important;
    color: var(--hx-text) !important;
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
    -webkit-font-smoothing: antialiased;
}

/* Cinta de identidad superior 3px (Amarillo lápiz -> Coral) */
.stApp::before {
    content: "";
    position: fixed;
    top: 0;
    left: 0;
    right: 0;
    height: 3px;
    background: linear-gradient(90deg, #facc15 0%, #facc15 55%, #f87171 100%);
    z-index: 999999;
    pointer-events: none;
}

[data-testid="stDecoration"] {
    display: none !important;
}

[data-testid="stHeader"] {
    background: transparent !important;
    height: 2.2rem !important;
}

/* Botón colapsar/abrir sidebar estilizado */
[data-testid="collapsedControl"],
[data-testid="stSidebarCollapseButton"] button {
    background: #ffffff !important;
    border: 1px solid var(--hx-border) !important;
    border-radius: 8px !important;
    color: #374151 !important;
}

/* Contenedor principal equilibrado */
.block-container,
[data-testid="stMainBlockContainer"],
[data-testid="stAppViewBlockContainer"],
.main .block-container {
    width: 100% !important;
    max-width: 1460px !important;
    margin: 0 auto !important;
    padding: 1.5rem clamp(1rem, 2.2vw, 2rem) 3rem clamp(1rem, 2.2vw, 2rem) !important;
    box-sizing: border-box !important;
}

h1, h2, h3, h4, h5 {
    font-family: 'DM Sans', 'Inter', sans-serif !important;
    color: var(--hx-heading) !important;
}

p, span, div, td, th, label {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}

/* -------------------------------------------------------------------------- */
/* SIDEBAR IZQUIERDA ESTILO HOSTINGER hPANEL                                  */
/* -------------------------------------------------------------------------- */
section[data-testid="stSidebar"] {
    background-color: #ffffff !important;
    border-right: 1px solid var(--hx-border) !important;
    width: 256px !important;
    min-width: 256px !important;
}

section[data-testid="stSidebar"] > div:first-child {
    background-color: #ffffff !important;
    padding: 1rem 0.9rem 1.25rem 0.9rem !important;
}

.hx-sb-brand {
    display: flex;
    align-items: center;
    gap: 11px;
    padding: 6px 8px 14px 8px;
    margin-bottom: 10px;
    border-bottom: 1px solid #f1f5f9;
}

.hx-logo-frame {
    width: 40px;
    height: 40px;
    border-radius: 10px;
    background: #ffffff;
    border: 1.5px solid var(--sx-yellow);
    padding: 2px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    overflow: hidden;
    box-shadow: 0 2px 6px rgba(250, 204, 21, 0.22);
}

.hx-logo-frame img {
    width: 100%;
    height: 100%;
    object-fit: contain;
    border-radius: 7px;
}

.hx-logo-monogram {
    width: 40px;
    height: 40px;
    border-radius: 10px;
    background: #0f172a;
    color: #facc15;
    border-bottom: 3px solid #f87171;
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: 'DM Sans', sans-serif;
    font-size: 15px;
    font-weight: 700;
    letter-spacing: 0.03em;
    flex-shrink: 0;
}

.hx-sb-title {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 0.96rem;
    font-weight: 700;
    color: var(--hx-heading);
    line-height: 1.15;
    letter-spacing: -0.02em;
}

.hx-sb-sub {
    font-size: 0.72rem;
    color: var(--hx-muted);
    margin-top: 2px;
    font-weight: 500;
}

.hx-sb-group-label {
    font-size: 0.65rem;
    font-weight: 700;
    color: #9ca3af;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    padding: 4px 10px 6px 10px;
    margin-top: 2px;
}

/* Radio convertido en navegación vertical Hostinger hPanel */
section[data-testid="stSidebar"] [data-testid="stRadio"] > div[role="radiogroup"] {
    display: flex !important;
    flex-direction: column !important;
    gap: 3px !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] {
    position: relative !important;
    display: flex !important;
    align-items: center !important;
    width: 100% !important;
    padding: 9px 12px 9px 39px !important;
    margin: 0 !important;
    border-radius: 8px !important;
    border: 1px solid transparent !important;
    background: transparent !important;
    cursor: pointer !important;
    transition: background-color 0.14s ease, border-color 0.14s ease !important;
}

/* Ocultar el círculo nativo de forma segura en cualquier versión de Streamlit */
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] > div:first-child:not(:has(p)),
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] input[type="radio"] {
    position: absolute !important;
    opacity: 0 !important;
    width: 0 !important;
    height: 0 !important;
    margin: 0 !important;
    overflow: hidden !important;
    pointer-events: none !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] p {
    font-size: 0.855rem !important;
    font-weight: 500 !important;
    color: #374151 !important;
    margin: 0 !important;
    line-height: 1.3 !important;
    white-space: nowrap !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:hover {
    background-color: #f3f4f6 !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:hover p {
    color: #0f172a !important;
}

/* Estado activo: amarillo lápiz sutil + barra coral lateral */
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) {
    background-color: var(--sx-yellow-soft) !important;
    border-color: #f3e27a !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) p {
    color: #0f172a !important;
    font-weight: 700 !important;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]::after {
    content: "";
    position: absolute;
    left: 0;
    top: 7px;
    bottom: 7px;
    width: 3px;
    border-radius: 0 3px 3px 0;
    background: transparent;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked)::after {
    background: var(--sx-coral-btn);
}

/* Iconos SVG vía mask-image para cada ruta */
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]::before {
    content: "";
    position: absolute;
    left: 12px;
    top: 50%;
    transform: translateY(-50%);
    width: 17px;
    height: 17px;
    background-color: #6b7280;
    -webkit-mask-repeat: no-repeat;
    -webkit-mask-position: center;
    -webkit-mask-size: contain;
    mask-repeat: no-repeat;
    mask-position: center;
    mask-size: contain;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked)::before {
    background-color: #0f172a;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(1)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'/%3E%3Cpolyline points='9 22 9 12 15 12 15 22'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z'/%3E%3Cpolyline points='9 22 9 12 15 12 15 22'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(2)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4'/%3E%3Cpolyline points='17 8 12 3 7 8'/%3E%3Cline x1='12' y1='3' x2='12' y2='15'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4'/%3E%3Cpolyline points='17 8 12 3 7 8'/%3E%3Cline x1='12' y1='3' x2='12' y2='15'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(3)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 12V7H5a2 2 0 0 1 0-4h14v4'/%3E%3Cpath d='M3 5v14a2 2 0 0 0 2 2h16v-5'/%3E%3Cpath d='M18 12a2 2 0 0 0 0 4h4v-4Z'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 12V7H5a2 2 0 0 1 0-4h14v4'/%3E%3Cpath d='M3 5v14a2 2 0 0 0 2 2h16v-5'/%3E%3Cpath d='M18 12a2 2 0 0 0 0 4h4v-4Z'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(4)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='12' cy='12' r='10'/%3E%3Ccircle cx='12' cy='12' r='6'/%3E%3Ccircle cx='12' cy='12' r='2'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='12' cy='12' r='10'/%3E%3Ccircle cx='12' cy='12' r='6'/%3E%3Ccircle cx='12' cy='12' r='2'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(5)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cline x1='18' y1='20' x2='18' y2='10'/%3E%3Cline x1='12' y1='20' x2='12' y2='4'/%3E%3Cline x1='6' y1='20' x2='6' y2='14'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cline x1='18' y1='20' x2='18' y2='10'/%3E%3Cline x1='12' y1='20' x2='12' y2='4'/%3E%3Cline x1='6' y1='20' x2='6' y2='14'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(6)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='12' cy='12' r='10'/%3E%3Cpolyline points='12 6 12 12 16 14'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='12' cy='12' r='10'/%3E%3Cpolyline points='12 6 12 12 16 14'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:nth-of-type(7)::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Crect x='2' y='5' width='20' height='14' rx='2'/%3E%3Cline x1='2' y1='10' x2='22' y2='10'/%3E%3C/svg%3E");
    mask-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Crect x='2' y='5' width='20' height='14' rx='2'/%3E%3Cline x1='2' y1='10' x2='22' y2='10'/%3E%3C/svg%3E");
}

.hx-sb-footer {
    margin-top: 24px;
    padding: 12px;
    background: #f9fafb;
    border: 1px solid var(--hx-border);
    border-radius: 10px;
}

.hx-sb-db-row {
    display: flex;
    align-items: center;
    gap: 7px;
    font-size: 0.74rem;
    font-weight: 600;
    color: #065f46;
}

.hx-sb-db-row.local {
    color: var(--sx-yellow-ink);
}

.hx-sb-db-desc {
    font-size: 0.69rem;
    color: #6b7280;
    margin-top: 4px;
    line-height: 1.35;
}

/* -------------------------------------------------------------------------- */
/* BARRA SUPERIOR ESTILO HOSTINGER                                            */
/* -------------------------------------------------------------------------- */
[data-testid="stHorizontalBlock"]:has(.hx-topbar) {
    background: #ffffff;
    border: 1px solid var(--hx-border);
    border-radius: var(--hx-radius);
    padding: 12px 18px;
    margin-bottom: 18px;
    box-shadow: var(--hx-shadow);
    align-items: center !important;
}

.hx-topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
    width: 100%;
    flex-wrap: wrap;
}

.hx-breadcrumb {
    font-size: 0.72rem;
    color: #6b7280;
    font-weight: 500;
    margin-bottom: 2px;
}

.hx-breadcrumb b {
    color: #374151;
    font-weight: 600;
}

.hx-page-title {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 1.28rem;
    font-weight: 700;
    color: var(--hx-heading);
    letter-spacing: -0.025em;
    line-height: 1.15;
}

.hx-promo-pill {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    background: var(--sx-yellow-soft);
    border: 1px solid #f5d95b;
    color: var(--sx-yellow-ink);
    padding: 6px 12px;
    border-radius: 8px;
    font-size: 0.76rem;
    font-weight: 600;
    white-space: nowrap;
    font-variant-numeric: tabular-nums;
}

/* -------------------------------------------------------------------------- */
/* PANELES, TARJETAS Y FILAS DE SERVICIO ESTILO HOSTINGER                     */
/* -------------------------------------------------------------------------- */
.hx-panel {
    background: #ffffff;
    border: 1px solid var(--hx-border);
    border-radius: var(--hx-radius);
    box-shadow: var(--hx-shadow);
    overflow: hidden;
    width: 100%;
    margin-bottom: 14px;
}

.hx-panel-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 13px 18px;
    border-bottom: 1px solid #f1f5f9;
    background: #ffffff;
}

.hx-panel-title {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 0.94rem;
    font-weight: 700;
    color: var(--hx-heading);
    letter-spacing: -0.015em;
}

.hx-header-badge {
    font-size: 0.71rem;
    font-weight: 600;
    color: #4b5563;
    background: #f3f4f6;
    border: 1px solid #e5e7eb;
    padding: 2px 9px;
    border-radius: 999px;
    white-space: nowrap;
}

.hx-inline-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding-bottom: 10px;
    margin-bottom: 10px;
    border-bottom: 1px solid #f1f5f9;
}

.hx-inline-title {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 0.95rem;
    font-weight: 700;
    color: var(--hx-heading);
    letter-spacing: -0.015em;
}

.hx-section-sub-inline {
    font-size: 0.77rem;
    color: var(--hx-muted);
    margin-top: 2px;
}

/* Contenedores nativos de Streamlit con border=True -> tarjetas hPanel */
[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #ffffff !important;
    border: 1px solid var(--hx-border) !important;
    border-radius: var(--hx-radius) !important;
    padding: 16px 18px !important;
    box-shadow: var(--hx-shadow) !important;
}

/* Icon tile cuadrado con puntito de estado (firma visual Hostinger) */
.hx-icon-tile {
    position: relative;
    width: 38px;
    height: 38px;
    border-radius: 10px;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
}

.hx-tile-dot {
    position: absolute;
    top: -2px;
    right: -2px;
    width: 9px;
    height: 9px;
    border-radius: 50%;
    border: 2px solid #ffffff;
}

.tile-green  { background: #ecfdf5; color: #059669; }
.tile-blue   { background: #eff6ff; color: #2563eb; }
.tile-yellow { background: #fef9c3; color: #854d0e; }
.tile-amber  { background: #fffbeb; color: #b45309; }
.tile-coral  { background: #fff1f2; color: #dc4a52; }
.tile-rose   { background: #fff1f2; color: #be123c; }
.tile-teal   { background: #f0fdfa; color: #0f766e; }
.tile-slate  { background: #f3f4f6; color: #374151; }

/* Filas de servicio */
.hx-service-list {
    display: flex;
    flex-direction: column;
}

.hx-service-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding: 12px 18px;
    border-bottom: 1px solid #f3f4f6;
    transition: background-color 0.12s ease;
}

.hx-service-row:last-child {
    border-bottom: none;
}

.hx-service-row:hover {
    background: #fafbfc;
}

.hx-service-left {
    display: flex;
    align-items: center;
    gap: 12px;
    min-width: 0;
}

.hx-service-info {
    min-width: 0;
}

.hx-service-name {
    font-size: 0.87rem;
    font-weight: 600;
    color: var(--hx-heading);
    line-height: 1.2;
}

.hx-service-desc {
    font-size: 0.74rem;
    color: var(--hx-muted);
    margin-top: 2px;
}

.hx-service-right {
    display: flex;
    align-items: center;
    gap: 10px;
    flex-shrink: 0;
}

.hx-service-val {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 0.94rem;
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
}

/* Chips compactos */
.hx-chip {
    font-size: 0.7rem;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
    white-space: nowrap;
}
.hx-chip-neutral { background: #f3f4f6; color: #4b5563; border: 1px solid #e5e7eb; }
.hx-chip-green   { background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; }
.hx-chip-yellow  { background: #fef9c3; color: #854d0e; border: 1px solid #fde047; }
.hx-chip-coral   { background: #fff1f2; color: #9f1239; border: 1px solid #fecdd3; }
.hx-chip-blue    { background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; }

/* Estado vivo (estilo "● Running" de Hostinger VPS) */
.hx-status-live,
.hx-status-warn {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 0.72rem;
    font-weight: 600;
    padding: 3px 10px;
    border-radius: 999px;
    white-space: nowrap;
}

.hx-status-live {
    color: #065f46;
    background: #ecfdf5;
    border: 1px solid #a7f3d0;
}
.hx-status-live .hx-dot {
    width: 7px; height: 7px; border-radius: 50%; background: #10b981; display: inline-block;
}

.hx-status-warn {
    color: #9f1239;
    background: #fff1f2;
    border: 1px solid #fecdd3;
}
.hx-status-warn .hx-dot {
    width: 7px; height: 7px; border-radius: 50%; background: #f87171; display: inline-block;
}

/* Tarjeta Hero Overview */
.hx-hero-panel {
    height: 100%;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
}

.hx-hero-body {
    padding: 20px 22px 22px 22px;
    display: flex;
    flex-direction: column;
    gap: 18px;
}

.hx-hero-value {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: clamp(2rem, 2.8vw, 2.65rem);
    font-weight: 700;
    letter-spacing: -0.035em;
    line-height: 1.08;
    font-variant-numeric: tabular-nums;
}

.hx-hero-caption {
    font-size: 0.8rem;
    color: var(--hx-muted);
    margin-top: 6px;
}

.hx-hero-split {
    display: flex;
    align-items: center;
    gap: 20px;
    padding: 13px 16px;
    background: #f9fafb;
    border: 1px solid #f1f5f9;
    border-radius: 10px;
}

.hx-mini-stat {
    display: flex;
    flex-direction: column;
    gap: 2px;
    flex: 1;
}

.hx-mini-label {
    font-size: 0.71rem;
    font-weight: 600;
    color: #6b7280;
    text-transform: uppercase;
    letter-spacing: 0.04em;
}

.hx-mini-val {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: 1.08rem;
    font-weight: 700;
    font-variant-numeric: tabular-nums;
}

.hx-mini-divider {
    width: 1px;
    height: 30px;
    background: #e5e7eb;
}

.hx-ratio-wrap {
    display: flex;
    flex-direction: column;
    gap: 6px;
}

.hx-ratio-labels {
    display: flex;
    justify-content: space-between;
    font-size: 0.73rem;
    font-weight: 600;
    color: #4b5563;
    font-variant-numeric: tabular-nums;
}

.hx-ratio-track {
    width: 100%;
    height: 8px;
    border-radius: 999px;
    overflow: hidden;
    background: #e5e7eb;
}

.hx-ratio-fill {
    height: 100%;
    border-radius: 999px;
    transition: width 0.3s ease;
}

/* Grilla KPI compacta estilo hPanel (sin franja superior de colores) */
.hx-kpi-grid {
    display: grid;
    gap: 12px;
    width: 100%;
    margin: 0.2rem 0 1.1rem 0;
}

.hx-kpi-grid-5 { grid-template-columns: repeat(auto-fit, minmax(195px, 1fr)); }
.hx-kpi-grid-4 { grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); }
.hx-kpi-grid-3 { grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); }
.hx-kpi-grid-1 { grid-template-columns: 1fr; margin: 0; }

@media (min-width: 1320px) {
    .hx-kpi-grid-5 { grid-template-columns: repeat(5, minmax(0, 1fr)); }
    .hx-kpi-grid-4 { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    .hx-kpi-grid-3 { grid-template-columns: repeat(3, minmax(0, 1fr)); }
}

.hx-kpi-card {
    background: #ffffff;
    border: 1px solid var(--hx-border);
    border-radius: var(--hx-radius);
    padding: 15px 16px 14px 16px;
    box-shadow: var(--hx-shadow);
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    transition: border-color 0.14s ease, box-shadow 0.14s ease;
}

.hx-kpi-card:hover {
    border-color: var(--hx-border-strong);
    box-shadow: var(--hx-shadow-hover);
}

.hx-kpi-head {
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 11px;
}

.hx-kpi-label {
    font-size: 0.72rem;
    font-weight: 600;
    color: #4b5563;
    line-height: 1.25;
}

.hx-kpi-value {
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-size: clamp(1.16rem, 1.32vw, 1.38rem);
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    letter-spacing: -0.025em;
    line-height: 1.15;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}

.hx-kpi-sub {
    font-size: 0.72rem;
    color: var(--hx-muted);
    margin-top: 8px;
    padding-top: 7px;
    border-top: 1px solid #f3f4f6;
    font-variant-numeric: tabular-nums;
}

.hx-kpi-sub-spacer { height: 2px; }

/* Tablas estilo Hostinger (limpias, aireadas, dentro de panel con cabecera) */
.salexito-table-wrap {
    width: 100%;
    overflow-x: auto;
    overflow-y: auto;
    max-height: 540px;
}

.salexito-table {
    width: 100%;
    border-collapse: separate;
    border-spacing: 0;
    font-size: 0.82rem;
    color: var(--hx-text);
}

.salexito-table thead th {
    position: sticky;
    top: 0;
    z-index: 2;
    background-color: #f9fafb;
    color: #6b7280;
    padding: 10px 16px;
    font-weight: 600;
    text-align: left;
    font-size: 0.69rem;
    text-transform: uppercase;
    letter-spacing: 0.055em;
    border-bottom: 1px solid #e5e7eb;
    white-space: nowrap;
}

.salexito-table tbody td {
    padding: 11px 16px;
    border-bottom: 1px solid #f3f4f6;
    font-variant-numeric: tabular-nums;
    color: #1f2937;
    vertical-align: middle;
}

.salexito-table tbody tr:last-child td {
    border-bottom: none;
}

.salexito-table tbody tr:hover td {
    background-color: #fafbfc;
}

.salexito-table tfoot td {
    position: sticky;
    bottom: 0;
    z-index: 1;
    background-color: #f9fafb;
    border-top: 1.5px solid #e5e7eb;
    padding: 11px 16px;
    font-family: 'DM Sans', 'Inter', sans-serif;
    font-weight: 700;
    font-size: 0.82rem;
    font-variant-numeric: tabular-nums;
    color: #0f172a;
    white-space: nowrap;
}

.num-right { text-align: right !important; white-space: nowrap; }

.date-text {
    font-weight: 600;
    color: #4b5563;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
    font-size: 0.79rem;
}

.hx-spark-bar {
    height: 4px;
    width: 100%;
    max-width: 96px;
    background: #f1f5f9;
    border-radius: 999px;
    margin-top: 4px;
    margin-left: auto;
    overflow: hidden;
}
.hx-spark-fill {
    height: 100%;
    border-radius: 999px;
    background: #0f172a;
}

.badge-ok {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background-color: #ecfdf5;
    color: #065f46;
    border: 1px solid #a7f3d0;
    font-weight: 600;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 0.7rem;
    white-space: nowrap;
}

.badge-ok::before {
    content: ""; width: 6px; height: 6px; border-radius: 50%; background: #10b981;
}

.badge-pending {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background-color: #fff1f2;
    color: #9f1239;
    border: 1px solid #fecdd3;
    font-weight: 600;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 0.7rem;
    white-space: nowrap;
}

.badge-pending::before {
    content: ""; width: 6px; height: 6px; border-radius: 50%; background: #f87171;
}

.badge-file {
    display: inline-block;
    background-color: #eff6ff;
    color: #1d4ed8;
    border: 1px solid #dbeafe;
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 5px;
    font-size: 0.65rem;
    margin-left: 6px;
    vertical-align: middle;
}

.abono-chip {
    display: inline-block;
    background-color: #f9fafb;
    border: 1px solid #e5e7eb;
    border-radius: 6px;
    padding: 2px 7px;
    margin: 2px 4px 2px 0;
    font-size: 0.71rem;
    color: #374151;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
}

/* Botones estilo Hostinger (Primary coral refinado + Secondary "Manage" blanco) */
button[kind="primary"],
button[data-testid="stBaseButton-primary"],
[data-testid="stFormSubmitButton"] button,
[data-testid="stBaseButton-primaryFormSubmit"],
[data-testid="stDownloadButton"] button {
    background-color: var(--sx-coral-btn) !important;
    color: #ffffff !important;
    border: 1px solid var(--sx-coral-btn) !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.82rem !important;
    padding: 0.46rem 1rem !important;
    box-shadow: none !important;
    white-space: nowrap !important;
    transition: background-color 0.14s ease !important;
}

button[kind="primary"]:hover,
button[data-testid="stBaseButton-primary"]:hover,
[data-testid="stFormSubmitButton"] button:hover,
[data-testid="stBaseButton-primaryFormSubmit"]:hover,
[data-testid="stDownloadButton"] button:hover {
    background-color: var(--sx-coral-btn-hover) !important;
    border-color: var(--sx-coral-btn-hover) !important;
}

button[kind="primary"] *,
button[data-testid="stBaseButton-primary"] *,
[data-testid="stFormSubmitButton"] button *,
[data-testid="stDownloadButton"] button * {
    color: #ffffff !important;
}

div.stButton > button[kind="secondary"],
button[data-testid="stBaseButton-secondary"] {
    background-color: #ffffff !important;
    color: #1d1e20 !important;
    border: 1px solid var(--hx-border-strong) !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.81rem !important;
    padding: 0.44rem 0.92rem !important;
    box-shadow: none !important;
    white-space: nowrap !important;
    transition: background-color 0.14s ease, border-color 0.14s ease !important;
}

div.stButton > button[kind="secondary"]:hover,
button[data-testid="stBaseButton-secondary"]:hover {
    background-color: #f9fafb !important;
    border-color: #9ca3af !important;
}

/* Inputs, Selectbox, DateInput */
div[data-baseweb="input"],
div[data-baseweb="base-input"],
div[data-baseweb="select"] > div,
div[data-testid="stDateInput"] > div > div {
    background-color: #ffffff !important;
    border: 1px solid var(--hx-border-strong) !important;
    border-radius: 8px !important;
    box-shadow: none !important;
    transition: border-color 0.14s ease, box-shadow 0.14s ease !important;
}

div[data-baseweb="input"]:focus-within,
div[data-baseweb="base-input"]:focus-within,
div[data-baseweb="select"] > div:focus-within {
    border-color: #0f172a !important;
    box-shadow: 0 0 0 3px rgba(250, 204, 21, 0.35) !important;
}

div[data-baseweb="input"] input,
div[data-baseweb="base-input"] input,
div[data-testid="stDateInput"] input,
input, textarea {
    border: none !important;
    box-shadow: none !important;
    background-color: transparent !important;
    color: var(--hx-text) !important;
    font-size: 0.83rem !important;
}

label, [data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p {
    color: #374151 !important;
    font-weight: 600 !important;
    font-size: 0.75rem !important;
    margin-bottom: 4px !important;
}

/* Accordions (Expanders) estilo Hostinger Domains/VPS */
[data-testid="stExpander"] {
    background-color: #ffffff !important;
    border: 1px solid var(--hx-border) !important;
    border-radius: var(--hx-radius) !important;
    box-shadow: var(--hx-shadow) !important;
    overflow: hidden;
}

[data-testid="stExpander"] summary {
    padding: 12px 18px !important;
    font-family: 'DM Sans', 'Inter', sans-serif !important;
    font-weight: 700 !important;
    font-size: 0.88rem !important;
    color: var(--hx-heading) !important;
    background-color: #ffffff !important;
}

[data-testid="stExpander"] summary:hover {
    background-color: #f9fafb !important;
}

[data-testid="stForm"] {
    background: #ffffff !important;
    border: 1px solid var(--hx-border) !important;
    border-radius: var(--hx-radius) !important;
    padding: 18px 20px !important;
    box-shadow: var(--hx-shadow) !important;
}

[data-testid="stDataFrame"],
[data-testid="stDataEditor"] {
    background-color: #ffffff;
    border: 1px solid var(--hx-border);
    border-radius: 10px;
    overflow: hidden;
}

[data-testid="stFileUploaderDropzone"] {
    background-color: #fafbfc !important;
    border: 1.5px dashed #cbd5e1 !important;
    border-radius: 12px !important;
    padding: 28px 20px !important;
}

[data-testid="stFileUploaderDropzone"]:hover {
    border-color: var(--sx-coral-btn) !important;
    background-color: #fff8f8 !important;
}

hr {
    border: none !important;
    border-top: 1px solid #e5e7eb !important;
    margin: 1.25rem 0 !important;
}

[data-testid="stAlert"] {
    border-radius: 10px !important;
    border: 1px solid var(--hx-border) !important;
    font-size: 0.82rem !important;
}

/* Popover / Calendar */
div[data-baseweb="popover"],
div[data-baseweb="calendar"],
div[data-baseweb="menu"],
div[role="dialog"] {
    background-color: #ffffff !important;
    color: var(--hx-text) !important;
    border: 1px solid var(--hx-border) !important;
    border-radius: 10px !important;
    box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.12) !important;
}

@media (max-width: 960px) {
    [data-testid="stHorizontalBlock"] {
        flex-wrap: wrap !important;
    }
    [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
    [data-testid="stHorizontalBlock"] > [data-testid="column"] {
        min-width: 100% !important;
        width: 100% !important;
        flex: 1 1 100% !important;
    }
    .hx-hero-split {
        flex-direction: column;
        align-items: flex-start;
        gap: 10px;
    }
    .hx-mini-divider { display: none; }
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
    """Limpia abonos duplicados históricos en `cuentas_por_pagar` y `gastos_mensuales`."""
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
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#0f172a'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#64748b'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#0f172a'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, textColor=colors.HexColor('#334155'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Recuento Mensual ({mes_nombre})", title_style))
    story.append(Paragraph("Reporte consolidado de caja y liquidez", subtitle_style))

    summary_data = [
        [Paragraph("Efectivo", header_cell), Paragraph("Nequi", header_cell), Paragraph("Daviplata/Banco", header_cell), Paragraph("Total Caja", header_cell), Paragraph("Liquidez Neta", header_cell)],
        [Paragraph(format_cop(tot_efectivo), cell_bold), Paragraph(format_cop(tot_nequi), cell_bold), Paragraph(format_cop(tot_davi), cell_bold), Paragraph(format_cop(tot_caja), cell_bold), Paragraph(format_cop(liquidez_neta), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[104, 104, 112, 110, 110])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0f172a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#f8fafc')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
    ]))
    story.append(t_summary)
    story.append(Spacer(1, 10))

    story.append(Paragraph("Recuento Diario de Caja", h2_style))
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

    t_daily = Table(daily_rows, colWidths=[108, 108, 108, 112, 104])
    t_daily.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e3a8a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#f8fafc')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#0f172a')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
    ]))
    story.append(t_daily)

    if not df_gastos_mes.empty:
        story.append(Spacer(1, 10))
        story.append(Paragraph("Gastos Mensuales y Compras", h2_style))
        gastos_rows = [[Paragraph("Fecha", header_cell), Paragraph("Concepto", header_cell), Paragraph("Monto ($)", header_cell)]]
        for _, r in df_gastos_mes.iterrows():
            gastos_rows.append([Paragraph(str(r['fecha']), cell_style), Paragraph(str(r['concepto']), cell_style), Paragraph(format_cop(abs(r['monto'])), cell_bold)])
        gastos_rows.append([Paragraph("TOTAL GASTOS", header_cell), Paragraph("", header_cell), Paragraph(format_cop(tot_gastos), header_cell)])
        t_gastos = Table(gastos_rows, colWidths=[110, 290, 140])
        t_gastos.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#dc4a52')),
            ('TOPPADDING', (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#f8fafc')]),
            ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#0f172a')),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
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
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#0f172a'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#64748b'), spaceAfter=14)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#0f172a'), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, textColor=colors.HexColor('#334155'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, textColor=colors.white)

    story.append(Paragraph(f"Papelería Salexito — Presupuesto ({mes_nombre})", title_style))
    story.append(Paragraph("Planeación y ejecución presupuestal", subtitle_style))

    summary_data = [
        [Paragraph("Valor Inicial (Presupuestado)", header_cell), Paragraph("Valor Final (Ejecutado)", header_cell), Paragraph("Diferencia / Variación", header_cell)],
        [Paragraph(format_cop(total_inicial), cell_bold), Paragraph(format_cop(total_final), cell_bold), Paragraph(format_cop(diferencia), cell_bold)]
    ]
    t_summary = Table(summary_data, colWidths=[180, 180, 180])
    t_summary.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0f172a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#f8fafc')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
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
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e3a8a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#f8fafc')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#0f172a')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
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
    title_style = ParagraphStyle('DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, textColor=colors.HexColor('#0f172a'), spaceAfter=3)
    subtitle_style = ParagraphStyle('DocSubtitle', parent=styles['Normal'], fontName='Helvetica', fontSize=9.5, textColor=colors.HexColor('#64748b'), spaceAfter=12)
    h2_style = ParagraphStyle('SectionHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#0f172a'), spaceBefore=8, spaceAfter=6)
    cell_style = ParagraphStyle('Cell', parent=styles['Normal'], fontName='Helvetica', fontSize=8, textColor=colors.HexColor('#334155'))
    cell_bold = ParagraphStyle('CellB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.HexColor('#0f172a'))
    header_cell = ParagraphStyle('HCell', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, textColor=colors.white)

    story.append(Paragraph("Papelería Salexito — Cuentas por Pagar", title_style))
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
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0f172a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#f8fafc')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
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
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e3a8a')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#f8fafc')]),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#0f172a')),
        ('SPAN', (0, -1), (1, -1)),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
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

    for row in data[header_idx + 1:]:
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
            'codigo': int(float(str(code).strip())) if str(code).strip().replace('.', '', 1).isdigit() else 1,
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
MENU_ITEMS = [
    "Recuento Mensual",
    "Cargar Caja",
    "Gastos y Balance",
    "Presupuestos",
    "Balance y Métricas",
    "Histórico",
    "Cuentas por Pagar"
]

with st.sidebar:
    st.markdown(
        f'<div class="hx-sb-brand">'
        f'{get_logo_html()}'
        f'<div>'
        f'<div class="hx-sb-title">Papelería Salexito</div>'
        f'<div class="hx-sb-sub">Panel contable · Pereira</div>'
        f'</div>'
        f'</div>'
        f'<div class="hx-sb-group-label">Panel principal</div>',
        unsafe_allow_html=True
    )
    active_page = st.radio(
        "Navegación",
        MENU_ITEMS,
        index=0,
        label_visibility="collapsed",
        key="hx_nav_menu"
    )
    db_cls = "hx-sb-db-row" if db_type == "postgres" else "hx-sb-db-row local"
    dot_bg = "#10b981" if db_type == "postgres" else "#eab308"
    db_label = "PostgreSQL · Sincronizado" if db_type == "postgres" else "SQLite · Modo local"
    st.markdown(
        f'<div class="hx-sb-footer">'
        f'<div class="{db_cls}"><span style="width:7px;height:7px;border-radius:50%;background:{dot_bg};display:inline-block;"></span>{esc(db_label)}</div>'
        f'<div class="hx-sb-db-desc">Cierres, gastos y deudas respaldados en tiempo real.</div>'
        f'</div>',
        unsafe_allow_html=True
    )


# -----------------------------------------------------------------------------
# BARRA SUPERIOR GLOBAL ESTILO HOSTINGER (BREADCRUMB + HIGHLIGHT PILL + SYNC)
# -----------------------------------------------------------------------------
df_c_global = load_cierres_diarios()
df_g_global = load_gastos_ligeros()
df_d_global = load_cuentas_por_pagar()
bal_chip = calcular_resumen_balance_general(df_c_global, df_g_global, df_d_global)

col_top1, col_top2 = st.columns([5.6, 1.35])
with col_top1:
    st.markdown(
        f'<div class="hx-topbar">'
        f'<div>'
        f'<div class="hx-breadcrumb">Inicio &nbsp;›&nbsp; <b>{esc(active_page)}</b></div>'
        f'<div class="hx-page-title">{esc(active_page)}</div>'
        f'</div>'
        f'<div class="hx-promo-pill">Balance real: <b>{format_cop(bal_chip["balance_neto_con_deudas"])}</b></div>'
        f'</div>',
        unsafe_allow_html=True
    )
with col_top2:
    if st.button("↻ Actualizar", use_container_width=True, help="Refresca los datos desde Supabase/Gmail"):
        st.cache_data.clear()
        st.rerun()


# =============================================================================
# VISTA 1: RECUENTO MENSUAL
# =============================================================================
if active_page == "Recuento Mensual":
    df_cierres = df_c_global.copy()
    df_gastos = df_g_global.copy()

    if df_cierres.empty:
        st.info("Aún no hay cierres cargados en la base de datos.")
    else:
        df_cierres['mes_año'] = pd.to_datetime(df_cierres['fecha']).dt.strftime('%Y-%m')
        meses_disponibles = sorted(df_cierres['mes_año'].unique())

        with st.container(border=True):
            col_m1, col_m2, col_m3 = st.columns([1.5, 3.0, 1.4])
            with col_m1:
                mes_sel = st.selectbox("Período contable", meses_disponibles, index=len(meses_disponibles) - 1, key="recuento_mes_sel")
            with col_m2:
                filtro_gasto_txt = st.text_input("Filtrar gastos del mes", placeholder="Buscar concepto o proveedor...", key="recuento_buscar_gasto")

            df_c_mes = df_cierres[df_cierres['mes_año'] == mes_sel].copy()
            tot_efectivo = float(df_c_mes['efectivo'].sum())
            tot_nequi = float(df_c_mes['nequi'].sum())
            tot_davi = float(df_c_mes['daviplata'].sum())
            tot_banco = float(df_c_mes['banco'].sum())
            tot_otros = tot_davi + tot_banco
            tot_caja = float(df_c_mes['total'].sum())

            if not df_gastos.empty:
                df_gastos['mes_año'] = pd.to_datetime(df_gastos['fecha']).dt.strftime('%Y-%m')
                df_g_mes = df_gastos[df_gastos['mes_año'] == mes_sel].sort_values('fecha', ascending=True).copy()
                tot_gastos_grandes = float(df_g_mes['monto'].abs().sum())
            else:
                df_g_mes = pd.DataFrame()
                tot_gastos_grandes = 0.0

            liquidez_neta = tot_caja - tot_gastos_grandes

            with col_m3:
                st.markdown('<div style="height:22px;"></div>', unsafe_allow_html=True)
                pdf_bytes = generate_pdf_report(mes_sel, df_c_mes, df_g_mes, tot_efectivo, tot_nequi, tot_otros, tot_caja, tot_gastos_grandes, liquidez_neta)
                st.download_button(
                    label=f"Exportar PDF ({mes_sel})",
                    data=pdf_bytes,
                    file_name=f"Recuento_Salexito_{mes_sel}.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )

        # Panel superior estilo Hostinger Overview (Hero + Filas de canales)
        col_ov1, col_ov2 = st.columns([1.15, 1.0])
        with col_ov1:
            total_mov = tot_caja + tot_gastos_grandes
            pct_ing = (tot_caja / total_mov * 100.0) if total_mov > 0 else 50.0
            pct_ef = (tot_caja / max(tot_gastos_grandes, 1.0) * 100.0)
            render_hero_card(
                title=f"Resultado neto · {mes_sel}",
                main_value=format_cop(liquidez_neta),
                is_positive=(liquidez_neta >= 0),
                status_text="En positivo" if liquidez_neta >= 0 else "Déficit del mes",
                ing_val=format_cop(tot_caja),
                gas_val=format_cop(tot_gastos_grandes),
                sub_label=f"{len(df_c_mes)} cierre(s) de caja · {len(df_g_mes)} gasto(s) registrados en {mes_sel}",
                bar_left_label=f"Cobertura ingresos {pct_ing:.0f}%",
                bar_right_label=f"Relación Ing/Gas {pct_ef:.0f}%",
                pct_fill=pct_ing,
                bar_color_left="#059669" if liquidez_neta >= 0 else "#dc4a52",
                bar_color_right="#f87171"
            )

        with col_ov2:
            pct_ef_ch = (tot_efectivo / tot_caja * 100.0) if tot_caja > 0 else 0.0
            pct_nq_ch = (tot_nequi / tot_caja * 100.0) if tot_caja > 0 else 0.0
            pct_ot_ch = (tot_otros / tot_caja * 100.0) if tot_caja > 0 else 0.0
            render_service_panel(
                title="Canales de ingreso",
                badge_text=f"Total {format_cop(tot_caja)}",
                rows_data=[
                    {"icon": "cash", "tone": "green", "dot": "#10b981", "name": "Efectivo", "desc": "Caja física acumulada del mes", "chip": f"{pct_ef_ch:.1f}%", "chip_cls": "hx-chip-green", "value": format_cop(tot_efectivo)},
                    {"icon": "phone", "tone": "blue", "dot": "#2563eb", "name": "Nequi", "desc": "Transferencias billetera digital", "chip": f"{pct_nq_ch:.1f}%", "chip_cls": "hx-chip-blue", "value": format_cop(tot_nequi)},
                    {"icon": "bank", "tone": "yellow", "dot": "#eab308" if tot_otros > 0 else "#cbd5e1", "name": "Daviplata / Banco", "desc": "Otros abonos electrónicos", "chip": f"{pct_ot_ch:.1f}%", "chip_cls": "hx-chip-neutral", "value": format_cop(tot_otros)},
                    {"icon": "calendar", "tone": "slate", "dot": "#10b981", "name": "Promedio por cierre", "desc": f"Sobre {len(df_c_mes)} día(s) reportados", "chip": f"{len(df_c_mes)} días", "chip_cls": "hx-chip-yellow", "value": format_cop(tot_caja / max(len(df_c_mes), 1))}
                ]
            )

        # Dos paneles de tabla tipo Hostinger
        col_t1, col_t2 = st.columns([1.4, 1.0])

        with col_t1:
            max_dia = float(df_c_mes['total'].max()) if not df_c_mes.empty else 1.0
            rows_daily = []
            for _, r in df_c_mes.iterrows():
                dav_ban = float(r['daviplata']) + float(r['banco'])
                bar_w = (float(r['total']) / max_dia * 100.0) if max_dia > 0 else 0.0
                rows_daily.append(
                    f'<tr>'
                    f'<td class="date-text">{esc(r["fecha"])}</td>'
                    f'<td class="num-right">{format_cop(r["efectivo"])}</td>'
                    f'<td class="num-right">{format_cop(r["nequi"])}</td>'
                    f'<td class="num-right">{format_cop(dav_ban)}</td>'
                    f'<td class="num-right"><div style="font-weight:700;color:#0f172a;">{format_cop(r["total"])}</div><div class="hx-spark-bar"><div class="hx-spark-fill" style="width:{bar_w:.0f}%;"></div></div></td>'
                    f'</tr>'
                )
            html_daily = (
                '<div class="hx-panel">'
                f'<div class="hx-panel-header"><div class="hx-panel-title">Recuento diario de caja</div><span class="hx-header-badge">{len(df_c_mes)} días</span></div>'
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
                f'<td class="num-right">{format_cop(tot_otros)}</td>'
                f'<td class="num-right" style="color:#059669;">{format_cop(tot_caja)}</td>'
                '</tr></tfoot></table></div></div>'
            )
            st.markdown(html_daily, unsafe_allow_html=True)

        with col_t2:
            df_g_show = df_g_mes.copy()
            if filtro_gasto_txt and not df_g_show.empty:
                df_g_show = df_g_show[df_g_show['concepto'].astype(str).str.contains(filtro_gasto_txt.strip(), case=False, na=False)]

            if df_g_show.empty:
                st.markdown(
                    '<div class="hx-panel">'
                    f'<div class="hx-panel-header"><div class="hx-panel-title">Gastos y compras del mes</div><span class="hx-header-badge">0 movs</span></div>'
                    '<div style="padding:28px 20px;text-align:center;color:#6b7280;font-size:0.84rem;">No hay gastos para mostrar con el filtro actual.</div>'
                    '</div>',
                    unsafe_allow_html=True
                )
            else:
                tot_g_show = float(df_g_show['monto'].abs().sum())
                rows_gastos = []
                for _, r in df_g_show.iterrows():
                    comp_badge = '<span class="badge-file">Adjunto</span>' if r['tiene_comprobante'] == 1 else ""
                    rows_gastos.append(
                        f'<tr>'
                        f'<td class="date-text">{esc(r["fecha"])}</td>'
                        f'<td>{esc(r["concepto"])}{comp_badge}</td>'
                        f'<td class="num-right" style="font-weight:700; color:#dc4a52;">{format_cop(abs(r["monto"]))}</td>'
                        f'</tr>'
                    )
                html_gastos = (
                    '<div class="hx-panel">'
                    f'<div class="hx-panel-header"><div class="hx-panel-title">Gastos y compras del mes</div><span class="hx-header-badge">{len(df_g_show)} movs</span></div>'
                    '<div class="salexito-table-wrap"><table class="salexito-table">'
                    '<thead><tr>'
                    '<th>Fecha</th>'
                    '<th>Concepto</th>'
                    '<th class="num-right">Monto</th>'
                    '</tr></thead>'
                    '<tbody>' + "".join(rows_gastos) + '</tbody>'
                    '<tfoot><tr>'
                    '<td colspan="2">TOTAL GASTOS</td>'
                    f'<td class="num-right" style="color:#dc4a52;">{format_cop(tot_g_show)}</td>'
                    '</tr></tfoot></table></div></div>'
                )
                st.markdown(html_gastos, unsafe_allow_html=True)


# =============================================================================
# VISTA 2: CARGAR CAJA DIARIA
# =============================================================================
elif active_page == "Cargar Caja":
    with st.container(border=True):
        render_section_card_header(
            "Importar cierre diario (.xlsx)",
            "Adjunta el archivo estándar del día (ej. 28-07-2026.xlsx) para previsualizar, ajustar y consolidar en caja.",
            "Paso 1 de 3"
        )
        uploaded_file = st.file_uploader("Archivo de cierre diario (.xlsx)", type=["xlsx"])

    if uploaded_file:
        summary, df_trans = parse_daily_excel(uploaded_file)
        if isinstance(df_trans, str):
            st.error(df_trans)
        else:
            st.success("Archivo procesado correctamente. Verifica los canales y edita cualquier fila antes de guardar.")
            with st.container(border=True):
                col_f1, _ = st.columns([1.4, 3.6])
                with col_f1:
                    fecha_final = st.date_input("Fecha del cierre", value=datetime.strptime(summary['fecha'], "%Y-%m-%d").date())
                fecha_str = fecha_final.strftime("%Y-%m-%d")

                render_kpi_grid([
                    {"label": "Efectivo", "value": format_cop(summary["efectivo"]), "accent": "green", "icon": "cash"},
                    {"label": "Nequi", "value": format_cop(summary["nequi"]), "accent": "blue", "icon": "phone"},
                    {"label": "Daviplata", "value": format_cop(summary["daviplata"]), "accent": "coral", "icon": "bank"},
                    {"label": "Banco", "value": format_cop(summary["banco"]), "accent": "slate", "icon": "layers"},
                    {"label": "Total día", "value": format_cop(summary["total"]), "accent": "yellow", "icon": "trend_up", "value_color": "#059669"}
                ], cols_class="hx-kpi-grid-5")

            with st.container(border=True):
                render_section_card_header("Movimientos detectados", "Puedes agregar, corregir o cambiar el código de pago (1 Efectivo · 2 Daviplata · 3 Nequi · 4 Banco).", f"{len(df_trans)} filas")
                df_edited = st.data_editor(
                    df_trans, num_rows="dynamic", use_container_width=True,
                    column_config={"codigo": st.column_config.SelectboxColumn("Código pago", options=[1, 2, 3, 4])}
                )
                st.write("")
                if st.button("Guardar e integrar en caja mensual", type="primary"):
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
                    st.success(f"Cierre del día {fecha_str} guardado correctamente.")


# =============================================================================
# VISTA 3: GASTOS MENSUALES Y BALANCE DE ARRASTRE
# =============================================================================
elif active_page == "Gastos y Balance":
    df_cierres_bal = df_c_global.copy()
    df_gastos_all = df_g_global.copy()
    df_deudas_bal = df_d_global.copy()

    meses_bal = set([date.today().strftime('%Y-%m')])
    if not df_cierres_bal.empty:
        meses_bal.update(pd.to_datetime(df_cierres_bal['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    if not df_gastos_all.empty:
        meses_bal.update(pd.to_datetime(df_gastos_all['fecha'], errors='coerce').dt.strftime('%Y-%m').dropna().unique())
    meses_bal_sorted = sorted(list(meses_bal))

    with st.container(border=True):
        col_b_hdr1, col_b_hdr2 = st.columns([3.5, 1.3])
        with col_b_hdr1:
            render_section_card_header(
                "Estado de ahorro y balance acumulado",
                "Arrastre histórico, resultado del período y patrimonio descontando cuentas por pagar."
            )
        with col_b_hdr2:
            mes_balance_sel = st.selectbox("Mes de corte", meses_bal_sorted, index=len(meses_bal_sorted) - 1, key="mes_corte_gastos")

    bal
