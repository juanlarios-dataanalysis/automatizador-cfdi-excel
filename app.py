"""
Automatizador CFDI — XML y ZIP a Excel (v2.1)

Aplicación web ejecutiva inspirada en el diseño minimalista de Apple y las
visualizaciones financieras de QuickBooks, alineada a los 4 Visores oficiales
del SAT en México:
  - Visor de Nómina (Detalle Mensual Ene–Dic + hoja oficial de UUIDs)
  - Visor de Facturas Emitidas y Recibidas (PUE/PPD, IVA 16%/8%/0%/Exento, IEPS, Retenciones)
  - Visor de Deducciones Personales (Art. 151 LISR — D01 a D10)
  - Conciliador 1-a-1 contra Excel oficial del Visor de Nómina SAT
  - Filtros en tiempo real, Modo Claro / Oscuro real sin fallas de contraste,
    edición de cuentas contables y aprendizaje continuo libre de PII.
"""

from __future__ import annotations

import copy
import hashlib
import sys
from datetime import date
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# Prevent stale-module ImportError during Streamlit Cloud hot-reloads
if "src.excel_builder" in sys.modules and "incluir_contabilidad_formal" not in getattr(sys.modules["src.excel_builder"], "DEFAULT_EXCEL_OPTIONS", {}):
    for _mod_name in [m for m in list(sys.modules) if m == "src" or m.startswith("src.")]:
        del sys.modules[_mod_name]
if "src.ml_engine" in sys.modules and not hasattr(sys.modules["src.ml_engine"], "PortableExpenseClassifier"):
    for _mod_name in [m for m in list(sys.modules) if m == "src" or m.startswith("src.")]:
        del sys.modules[_mod_name]

from src.accounting_exporters import (
    build_standalone_accounting_workbook,
    export_anexo24_xml_zip,
    export_contpaqi_txt,
    export_policies_csv,
)
from src.accounting_policies import (
    AccountingConfig,
    AccountingLedgerBundle,
    generate_accounting_ledger,
)
from src.anexo24_catalog import list_editable_category_defaults
from src.cfdi_parser import (
    detect_and_split_taxpayers,
    iter_xml_from_uploads,
    parse_batch,
)
from src.excel_builder import (
    DEFAULT_EXCEL_OPTIONS,
    build_multi_client_zip,
    build_taxpayer_workbook,
    safe_filename_slug,
)
from src.ml_engine import MODELS_DIR, SATCFDIMLEngine
from src.privacy_anonymizer import (
    anonymize_feedback_record,
    extract_quality_gated_patterns,
    record_anonymized_learning,
)
from src.sat_catalogs import ACCOUNTING_CATEGORIES, DEDUCCION_PERSONAL_USOS, MESES_ES
from src.sat_visor_reconciler import (
    VISOR_ROW_KEYS,
    compute_xml_nomina_monthly,
    parse_sat_visor_excel,
    reconcile_against_sat_visor,
)

st.set_page_config(
    page_title="Automatizador CFDI | XML y ZIP a Excel",
    layout="wide",
    initial_sidebar_state="collapsed",
)


# ==============================================================================
# BULLETPROOF APPLE + QUICKBOOKS LIGHT / DARK THEME ENGINE (ZERO EMOJIS)
# ==============================================================================
def get_palette(dark_mode: bool) -> Dict[str, str]:
    if dark_mode:
        return {
            "bg": "#0F1014",
            "surface": "#181920",
            "surface_elev": "#20222B",
            "surface_hover": "#2A2D39",
            "border": "#2C2F3C",
            "ink": "#F5F5F7",
            "muted": "#989AA6",
            "accent": "#2E7CF6",
            "accent_hover": "#1D68DF",
            "green": "#22C55E",
            "teal": "#14B8A6",
            "amber": "#F59E0B",
            "red": "#EF4444",
            "indigo": "#6366F1",
            "shadow": "none",
            "notice_bg": "rgba(46, 124, 246, 0.10)",
            "grid": "rgba(255, 255, 255, 0.08)",
        }
    return {
        "bg": "#F7F8FA",
        "surface": "#FFFFFF",
        "surface_elev": "#FFFFFF",
        "surface_hover": "#F0F2F5",
        "border": "#E5E7EB",
        "ink": "#1D1D1F",
        "muted": "#6E6E73",
        "accent": "#1D3557",
        "accent_hover": "#13243C",
        "green": "#16A34A",
        "teal": "#0D9488",
        "amber": "#D97706",
        "red": "#DC2626",
        "indigo": "#2563EB",
        "shadow": "0 2px 12px rgba(15, 23, 42, 0.04)",
        "notice_bg": "rgba(29, 53, 87, 0.05)",
        "grid": "rgba(15, 23, 42, 0.07)",
    }


def inject_theme_css(dark_mode: bool) -> Dict[str, str]:
    p = get_palette(dark_mode)
    st.markdown(
        f"""
        <style>
          @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

          html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
            background-color: {p['bg']} !important;
            color: {p['ink']} !important;
            font-family: "Inter", -apple-system, BlinkMacSystemFont, "SF Pro Display", "Segoe UI", sans-serif !important;
            -webkit-font-smoothing: antialiased;
          }}
          [data-testid="stHeader"] {{
            background-color: {p['bg']} !important;
            border-bottom: none !important;
          }}
          [data-testid="stToolbar"], [data-testid="stToolbar"] button {{
            color: {p['muted']} !important;
          }}
          .block-container {{
            max-width: 1200px !important;
            padding-top: 4.8rem !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
            padding-bottom: 3rem !important;
          }}
          @media (max-width: 768px) {{
            .block-container {{
              padding-top: 4.3rem !important;
              padding-left: 1rem !important;
              padding-right: 1rem !important;
            }}
          }}

          /* Explicit text colors scoped safely */
          h1, h2, h3, h4, .stMarkdown p, .stMarkdown li, label, [data-testid="stWidgetLabel"] p {{
            color: {p['ink']} !important;
          }}
          [data-testid="stCaptionContainer"] p {{
            color: {p['muted']} !important;
          }}

          /* Top Eyebrow & Apple-style Open Hero */
          .eyebrow-label {{
            font-size: 0.72rem;
            font-weight: 600;
            letter-spacing: 0.12em;
            text-transform: uppercase;
            color: {p['muted']} !important;
            margin: 0;
          }}
          .utility-divider {{
            border-bottom: 1px solid {p['border']};
            margin: 0.35rem 0 0.85rem 0;
          }}
          .hero-wrap {{
            padding: 0.85rem 0 1.05rem 0;
          }}
          .hero-title {{
            font-size: clamp(1.75rem, 3.2vw, 2.5rem);
            font-weight: 700;
            letter-spacing: -0.03em;
            line-height: 1.12;
            color: {p['ink']} !important;
            margin: 0 0 0.55rem 0;
          }}
          .hero-sub {{
            font-size: 1.02rem;
            font-weight: 400;
            line-height: 1.5;
            color: {p['muted']} !important;
            max-width: 760px;
            margin: 0;
          }}
          .privacy-banner {{
            background-color: {p['notice_bg']};
            border: 1px solid {p['border']};
            border-left: 3px solid {p['accent']};
            border-radius: 12px;
            padding: 0.78rem 1.05rem;
            font-size: 0.86rem;
            line-height: 1.45;
            color: {p['ink']} !important;
            margin-bottom: 1.15rem;
          }}

          /* Bento Cards (QuickBooks / Apple aesthetic) */
          .qb-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
            gap: 0.9rem;
            margin: 0.75rem 0 1.15rem 0;
          }}
          .qb-card {{
            background-color: {p['surface']};
            border: 1px solid {p['border']};
            border-radius: 16px;
            padding: 1.1rem 1.25rem;
            box-shadow: {p['shadow']};
          }}
          .qb-card-eyebrow {{
            font-size: 0.70rem;
            font-weight: 600;
            letter-spacing: 0.09em;
            text-transform: uppercase;
            color: {p['muted']} !important;
            margin-bottom: 0.35rem;
          }}
          .qb-card-value {{
            font-size: 1.55rem;
            font-weight: 700;
            letter-spacing: -0.025em;
            color: {p['ink']} !important;
            line-height: 1.2;
            word-break: break-word;
          }}
          .qb-card-sub {{
            font-size: 0.80rem;
            color: {p['muted']} !important;
            margin-top: 0.35rem;
          }}
          .qb-dot {{
            display: inline-block;
            width: 8px;
            height: 8px;
            border-radius: 999px;
            margin-right: 6px;
            vertical-align: middle;
          }}

          /* QuickBooks Invoice Health Bar */
          .qb-health-card {{
            background-color: {p['surface']};
            border: 1px solid {p['border']};
            border-radius: 16px;
            padding: 1.05rem 1.25rem;
            box-shadow: {p['shadow']};
            margin-bottom: 1.05rem;
          }}
          .qb-bar-track {{
            display: flex;
            width: 100%;
            height: 11px;
            border-radius: 999px;
            overflow: hidden;
            background-color: {p['surface_hover']};
            margin: 0.65rem 0 0.55rem 0;
          }}
          .qb-health-row {{
            display: flex;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 0.8rem;
            font-size: 0.84rem;
            color: {p['muted']} !important;
          }}
          .qb-health-row strong {{
            color: {p['ink']} !important;
          }}

          /* Buttons — Fixes white-on-white on Preferencias & Upload in Dark Mode! */
          .stDownloadButton button,
          [data-testid="stBaseButton-primary"] {{
            background-color: {p['accent']} !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 999px !important;
            font-weight: 600 !important;
            padding: 0.52rem 1.2rem !important;
          }}
          .stDownloadButton button:hover,
          [data-testid="stBaseButton-primary"]:hover {{
            background-color: {p['accent_hover']} !important;
            color: #FFFFFF !important;
          }}
          .stDownloadButton button p,
          [data-testid="stBaseButton-primary"] p {{
            color: #FFFFFF !important;
          }}

          [data-testid="stBaseButton-secondary"],
          [data-testid="stPopover"] button,
          [data-testid="stFileUploaderDropzone"] button {{
            background-color: {p['surface_elev']} !important;
            color: {p['ink']} !important;
            border: 1px solid {p['border']} !important;
            border-radius: 999px !important;
            font-weight: 500 !important;
          }}
          [data-testid="stBaseButton-secondary"]:hover,
          [data-testid="stPopover"] button:hover,
          [data-testid="stFileUploaderDropzone"] button:hover {{
            background-color: {p['surface_hover']} !important;
            border-color: {p['accent']} !important;
          }}
          [data-testid="stBaseButton-secondary"] p,
          [data-testid="stPopover"] button p,
          [data-testid="stPopover"] button span,
          [data-testid="stPopover"] button svg,
          [data-testid="stFileUploaderDropzone"] button span,
          [data-testid="stFileUploaderDropzone"] button p {{
            color: {p['ink']} !important;
            fill: {p['ink']} !important;
          }}

          /* Popover Body & Dropdown Menus — Fixes white popup in Dark Mode! */
          [data-testid="stPopoverBody"],
          [data-testid="stPopoverBody"] > div,
          [data-baseweb="popover"],
          [data-baseweb="popover"] > div,
          [data-baseweb="popover"] > div > div,
          [data-baseweb="menu"],
          ul[role="listbox"] {{
            background-color: {p['surface_elev']} !important;
            color: {p['ink']} !important;
            border-color: {p['border']} !important;
            border-radius: 16px !important;
          }}
          [data-testid="stPopoverBody"],
          [data-baseweb="menu"] {{
            border: 1px solid {p['border']} !important;
          }}
          [data-testid="stPopoverBody"] p,
          [data-testid="stPopoverBody"] span,
          [data-testid="stPopoverBody"] label,
          [data-testid="stPopoverBody"] div,
          [data-testid="stCheckbox"] label p,
          [data-testid="stRadio"] label p,
          [data-testid="stToggle"] label p,
          [role="option"],
          [role="option"] span {{
            color: {p['ink']} !important;
          }}
          [role="option"]:hover,
          [aria-selected="true"][role="option"] {{
            background-color: {p['surface_hover']} !important;
          }}

          /* File Uploader Dropzone */
          [data-testid="stFileUploaderDropzone"] {{
            background-color: {p['surface']} !important;
            border: 1.5px dashed {p['border']} !important;
            border-radius: 16px !important;
            padding: 1.1rem !important;
          }}
          [data-testid="stFileUploaderDropzone"] small,
          [data-testid="stFileUploaderDropzoneInstructions"] span {{
            color: {p['muted']} !important;
          }}
          [data-testid="stFileUploaderFileName"],
          [data-testid="stFileUploaderFileData"] small {{
            color: {p['ink']} !important;
          }}

          /* Expanders, Inputs, Selectboxes */
          [data-testid="stExpander"] {{
            background-color: {p['surface']} !important;
            border: 1px solid {p['border']} !important;
            border-radius: 14px !important;
          }}
          [data-testid="stExpander"] summary,
          [data-testid="stExpander"] summary p,
          [data-testid="stExpander"] summary svg {{
            color: {p['ink']} !important;
            fill: {p['ink']} !important;
            font-weight: 500 !important;
          }}
          [data-baseweb="select"] > div,
          [data-baseweb="input"] > div,
          .stTextInput input {{
            background-color: {p['surface_elev']} !important;
            color: {p['ink']} !important;
            border-color: {p['border']} !important;
            border-radius: 10px !important;
          }}
          [data-baseweb="select"] span,
          [data-baseweb="select"] svg {{
            color: {p['ink']} !important;
            fill: {p['ink']} !important;
          }}

          /* Tabs */
          button[data-baseweb="tab"] p {{
            color: {p['muted']} !important;
            font-weight: 500 !important;
            font-size: 0.90rem !important;
          }}
          button[data-baseweb="tab"][aria-selected="true"] p {{
            color: {p['ink']} !important;
            font-weight: 650 !important;
          }}
          [data-baseweb="tab-highlight"] {{
            background-color: {p['accent']} !important;
          }}

          /* Alerts & Info Banners */
          [data-testid="stAlert"] {{
            background-color: {p['surface']} !important;
            border: 1px solid {p['border']} !important;
            border-radius: 12px !important;
          }}
          [data-testid="stAlert"] p {{
            color: {p['ink']} !important;
          }}

          /* Status Pills */
          .status-pill-ok {{
            display: inline-block;
            background: rgba(22, 163, 74, 0.14);
            color: {p['green']} !important;
            border: 1px solid rgba(22, 163, 74, 0.35);
            padding: 0.32rem 0.85rem;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
          }}
          .status-pill-warn {{
            display: inline-block;
            background: rgba(239, 68, 68, 0.14);
            color: {p['red']} !important;
            border: 1px solid rgba(239, 68, 68, 0.35);
            padding: 0.32rem 0.85rem;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
          }}

          /* Footer */
          .app-footer {{
            margin-top: 3rem;
            padding-top: 1rem;
            border-top: 1px solid {p['border']};
            text-align: center;
            font-size: 0.84rem;
            color: {p['muted']} !important;
          }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    return p


@st.cache_resource(show_spinner=False)
def load_engine() -> SATCFDIMLEngine:
    return SATCFDIMLEngine(MODELS_DIR)


@st.cache_data(show_spinner=False)
def parse_and_enrich_cached(file_payloads: Tuple[Tuple[str, bytes], ...]) -> Dict[str, Any]:
    engine = load_engine()
    sources = iter_xml_from_uploads(file_payloads)
    records, errors, duplicates = parse_batch(sources)
    bundles = detect_and_split_taxpayers(records)
    bundles = [engine.enrich_taxpayer_bundle(b) for b in bundles]
    return {
        "bundles": bundles,
        "unique_valid": len(records),
        "duplicates": duplicates,
        "errors": errors,
        "source_count": len(sources),
    }


def _safe_secrets_dict() -> Dict[str, Any]:
    try:
        return dict(st.secrets)
    except Exception:
        return {}


def fmt_mxn(val: float, decimals: int = 2) -> str:
    return f"${val:,.0f}" if decimals == 0 else f"${val:,.2f}"


def fmt_date_val(d: Optional[date], fmt_code: str) -> str:
    if not isinstance(d, date):
        return ""
    return d.strftime("%Y-%m-%d") if fmt_code == "yyyy-mm-dd" else d.strftime("%d/%m/%Y")


def _apply_account_overrides(bundle: Dict[str, Any], overrides: Dict[str, str]) -> Dict[str, Any]:
    if not overrides:
        return bundle
    cloned = copy.deepcopy(bundle)
    for r in cloned["records"]:
        if r["uuid"] in overrides:
            r["cuenta_contable"] = overrides[r["uuid"]]
    return cloned


def _filter_bundle_records(bundle: Dict[str, Any], filters: Dict[str, Any]) -> Dict[str, Any]:
    recs = bundle["records"]
    ej = filters["ejercicio"]
    mes = filters["mes"]
    efecto = filters["efecto"]
    metodo = filters["metodo"]
    contraparte = filters["contraparte"]
    query = filters["query"].strip().lower()
    solo_obs = filters["solo_obs"]

    filtered: List[Dict[str, Any]] = []
    for r in recs:
        if ej != "Todos" and str(r.get("ejercicio") or "") != ej:
            continue
        if mes != "Todos" and (r.get("periodo_mes") or "") != mes:
            continue
        if efecto != "Todos" and r.get("efecto") != efecto:
            continue
        if metodo != "Todos" and (r.get("metodo_pago") or "") != metodo:
            continue
        cp_nom = (
            r.get("receptor_canon", r["receptor_nombre"])
            if r["rol_contribuyente"] == "Emitido"
            else r.get("emisor_canon", r["emisor_nombre"])
        )
        if contraparte != "Todas" and cp_nom != contraparte:
            continue
        if solo_obs and not r.get("observacion_fiscal"):
            continue
        if query:
            hay = " ".join([
                r.get("uuid", ""),
                r.get("emisor_rfc", ""),
                r.get("receptor_rfc", ""),
                cp_nom,
                r.get("conceptos", ""),
                r.get("cuenta_contable", ""),
            ]).lower()
            if query not in hay:
                continue
        filtered.append(r)

    filt_uuids = {r["uuid"] for r in filtered}
    filt_alerts = [a for a in bundle.get("alerts", []) if a["UUID"] in filt_uuids]

    out = dict(bundle)
    out["records"] = filtered
    out["total_cfdis"] = len(filtered)
    out["alerts"] = filt_alerts
    return out


# ==============================================================================
# QUICKBOOKS / QUICKEN INSPIRED INTERACTIVE CHARTS
# ==============================================================================
def _build_cashflow_chart(
    fac_emi: List[Dict[str, Any]],
    fac_rec: List[Dict[str, Any]],
    nom_recs: List[Dict[str, Any]],
    pal: Dict[str, str],
) -> Optional[go.Figure]:
    """Monthly grouped bars + net balance line (QuickBooks Cash Flow / Quicken Net Income style)."""
    months_present = sorted({
        r.get("mes_num")
        for r in (fac_emi + fac_rec + nom_recs)
        if r.get("mes_num") and 1 <= int(r["mes_num"]) <= 12
    })
    if not months_present:
        return None

    m_labels = [MESES_ES[m][:3] for m in months_present]
    has_both_fac = bool(fac_emi and fac_rec)

    fig = go.Figure()
    if has_both_fac:
        ing_m = [round(sum(r["total_mxn"] for r in fac_emi if r.get("mes_num") == m and r["tipo"] == "I"), 2) for m in months_present]
        gas_m = [round(sum(r["total_mxn"] for r in fac_rec if r.get("mes_num") == m and r["tipo"] == "I"), 2) for m in months_present]
        net_m = [round(i - g, 2) for i, g in zip(ing_m, gas_m)]
        fig.add_trace(go.Bar(name="Ingresos", x=m_labels, y=ing_m, marker_color=pal["green"], marker_cornerradius=6))
        fig.add_trace(go.Bar(name="Gastos", x=m_labels, y=gas_m, marker_color=pal["indigo"], marker_cornerradius=6))
        fig.add_trace(go.Scatter(
            name="Flujo neto", x=m_labels, y=net_m, mode="lines+markers",
            line=dict(color=pal["amber"], width=2.5), marker=dict(size=7),
        ))
        title = "Flujo Mensual — Ingresos vs. Gastos"
    elif nom_recs:
        grav_m = [round(sum(r["perc_grav"] for r in nom_recs if r.get("mes_num") == m), 2) for m in months_present]
        exen_m = [round(sum(r["perc_exen"] for r in nom_recs if r.get("mes_num") == m), 2) for m in months_present]
        isr_m = [round(sum(r["ded_isr"] for r in nom_recs if r.get("mes_num") == m), 2) for m in months_present]
        fig.add_trace(go.Bar(name="Gravado", x=m_labels, y=grav_m, marker_color=pal["accent"], marker_cornerradius=6))
        fig.add_trace(go.Bar(name="Exento", x=m_labels, y=exen_m, marker_color=pal["green"], marker_cornerradius=6))
        fig.add_trace(go.Scatter(
            name="ISR Retenido", x=m_labels, y=isr_m, mode="lines+markers",
            line=dict(color=pal["red"], width=2.5), marker=dict(size=7),
        ))
        title = "Nómina Mensual — Gravado, Exento e ISR"
    elif fac_rec:
        gas_m = [round(sum(r["total_mxn"] for r in fac_rec if r.get("mes_num") == m and r["tipo"] == "I"), 2) for m in months_present]
        fig.add_trace(go.Bar(name="Facturas Recibidas", x=m_labels, y=gas_m, marker_color=pal["accent"], marker_cornerradius=6))
        title = "Evolución Mensual de Gastos y Deducciones"
    else:
        ing_m = [round(sum(r["total_mxn"] for r in fac_emi if r.get("mes_num") == m and r["tipo"] == "I"), 2) for m in months_present]
        fig.add_trace(go.Bar(name="Facturas Emitidas", x=m_labels, y=ing_m, marker_color=pal["green"], marker_cornerradius=6))
        title = "Evolución Mensual de Ingresos Facturados"

    fig.update_layout(
        title=dict(text=title, font=dict(size=14, color=pal["ink"])),
        barmode="group",
        height=340,
        margin=dict(l=8, r=12, t=46, b=16),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=pal["ink"], family="Inter, -apple-system, sans-serif", size=12),
        legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1.0, font=dict(color=pal["muted"])),
        xaxis=dict(gridcolor="rgba(0,0,0,0)", tickfont=dict(color=pal["muted"])),
        yaxis=dict(gridcolor=pal["grid"], zerolinecolor=pal["grid"], tickfont=dict(color=pal["muted"]), tickprefix="$"),
    )
    return fig


def _build_donut_chart(
    fac_rec: List[Dict[str, Any]],
    nom_recs: List[Dict[str, Any]],
    pal: Dict[str, str],
    decimals: int,
) -> Optional[go.Figure]:
    """QuickBooks / Quicken style hollow ring donut chart with center total."""
    ring_colors = [pal["accent"], pal["green"], pal["teal"], pal["indigo"], pal["amber"], "#EC4899", "#8B5CF6", "#64748B"]
    if fac_rec:
        df = pd.DataFrame([
            {"Categoría": r["cuenta_contable"], "Monto": r["total_mxn"]}
            for r in fac_rec if r["total_mxn"] > 0
        ])
        if df.empty:
            return None
        grp = df.groupby("Categoría", as_index=False)["Monto"].sum().sort_values("Monto", ascending=False)
        labels = grp["Categoría"].tolist()
        values = grp["Monto"].tolist()
        total_val = sum(values)
        title = "Gastos por Cuenta Contable"
    elif nom_recs:
        grav = sum(r["perc_grav"] for r in nom_recs)
        exen = sum(r["perc_exen"] for r in nom_recs)
        otros = sum(r["otros_pagos"] for r in nom_recs)
        pairs = [(lbl, val) for lbl, val in [("Percepciones Gravadas", grav), ("Percepciones Exentas", exen), ("Otros Pagos", otros)] if val > 0]
        if not pairs:
            return None
        labels = [x[0] for x in pairs]
        values = [x[1] for x in pairs]
        total_val = sum(values)
        title = "Composición de Percepciones de Nómina"
    else:
        return None

    fig = go.Figure(data=[
        go.Pie(
            labels=labels,
            values=values,
            hole=0.64,
            textinfo="percent",
            textfont=dict(color="#FFFFFF", size=11),
            marker=dict(colors=ring_colors[:len(labels)], line=dict(color=pal["surface"], width=2)),
            hovertemplate="<b>%{label}</b><br>$%{value:,.2f} (%{percent})<extra></extra>",
        )
    ])
    fig.update_layout(
        title=dict(text=title, font=dict(size=14, color=pal["ink"])),
        height=340,
        margin=dict(l=8, r=8, t=46, b=16),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=pal["ink"], family="Inter, -apple-system, sans-serif", size=12),
        legend=dict(orientation="v", yanchor="middle", y=0.5, font=dict(size=11, color=pal["muted"])),
        annotations=[dict(
            text=f"<b>{fmt_mxn(total_val, decimals)}</b><br><span style='font-size:10px;color:{pal['muted']}'>Total MXN</span>",
            x=0.5, y=0.5, font=dict(size=13, color=pal["ink"]), showarrow=False,
        )],
    )
    return fig


def _build_facturas_monthly_df(recs: List[Dict[str, Any]]) -> pd.DataFrame:
    rows_spec = [
        ("Comprobantes (Ingreso)", lambda rs: sum(1 for r in rs if r["tipo"] == "I")),
        ("Facturas PUE (Total)", lambda rs: round(sum(r["total"] for r in rs if r["tipo"] == "I" and r["metodo_pago"] == "PUE"), 2)),
        ("Facturas PPD (Total)", lambda rs: round(sum(r["total"] for r in rs if r["tipo"] == "I" and r["metodo_pago"] == "PPD"), 2)),
        ("Notas de Crédito — Egreso", lambda rs: round(sum(r["total"] for r in rs if r["tipo"] == "E"), 2)),
        ("Subtotal (Ingreso)", lambda rs: round(sum(r["subtotal"] for r in rs if r["tipo"] == "I"), 2)),
        ("Base IVA 16%", lambda rs: round(sum(r.get("base_iva_16", 0.0) for r in rs), 2)),
        ("IVA Trasladado 16%", lambda rs: round(sum(r.get("iva_16", 0.0) for r in rs), 2)),
        ("IVA Trasladado 8%", lambda rs: round(sum(r.get("iva_8", 0.0) for r in rs), 2)),
        ("Base IVA 0%", lambda rs: round(sum(r.get("base_iva_0", 0.0) for r in rs), 2)),
        ("Base Exenta", lambda rs: round(sum(r.get("base_exenta", 0.0) for r in rs), 2)),
        ("ISR Retenido", lambda rs: round(sum(r.get("isr_retenido_fac", 0.0) for r in rs), 2)),
        ("IVA Retenido", lambda rs: round(sum(r.get("iva_retenido_fac", 0.0) for r in rs), 2)),
        ("Total Neto", lambda rs: round(sum(r["total"] if r["tipo"] == "I" else -r["total"] for r in rs if r["tipo"] in ("I", "E")), 2)),
    ]
    out_rows = []
    for label, fn in rows_spec:
        entry: Dict[str, Any] = {"Concepto": label, "Total": fn(recs)}
        for m_idx in range(1, 13):
            m_recs = [r for r in recs if r.get("mes_num") == m_idx]
            entry[MESES_ES[m_idx]] = fn(m_recs)
        out_rows.append(entry)
    return pd.DataFrame(out_rows)


# ==============================================================================
# FORMAL ACCOUNTING WORKBENCH TAB (SAT ANEXO 24, POLICIES, TRIAL BALANCE & EXPORTS)
# ==============================================================================
def _render_formal_accounting_tab(
    rfc: str,
    taxpayer_name: str,
    ledger: AccountingLedgerBundle,
    cfg_state: Dict[str, Any],
    pal: Dict[str, str],
    decimals: int,
) -> None:
    """Render the Formal Accounting workbench tab (Policies, Trial Balance, P&L, Annex 24 XML, CONTPAQi)."""
    audit = ledger.audit_summary
    inc = ledger.income_statement
    counts = audit["counts_by_type"]
    bal_dot = pal["green"] if audit["all_balanced"] else pal["red"]
    bal_txt = "Cuadrado ($0.00)" if audit["all_balanced"] else f"Diferencia {fmt_mxn(audit['variance'], decimals)}"
    rep_iva_tot = audit["rep_iva_collected"] + audit["rep_iva_paid"]

    # Executive Accounting KPI Strip
    st.markdown(
        f"""
        <div class="qb-grid">
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['accent']};"></span>PÓLIZAS GENERADAS</div>
            <div class="qb-card-value">{audit['total_policies']:,}</div>
            <div class="qb-card-sub">Ingresos: {counts['Ingreso']} · Egresos: {counts['Egreso']} · Diario: {counts['Diario']}</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{bal_dot};"></span>PARTIDA DOBLE (DEBE = HABER)</div>
            <div class="qb-card-value">{bal_txt}</div>
            <div class="qb-card-sub">Sumas iguales: {fmt_mxn(audit['total_debits'], decimals)} ({audit['total_lines']:,} partidas)</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['teal']};"></span>IVA RECLASIFICADO (REP 2.0)</div>
            <div class="qb-card-value">{fmt_mxn(rep_iva_tot, decimals)}</div>
            <div class="qb-card-sub">Cobrado: {fmt_mxn(audit['rep_iva_collected'], decimals)} · Pagado: {fmt_mxn(audit['rep_iva_paid'], decimals)}</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['green'] if inc.pretax_profit >= 0 else pal['amber']};"></span>RESULTADO PRELIMINAR</div>
            <div class="qb-card-value">{fmt_mxn(float(inc.pretax_profit), decimals)}</div>
            <div class="qb-card-sub">Ingresos netos: {fmt_mxn(float(inc.net_revenue), decimals)} · Gastos: {fmt_mxn(float(inc.operating_expenses), decimals)}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not ledger.policies:
        st.info("No se generaron pólizas contables para los comprobantes visibles con los filtros actuales.")
        return

    # 4 Professional Accounting Exports Row
    slug = safe_filename_slug(taxpayer_name)
    d1, d2, d3, d4 = st.columns(4)
    with d1:
        st.download_button(
            label="Excel Contable (.xlsx)",
            data=build_standalone_accounting_workbook(ledger, decimals=decimals),
            file_name=f"Contabilidad_Anexo24_{rfc}_{slug}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_acct_xlsx_{rfc}",
        )
    with d2:
        st.download_button(
            label="XML SAT Anexo 24 (.zip)",
            data=export_anexo24_xml_zip(ledger),
            file_name=f"Contabilidad_Electronica_Anexo24_{rfc}.zip",
            mime="application/zip",
            use_container_width=True,
            key=f"dl_acct_xml_{rfc}",
        )
    with d3:
        st.download_button(
            label="Layout CONTPAQi (.txt)",
            data=export_contpaqi_txt(ledger),
            file_name=f"Polizas_CONTPAQi_{rfc}.txt",
            mime="text/plain",
            use_container_width=True,
            key=f"dl_acct_txt_{rfc}",
        )
    with d4:
        st.download_button(
            label="Libro Diario (.csv)",
            data=export_policies_csv(ledger),
            file_name=f"Libro_Diario_{rfc}.csv",
            mime="text/csv",
            use_container_width=True,
            key=f"dl_acct_csv_{rfc}",
        )

    # Interactive Accounting Settings & Editable Chart of Accounts (No YAML needed!)
    with st.expander("Configuración contable y personalización de cuentas (Anexo 24)", expanded=False):
        c1, c2, c3 = st.columns([1.4, 1.4, 1.2])
        mode_labels = [
            "Integral desde CFDI (PUE contado + PPD provisión + REP flujo)",
            "Solo provisiones contables en Póliza de Diario",
        ]
        sel_mode = c1.radio(
            "Tratamiento de flujo e IVA",
            mode_labels,
            index=0 if cfg_state["mode"] == "cfdi_cashflow" else 1,
            key=f"acct_mode_{rfc}",
        )
        cp_labels = [
            "Cuenta Global (105.01 Clientes / 201.01 Proveedores)",
            "Subcuenta automática por cada RFC (estilo catálogo detallado)",
        ]
        sel_cp = c2.radio(
            "Nivel de clientes y proveedores",
            cp_labels,
            index=0 if cfg_state["counterparty_mode"] == "global" else 1,
            key=f"acct_cp_{rfc}",
        )
        bank_code = c3.text_input("Cuenta de Bancos", value=cfg_state["bank_account_code"], key=f"acct_bcode_{rfc}")
        bank_name = c3.text_input("Nombre cuenta bancaria", value=cfg_state["bank_account_name"], key=f"acct_bname_{rfc}")
        sep_tc = c3.checkbox(
            "Separar Tarjeta de Crédito en 205.01",
            value=cfg_state["separate_credit_card"],
            key=f"acct_tc_{rfc}",
        )

        new_mode = "cfdi_cashflow" if sel_mode == mode_labels[0] else "accrual_only"
        new_cp = "global" if sel_cp == cp_labels[0] else "detailed"
        cfg_changed = (
            new_mode != cfg_state["mode"]
            or new_cp != cfg_state["counterparty_mode"]
            or bank_code.strip() != cfg_state["bank_account_code"]
            or bank_name.strip() != cfg_state["bank_account_name"]
            or sep_tc != cfg_state["separate_credit_card"]
        )
        if cfg_changed:
            cfg_state["mode"] = new_mode
            cfg_state["counterparty_mode"] = new_cp
            cfg_state["bank_account_code"] = bank_code.strip() or "102.01"
            cfg_state["bank_account_name"] = bank_name.strip() or "Bancos nacionales"
            cfg_state["separate_credit_card"] = sep_tc
            st.rerun()

        st.markdown("**Mapeo editable por categoría contable (código SAT Anexo 24)**")
        st.caption("Modifica cualquier código o nombre de cuenta y pulsa Aplicar para regenerar todas las pólizas, la balanza y los XML al instante.")
        defaults_tbl = list_editable_category_defaults()
        cur_custom = cfg_state.get("custom_category_accounts", {})
        for row in defaults_tbl:
            cat_k = row["Categoría Contable (ML)"]
            if cat_k in cur_custom:
                row["Código SAT (Anexo 24)"] = cur_custom[cat_k][0]
                row["Nombre de Cuenta Contable"] = cur_custom[cat_k][1]
        df_map = pd.DataFrame(defaults_tbl)
        edited_map = st.data_editor(
            df_map,
            use_container_width=True,
            hide_index=True,
            disabled=["Categoría Contable (ML)"],
            key=f"acct_map_editor_{rfc}",
        )
        b_apply, b_reset, _ = st.columns([1.2, 1.2, 2.6])
        if b_apply.button("Aplicar catálogo personalizado", key=f"btn_apply_cat_{rfc}", use_container_width=True):
            updated_custom: Dict[str, Tuple[str, str]] = {}
            base_lookup = {r["Categoría Contable (ML)"]: (r["Código SAT (Anexo 24)"], r["Nombre de Cuenta Contable"]) for r in list_editable_category_defaults()}
            for _, erow in edited_map.iterrows():
                ck = str(erow["Categoría Contable (ML)"])
                nc = str(erow["Código SAT (Anexo 24)"]).strip()
                nn = str(erow["Nombre de Cuenta Contable"]).strip()
                if nc and (nc, nn) != base_lookup.get(ck):
                    updated_custom[ck] = (nc, nn)
            cfg_state["custom_category_accounts"] = updated_custom
            st.rerun()
        if b_reset.button("Restablecer catálogo SAT", key=f"btn_reset_cat_{rfc}", use_container_width=True):
            cfg_state["custom_category_accounts"] = {}
            st.rerun()

    # Clean View Switcher inside Formal Accounting tab
    sub_view = st.radio(
        "Vista contable",
        ["Pólizas Contables (Libro Diario)", "Balanza de Comprobación", "Estado de Resultados", "Catálogo Anexo 24"],
        horizontal=True,
        label_visibility="collapsed",
        key=f"acct_subview_{rfc}",
    )

    if sub_view == "Pólizas Contables (Libro Diario)":
        pf1, pf2, pf3 = st.columns([1.1, 1.1, 2.2])
        sel_ptype = pf1.selectbox("Tipo de Póliza", ["Todas", "Ingreso", "Egreso", "Diario"], key=f"pf_type_{rfc}")
        month_opts = ["Todos"] + [f"{y}-{m:02d} ({MESES_ES.get(m, m)})" for y, m in ledger.months]
        sel_pmonth = pf2.selectbox("Mes Contable", month_opts, key=f"pf_mon_{rfc}")
        sel_pq = pf3.text_input("Buscar por folio, cuenta, concepto o UUID", placeholder="Ej. 601.48, ING-2025, 216.01...", key=f"pf_q_{rfc}").strip().lower()

        pol_rows = []
        for pol in ledger.policies:
            if sel_ptype != "Todas" and pol.policy_type_label != sel_ptype:
                continue
            if sel_pmonth != "Todos" and not sel_pmonth.startswith(f"{pol.year}-{pol.month:02d}"):
                continue
            for ln in pol.lines:
                if sel_pq:
                    hay = f"{pol.policy_id} {ln.account_code} {ln.account_name} {ln.concept} {ln.uuid_cfdi} {ln.counterparty_rfc}".lower()
                    if sel_pq not in hay:
                        continue
                pol_rows.append({
                    "Folio Póliza": pol.policy_id,
                    "Fecha": pol.date_iso,
                    "Tipo": pol.policy_type_label,
                    "Método": pol.payment_method,
                    "Cuenta": ln.account_code,
                    "Código SAT": ln.sat_group_code,
                    "Nombre de Cuenta": ln.account_name,
                    "Concepto": ln.concept,
                    "Folio Fiscal (UUID)": ln.uuid_cfdi,
                    "Cargo (Debe)": float(ln.debit),
                    "Abono (Haber)": float(ln.credit),
                })

        if pol_rows:
            df_pol = pd.DataFrame(pol_rows)
            sum_d_txt = fmt_mxn(df_pol["Cargo (Debe)"].sum(), decimals).replace("$", r"\$")
            sum_c_txt = fmt_mxn(df_pol["Abono (Haber)"].sum(), decimals).replace("$", r"\$")
            st.caption(
                f"Mostrando **{len(df_pol):,}** partidas · "
                f"Suma Cargos: **{sum_d_txt}** · "
                f"Suma Abonos: **{sum_c_txt}**"
            )
            st.dataframe(df_pol, use_container_width=True, hide_index=True)
        else:
            st.info("No hay partidas que coincidan con el filtro seleccionado.")

    elif sub_view == "Balanza de Comprobación":
        tb_opts = ["Balanza Acumulada del Periodo"] + [f"Mes {y}-{m:02d} ({MESES_ES.get(m, m)})" for y, m in ledger.months]
        sel_tb = st.selectbox("Periodo de la Balanza", tb_opts, key=f"tb_per_{rfc}")
        if sel_tb == tb_opts[0]:
            tb_rows = ledger.trial_balance
        else:
            ym_str = sel_tb.split()[1]
            y_s, m_s = ym_str.split("-")
            tb_rows = ledger.monthly_trial_balances.get((int(y_s), int(m_s)), [])

        df_tb = pd.DataFrame([
            {
                "Cuenta": r.account_code,
                "Código SAT": r.sat_group_code,
                "Nombre de Cuenta": r.name,
                "Rubro": r.group,
                "Naturaleza": "Deudora (D)" if r.nature == "D" else "Acreedora (A)",
                "Saldo Inicial": float(r.initial_balance),
                "Cargos (Debe)": float(r.debits),
                "Abonos (Haber)": float(r.credits),
                "Saldo Final": float(r.final_balance),
            }
            for r in tb_rows
        ])
        if not df_tb.empty:
            tb_d_txt = fmt_mxn(df_tb["Cargos (Debe)"].sum(), decimals).replace("$", r"\$")
            tb_c_txt = fmt_mxn(df_tb["Abonos (Haber)"].sum(), decimals).replace("$", r"\$")
            tb_diff_txt = fmt_mxn(df_tb["Cargos (Debe)"].sum() - df_tb["Abonos (Haber)"].sum(), decimals).replace("$", r"\$")
            st.caption(
                f"Total Cargos: **{tb_d_txt}** · "
                f"Total Abonos: **{tb_c_txt}** · "
                f"Diferencia: **{tb_diff_txt}**"
            )
            st.dataframe(df_tb, use_container_width=True, hide_index=True)

    elif sub_view == "Estado de Resultados":
        df_er = pd.DataFrame([
            {"Rubro Contable": "Ingresos Brutos (Ventas / Servicios / Nómina)", "Referencia SAT": "401.xx", "Importe (MXN)": float(inc.gross_revenue)},
            {"Rubro Contable": "(-) Devoluciones y Descuentos sobre Ventas", "Referencia SAT": "402.xx", "Importe (MXN)": float(inc.sales_returns_discounts)},
            {"Rubro Contable": "(=) Ingresos Netos", "Referencia SAT": "401 - 402", "Importe (MXN)": float(inc.net_revenue)},
            {"Rubro Contable": "(-) Costo de Ventas y Compras Netas", "Referencia SAT": "501 - 503", "Importe (MXN)": float(inc.cost_of_sales)},
            {"Rubro Contable": "(=) Utilidad Bruta", "Referencia SAT": "Margen Bruto", "Importe (MXN)": float(inc.gross_profit)},
            {"Rubro Contable": "(-) Gastos Generales de Operación (incluye Nómina)", "Referencia SAT": "601.xx", "Importe (MXN)": float(inc.operating_expenses)},
            {"Rubro Contable": "     de los cuales: Nómina, Aguinaldo, Prima y PTU", "Referencia SAT": "601.01–12", "Importe (MXN)": float(inc.payroll_expenses)},
            {"Rubro Contable": "(=) Utilidad de Operación", "Referencia SAT": "EBIT", "Importe (MXN)": float(inc.operating_profit)},
            {"Rubro Contable": "(+) Productos Financieros", "Referencia SAT": "702.xx", "Importe (MXN)": float(inc.financing_income)},
            {"Rubro Contable": "(-) Gastos Financieros y Comisiones", "Referencia SAT": "701.xx", "Importe (MXN)": float(inc.financing_expenses)},
            {"Rubro Contable": "(=) Resultado Antes de Impuestos", "Referencia SAT": "Preliminar", "Importe (MXN)": float(inc.pretax_profit)},
        ])
        st.dataframe(df_er, use_container_width=True, hide_index=True)

    else:
        df_cat = pd.DataFrame([
            {
                "Cuenta": a.account_code,
                "Código Agrupador SAT": a.sat_group_code,
                "Descripción": a.name,
                "Cuenta Padre": a.parent_code or "—",
                "Nivel": a.level,
                "Naturaleza": "Deudora (D)" if a.nature == "D" else "Acreedora (A)",
                "Rubro": a.group,
            }
            for a in ledger.chart_of_accounts
        ])
        st.dataframe(df_cat, use_container_width=True, hide_index=True)
        if ledger.excluded_records:
            st.markdown("#### Comprobantes excluidos de la balanza activa (Cancelados / Traslado)")
            st.dataframe(pd.DataFrame(ledger.excluded_records), use_container_width=True, hide_index=True)


# ==============================================================================
# TAXPAYER WORKBENCH VIEW
# ==============================================================================
def render_taxpayer_view(
    raw_bundle: Dict[str, Any],
    excel_opts: Dict[str, Any],
    pal: Dict[str, str],
    visor_reconciliation: Optional[Dict[str, Any]] = None,
) -> None:
    rfc = raw_bundle["rfc"]
    overrides_key = f"acct_overrides_{rfc}"
    if overrides_key not in st.session_state:
        st.session_state[overrides_key] = {}

    full_bundle = _apply_account_overrides(raw_bundle, st.session_state[overrides_key])
    decimals = int(excel_opts["decimales"])
    fmt_dt = str(excel_opts["formato_fecha"])

    # Taxpayer Header + Primary Downloads
    col_title, col_dl = st.columns([2.7, 1.5])
    with col_title:
        st.markdown(f"### {full_bundle['nombre']}")
        meta = [f"**RFC:** `{rfc}`", f"**Tipo:** {full_bundle['tipo_persona']}"]
        if full_bundle.get("regimen_fiscal"):
            meta.append(f"**Régimen:** {full_bundle['regimen_fiscal']}")
        if full_bundle.get("ejercicios"):
            meta.append(f"**Ejercicios:** {', '.join(str(y) for y in full_bundle['ejercicios'])}")
        st.caption("  |  ".join(meta))

    # Interactive Real-Time Filter Bar
    all_recs = full_bundle["records"]
    ej_opts = ["Todos"] + sorted({str(r["ejercicio"]) for r in all_recs if r.get("ejercicio")})
    mes_opts = ["Todos"] + [MESES_ES[m] for m in sorted({r["mes_num"] for r in all_recs if r.get("mes_num")})]
    ef_opts = ["Todos"] + sorted({r["efecto"] for r in all_recs if r.get("efecto")})
    met_opts = ["Todos"] + sorted({r["metodo_pago"] for r in all_recs if r.get("metodo_pago")})
    cp_opts = ["Todas"] + sorted({
        (r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]))
        for r in all_recs
    })

    with st.expander("Filtros y búsqueda en tiempo real", expanded=False):
        f1, f2, f3, f4 = st.columns(4)
        sel_ej = f1.selectbox("Ejercicio", ej_opts, key=f"f_ej_{rfc}")
        sel_mes = f2.selectbox("Periodo (Mes)", mes_opts, key=f"f_mes_{rfc}")
        sel_ef = f3.selectbox("Tipo de Comprobante", ef_opts, key=f"f_ef_{rfc}")
        sel_met = f4.selectbox("Método de Pago", met_opts, key=f"f_met_{rfc}")

        f5, f6, f7 = st.columns([1.8, 2.0, 1.1])
        sel_cp = f5.selectbox("Contraparte", cp_opts, key=f"f_cp_{rfc}")
        sel_q = f6.text_input("Buscar por UUID, RFC o Concepto", placeholder="Ej. 6AF514D6, honorarios, gasolina...", key=f"f_q_{rfc}")
        sel_obs = f7.checkbox("Solo con observaciones", value=False, key=f"f_obs_{rfc}")

    filters = {
        "ejercicio": sel_ej, "mes": sel_mes, "efecto": sel_ef,
        "metodo": sel_met, "contraparte": sel_cp, "query": sel_q, "solo_obs": sel_obs,
    }
    filters_active = (
        sel_ej != "Todos" or sel_mes != "Todos" or sel_ef != "Todos"
        or sel_met != "Todos" or sel_cp != "Todas" or bool(sel_q.strip()) or sel_obs
    )

    view_bundle = _filter_bundle_records(full_bundle, filters) if filters_active else full_bundle

    # Per-taxpayer Formal Accounting configuration (persisted in session state)
    acct_cfg_key = f"acct_cfg_{rfc}"
    if acct_cfg_key not in st.session_state:
        st.session_state[acct_cfg_key] = {
            "mode": "cfdi_cashflow",
            "counterparty_mode": "global",
            "bank_account_code": "102.01",
            "bank_account_name": "Bancos nacionales",
            "separate_credit_card": True,
            "custom_category_accounts": {},
        }
    cfg_state = st.session_state[acct_cfg_key]
    acct_config = AccountingConfig(
        mode=cfg_state["mode"],
        counterparty_mode=cfg_state["counterparty_mode"],
        bank_account_code=cfg_state["bank_account_code"],
        bank_account_name=cfg_state["bank_account_name"],
        separate_credit_card=cfg_state["separate_credit_card"],
        custom_category_accounts=dict(cfg_state["custom_category_accounts"]),
    )
    full_ledger = generate_accounting_ledger(full_bundle, config=acct_config)
    view_ledger = generate_accounting_ledger(view_bundle, config=acct_config) if filters_active else full_ledger

    fname_full = f"Papel_de_Trabajo_{rfc}_{safe_filename_slug(full_bundle['nombre'])}.xlsx"
    xlsx_full = build_taxpayer_workbook(
        full_bundle,
        options=excel_opts,
        visor_reconciliation=visor_reconciliation,
        accounting_ledger=full_ledger,
        accounting_config=acct_config,
    )

    with col_dl:
        st.download_button(
            label="Descargar Excel completo (.xlsx)",
            data=xlsx_full,
            file_name=fname_full,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_full_{rfc}",
        )
        if filters_active and view_bundle["records"]:
            xlsx_filt = build_taxpayer_workbook(
                view_bundle,
                options=excel_opts,
                accounting_ledger=view_ledger,
                accounting_config=acct_config,
            )
            st.download_button(
                label=f"Descargar vista filtrada ({len(view_bundle['records'])})",
                data=xlsx_filt,
                file_name=f"Papel_de_Trabajo_{rfc}_Filtrado.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"dl_filt_{rfc}",
            )

    if filters_active:
        st.caption(f"Mostrando **{len(view_bundle['records'])}** de **{len(full_bundle['records'])}** comprobantes según los filtros activos.")

    recs = view_bundle["records"]
    nom_recs = [r for r in recs if r["tipo"] == "N"]
    fac_rec = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Recibido"]
    fac_emi = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Emitido"]
    ded_pers = [r for r in fac_rec if r["tipo"] == "I" and r.get("uso_cfdi_cod") in DEDUCCION_PERSONAL_USOS]
    rep_recs = [r for r in recs if r["tipo"] == "P"]
    alerts = view_bundle.get("alerts", [])

    # Bento KPI Strip (Apple + QuickBooks clean cards — zero truncation on mobile/desktop!)
    nom_neto = sum(r["total_mxn"] for r in nom_recs)
    emi_tot = sum(r["total_mxn"] for r in fac_emi if r["tipo"] == "I")
    rec_tot = sum(r["total_mxn"] for r in fac_rec if r["tipo"] == "I")
    iva_tras = sum(r.get("iva_trasladado", 0.0) for r in fac_emi if r["tipo"] == "I")
    iva_acred = sum(r.get("iva_trasladado", 0.0) for r in fac_rec if r["tipo"] == "I")
    isr_nom = sum(r["ded_isr"] for r in nom_recs)

    card2_eyebrow = "INGRESOS FACTURADOS" if fac_emi else "NÓMINA NETA PAGADA"
    card2_val = fmt_mxn(emi_tot, decimals) if fac_emi else (fmt_mxn(nom_neto, decimals) if nom_recs else "—")
    card2_sub = f"IVA trasladado: {fmt_mxn(iva_tras, decimals)}" if fac_emi else (f"ISR retenido: {fmt_mxn(isr_nom, decimals)}" if nom_recs else "Sin registros")

    card3_eyebrow = "GASTOS Y DEDUCCIONES"
    card3_val = fmt_mxn(rec_tot, decimals) if fac_rec else "—"
    card3_sub = f"IVA acreditable: {fmt_mxn(iva_acred, decimals)}" if fac_rec else "Sin facturas recibidas"

    if fac_emi and fac_rec:
        iva_diff = iva_tras - iva_acred
        card4_eyebrow = "BALANCE IVA (TRAS. - ACRED.)"
        card4_val = fmt_mxn(iva_diff, decimals)
        card4_sub = f"{len(alerts)} observación(es) por revisar" if alerts else "Sin incidencias fiscales"
        card4_dot = pal["amber"] if alerts else pal["green"]
    else:
        card4_eyebrow = "SALUD FISCAL"
        card4_val = f"{len(alerts)} por revisar" if alerts else "Sin incidencias"
        card4_sub = "Revisar pestaña Observaciones" if alerts else "Todos los comprobantes cuadrados"
        card4_dot = pal["red"] if any(a["Severidad"] == "Alto" for a in alerts) else (pal["amber"] if alerts else pal["green"])

    st.markdown(
        f"""
        <div class="qb-grid">
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['accent']};"></span>COMPROBANTES</div>
            <div class="qb-card-value">{len(recs):,}</div>
            <div class="qb-card-sub">Nómina: {len(nom_recs)} · Emitidas: {len(fac_emi)} · Recibidas: {len(fac_rec)}</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['green']};"></span>{card2_eyebrow}</div>
            <div class="qb-card-value">{card2_val}</div>
            <div class="qb-card-sub">{card2_sub}</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['indigo']};"></span>{card3_eyebrow}</div>
            <div class="qb-card-value">{card3_val}</div>
            <div class="qb-card-sub">{card3_sub}</div>
          </div>
          <div class="qb-card">
            <div class="qb-card-eyebrow"><span class="qb-dot" style="background:{card4_dot};"></span>{card4_eyebrow}</div>
            <div class="qb-card-value">{card4_val}</div>
            <div class="qb-card-sub">{card4_sub}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not recs:
        st.info("Ningún comprobante coincide con los filtros seleccionados.")
        return

    # Dynamic Tabs
    tab_labels = ["Dashboard", "Detalle Mensual (SAT)", f"Contabilidad Formal ({view_ledger.audit_summary['total_policies']})"]
    if nom_recs:
        tab_labels.append(f"Nómina ({len(nom_recs)})")
    if fac_emi:
        tab_labels.append(f"Emitidas ({len(fac_emi)})")
    if fac_rec:
        tab_labels.append(f"Recibidas ({len(fac_rec)})")
    if ded_pers:
        tab_labels.append(f"Deducciones Personales ({len(ded_pers)})")
    if rep_recs:
        tab_labels.append(f"Pagos REP ({len(rep_recs)})")
    if alerts:
        tab_labels.append(f"Observaciones ({len(alerts)})")
    if visor_reconciliation is not None:
        tab_labels.append("Conciliación Visor SAT")

    tabs = st.tabs(tab_labels)
    t_idx = 0

    # ------------------------------------------------------------------
    # TAB 1: QUICKBOOKS-INSPIRED EXECUTIVE DASHBOARD (REACTS TO FILTERS!)
    # ------------------------------------------------------------------
    with tabs[t_idx]:
        t_idx += 1

        # QuickBooks Invoice Payment Health Bar (PUE / PPD con REP vs PPD sin REP)
        all_ing_fac = [r for r in (fac_emi + fac_rec) if r["tipo"] == "I"]
        if all_ing_fac:
            paid_rep_uuids = {p.get("id_documento") for r in rep_recs for p in r.get("pagos_rep", []) if p.get("id_documento")}
            pue_sum = sum(r["total_mxn"] for r in all_ing_fac if r.get("metodo_pago") == "PUE")
            ppd_paid_sum = sum(r["total_mxn"] for r in all_ing_fac if r.get("metodo_pago") == "PPD" and r["uuid"] in paid_rep_uuids)
            ppd_open_sum = sum(r["total_mxn"] for r in all_ing_fac if r.get("metodo_pago") == "PPD" and r["uuid"] not in paid_rep_uuids)
            tot_h = max(pue_sum + ppd_paid_sum + ppd_open_sum, 1.0)
            pct_pue = 100.0 * pue_sum / tot_h
            pct_rep = 100.0 * ppd_paid_sum / tot_h
            pct_open = 100.0 * ppd_open_sum / tot_h
            st.markdown(
                f"""
                <div class="qb-health-card">
                  <div class="qb-card-eyebrow">ESTATUS DE FACTURACIÓN (MÉTODO DE PAGO SAT)</div>
                  <div class="qb-bar-track">
                    <div style="width:{pct_pue:.1f}%;background:{pal['green']};"></div>
                    <div style="width:{pct_rep:.1f}%;background:{pal['teal']};"></div>
                    <div style="width:{pct_open:.1f}%;background:{pal['amber']};"></div>
                  </div>
                  <div class="qb-health-row">
                    <span><span class="qb-dot" style="background:{pal['green']};"></span><strong>{fmt_mxn(pue_sum, decimals)}</strong> PUE (Pago en una exhibición)</span>
                    <span><span class="qb-dot" style="background:{pal['teal']};"></span><strong>{fmt_mxn(ppd_paid_sum, decimals)}</strong> PPD con REP</span>
                    <span><span class="qb-dot" style="background:{pal['amber']};"></span><strong>{fmt_mxn(ppd_open_sum, decimals)}</strong> PPD sin REP en lote</span>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        c_left, c_right = st.columns(2)
        fig_cf = _build_cashflow_chart(fac_emi, fac_rec, nom_recs, pal)
        fig_dn = _build_donut_chart(fac_rec, nom_recs, pal, decimals)
        if fig_cf is not None:
            c_left.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})
        if fig_dn is not None:
            c_right.plotly_chart(fig_dn, use_container_width=True, config={"displayModeBar": False})
        elif fac_emi:
            df_top_c = pd.DataFrame([
                {"Cliente": r.get("receptor_canon", r["receptor_nombre"]), "Total": r["total_mxn"]}
                for r in fac_emi if r["tipo"] == "I"
            ]).groupby("Cliente", as_index=False)["Total"].sum().sort_values("Total", ascending=True)
            fig_c = go.Figure(go.Bar(
                x=df_top_c["Total"], y=df_top_c["Cliente"], orientation="h",
                marker_color=pal["green"], marker_cornerradius=6,
                text=[fmt_mxn(v, decimals) for v in df_top_c["Total"]], textposition="auto",
            ))
            fig_c.update_layout(
                title=dict(text="Principales Clientes Facturados", font=dict(size=14, color=pal["ink"])),
                height=340, margin=dict(l=8, r=16, t=46, b=16),
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color=pal["ink"], family="Inter, -apple-system, sans-serif"),
                xaxis=dict(gridcolor=pal["grid"], tickprefix="$", tickfont=dict(color=pal["muted"])),
                yaxis=dict(tickfont=dict(color=pal["muted"])),
            )
            c_right.plotly_chart(fig_c, use_container_width=True, config={"displayModeBar": False})

    # ------------------------------------------------------------------
    # TAB 2: DETALLE MENSUAL (ESTÁNDAR VISORES SAT — ENERO A DICIEMBRE)
    # ------------------------------------------------------------------
    with tabs[t_idx]:
        t_idx += 1
        if nom_recs:
            st.markdown("#### Visor de Nómina — Detalle Mensual (por Fecha de Pago)")
            nom_groups = sorted({
                (
                    r.get("ejercicio") or 0,
                    r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"],
                    r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                )
                for r in nom_recs
            })
            for ej_g, cp_rfc_g, cp_nom_g in nom_groups:
                sub_n = [
                    r for r in nom_recs
                    if (r.get("ejercicio") or 0) == ej_g
                    and (r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"]) == cp_rfc_g
                ]
                m_dict = compute_xml_nomina_monthly(sub_n)
                st.caption(f"**Ejercicio {ej_g}** · Retenedor / Contraparte: **{cp_nom_g}** (`{cp_rfc_g}`)")
                vis_rows = []
                for k_key, k_lbl in VISOR_ROW_KEYS:
                    row_obj: Dict[str, Any] = {"Concepto": k_lbl, "Total": m_dict[k_key][0]}
                    for m_i in range(1, 13):
                        row_obj[MESES_ES[m_i]] = m_dict[k_key][m_i]
                    vis_rows.append(row_obj)
                st.dataframe(pd.DataFrame(vis_rows), use_container_width=True, hide_index=True)

        if fac_emi:
            st.markdown("#### Visor de Facturas Emitidas — Detalle Mensual (PUE / PPD / IVA)")
            st.dataframe(_build_facturas_monthly_df(fac_emi), use_container_width=True, hide_index=True)

        if fac_rec:
            st.markdown("#### Visor de Facturas Recibidas — Detalle Mensual (PUE / PPD / IVA)")
            st.dataframe(_build_facturas_monthly_df(fac_rec), use_container_width=True, hide_index=True)

    # ------------------------------------------------------------------
    # TAB 3: CONTABILIDAD FORMAL (POLIZAS, BALANZA, ANEXO 24 Y CONTPAQi)
    # ------------------------------------------------------------------
    with tabs[t_idx]:
        t_idx += 1
        _render_formal_accounting_tab(
            rfc=rfc,
            taxpayer_name=full_bundle["nombre"],
            ledger=view_ledger,
            cfg_state=cfg_state,
            pal=pal,
            decimals=decimals,
        )

    # ------------------------------------------------------------------
    # TAB: NÓMINA (UUID UP FRONT)
    # ------------------------------------------------------------------
    if nom_recs:
        with tabs[t_idx]:
            t_idx += 1
            df_nom = pd.DataFrame([
                {
                    "Ejercicio": r.get("ejercicio") or "",
                    "Periodo": r.get("periodo_mes") or "",
                    "UUID": r["uuid"],
                    "Fecha de Pago": fmt_date_val(r["fecha_pago"], fmt_dt),
                    "Fecha Emisión": fmt_date_val(r["fecha_emision"], fmt_dt),
                    "Fecha Inicial": fmt_date_val(r.get("fecha_inicial_pago"), fmt_dt),
                    "Fecha Final": fmt_date_val(r.get("fecha_final_pago"), fmt_dt),
                    "Rol": r["rol_contribuyente"],
                    "Contraparte": r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "Otros Pagos": r["otros_pagos"],
                    "ISR": r["ded_isr"],
                    "IMSS": r["ded_imss"],
                    "Otras Ded.": r["ded_otras"],
                    "Neto Pagado": r["total"],
                    "Error Timbrado": r.get("error_timbrado", "NO"),
                    "Observación": r.get("observacion_fiscal", ""),
                }
                for r in nom_recs
            ])
            st.dataframe(df_nom, use_container_width=True, hide_index=True)

    # Editable Facturas Helper (UUID up front + inline Cuenta Contable editing -> automatic PII-free learning!)
    def render_editable_facturas(f_recs: List[Dict[str, Any]], is_emi: bool, key_suffix: str) -> None:
        cp_lbl = "Receptor" if is_emi else "Emisor"
        rows = []
        for r in f_recs:
            rows.append({
                "Ejercicio": r.get("ejercicio") or "",
                "Periodo": r.get("periodo_mes") or "",
                "UUID": r["uuid"],
                "Fecha": fmt_date_val(r["fecha_emision"], fmt_dt),
                "Efecto": r["efecto"],
                f"RFC {cp_lbl}": r["receptor_rfc"] if is_emi else r["emisor_rfc"],
                cp_lbl: r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"]),
                "Uso CFDI": r["uso_cfdi"],
                "Método": r["metodo_pago"],
                "Forma de Pago": r["forma_pago"],
                "Concepto": r["conceptos"],
                "Subtotal": r["subtotal"],
                "IVA 16%": r.get("iva_16", 0.0),
                "IVA 8%": r.get("iva_8", 0.0),
                "Base Exenta": r.get("base_exenta", 0.0),
                "ISR Ret.": r.get("isr_retenido_fac", 0.0),
                "IVA Ret.": r.get("iva_retenido_fac", 0.0),
                "Total": r["total"],
                "Cuenta Contable": r.get("cuenta_contable", ""),
                "Observación": r.get("observacion_fiscal", ""),
            })
        df_f = pd.DataFrame(rows)
        locked_cols = [c for c in df_f.columns if c != "Cuenta Contable"]
        st.caption("Haz doble clic en **Cuenta Contable** para reclasificar cualquier factura; el Excel y el aprendizaje anónimo se actualizan automáticamente.")
        edited = st.data_editor(
            df_f,
            use_container_width=True,
            hide_index=True,
            disabled=locked_cols,
            column_config={
                "Cuenta Contable": st.column_config.SelectboxColumn(
                    "Cuenta Contable",
                    options=ACCOUNTING_CATEGORIES,
                    required=True,
                ),
            },
            key=f"editor_{rfc}_{key_suffix}",
        )

        changed_rows = []
        rec_by_uuid = {r["uuid"]: r for r in f_recs}
        for orig_cat, new_cat, uid in zip(df_f["Cuenta Contable"], edited["Cuenta Contable"], df_f["UUID"]):
            if new_cat and new_cat != orig_cat:
                st.session_state[overrides_key][uid] = new_cat
                changed_rows.append((rec_by_uuid[uid], new_cat))

        if changed_rows:
            anon_rows = [anonymize_feedback_record(rec, cat, origen="correccion") for rec, cat in changed_rows]
            record_anonymized_learning(anon_rows, secrets_map=_safe_secrets_dict())
            st.rerun()

    if fac_emi:
        with tabs[t_idx]:
            t_idx += 1
            render_editable_facturas(fac_emi, is_emi=True, key_suffix="emi")

    if fac_rec:
        with tabs[t_idx]:
            t_idx += 1
            render_editable_facturas(fac_rec, is_emi=False, key_suffix="rec")

    # Deducciones Personales
    if ded_pers:
        with tabs[t_idx]:
            t_idx += 1
            proc_tot = sum(r["total"] for r in ded_pers if r.get("deduccion_personal_estatus") == "Procede")
            noproc_tot = sum(r["total"] for r in ded_pers if r.get("deduccion_personal_estatus") == "No procede")
            st.markdown(
                f"""
                <div class="qb-grid">
                  <div class="qb-card"><div class="qb-card-eyebrow">DEDUCCIONES PERSONALES (D01–D10)</div><div class="qb-card-value">{fmt_mxn(sum(r['total'] for r in ded_pers), decimals)}</div></div>
                  <div class="qb-card"><div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['green']};"></span>PROCEDENTES (BANCARIZADAS)</div><div class="qb-card-value">{fmt_mxn(proc_tot, decimals)}</div></div>
                  <div class="qb-card"><div class="qb-card-eyebrow"><span class="qb-dot" style="background:{pal['red']};"></span>NO PROCEDENTES (EFECTIVO)</div><div class="qb-card-value">{fmt_mxn(noproc_tot, decimals)}</div></div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            df_dp = pd.DataFrame([
                {
                    "Fecha": fmt_date_val(r["fecha_emision"], fmt_dt),
                    "UUID": r["uuid"],
                    "RFC Emisor": r["emisor_rfc"],
                    "Emisor": r.get("emisor_canon", r["emisor_nombre"]),
                    "Tipo de Deducción": r["uso_cfdi"],
                    "Clave SAT": r.get("clave_prod_serv_principal", ""),
                    "Concepto": r["conceptos"],
                    "Forma de Pago": r["forma_pago"],
                    "Total": r["total"],
                    "Estatus Art. 151": r.get("deduccion_personal_estatus", ""),
                    "Motivo": r.get("deduccion_personal_motivo", ""),
                }
                for r in ded_pers
            ])
            st.dataframe(df_dp, use_container_width=True, hide_index=True)

    # Pagos REP
    if rep_recs:
        with tabs[t_idx]:
            t_idx += 1
            rep_rows = []
            for r in rep_recs:
                for p in r.get("pagos_rep", []):
                    rep_rows.append({
                        "Fecha de Pago": fmt_date_val(p.get("fecha_pago") or r["fecha_emision"], fmt_dt),
                        "UUID Complemento (REP)": r["uuid"],
                        "UUID Factura Pagada": p.get("id_documento", ""),
                        "Rol": r["rol_contribuyente"],
                        "Contraparte": r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                        "Parcialidad": p.get("parcialidad", 1),
                        "Forma de Pago": p.get("forma_pago", ""),
                        "Importe Pagado": p.get("imp_pagado", 0.0),
                        "IVA Pagado": p.get("iva_pagado", 0.0),
                        "Saldo Insoluto": p.get("saldo_insoluto", 0.0),
                    })
            st.dataframe(pd.DataFrame(rep_rows), use_container_width=True, hide_index=True)

    # Observaciones
    if alerts:
        with tabs[t_idx]:
            t_idx += 1
            df_al = pd.DataFrame(alerts).rename(columns={"Severidad": "Prioridad"})
            if "Fecha" in df_al.columns:
                df_al["Fecha"] = df_al["Fecha"].apply(lambda d: fmt_date_val(d, fmt_dt))
            st.dataframe(df_al, use_container_width=True, hide_index=True)

    # Conciliación Visor SAT
    if visor_reconciliation is not None:
        with tabs[t_idx]:
            rec_obj = visor_reconciliation
            pill = (
                '<span class="status-pill-ok">Cuadrado al 100% contra el Visor SAT</span>'
                if rec_obj["cuadrado"]
                else '<span class="status-pill-warn">Se detectaron diferencias contra el Visor SAT</span>'
            )
            st.markdown(pill, unsafe_allow_html=True)
            st.markdown(
                f"""
                <div class="qb-grid">
                  <div class="qb-card"><div class="qb-card-eyebrow">UUIDS VISOR SAT</div><div class="qb-card-value">{rec_obj['visor_uuid_count']}</div></div>
                  <div class="qb-card"><div class="qb-card-eyebrow">COINCIDENTES</div><div class="qb-card-value">{rec_obj['matched_count']}</div></div>
                  <div class="qb-card"><div class="qb-card-eyebrow">FALTANTES EN XML</div><div class="qb-card-value">{len(rec_obj['missing_in_xml'])}</div></div>
                  <div class="qb-card"><div class="qb-card-eyebrow">ADICIONALES EN XML</div><div class="qb-card-value">{len(rec_obj['extra_in_xml'])}</div></div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if rec_obj["monthly_diffs"]:
                st.markdown("#### Diferencias Mensuales (Tus XMLs menos Visor SAT)")
                st.dataframe(pd.DataFrame(rec_obj["monthly_diffs"]), use_container_width=True, hide_index=True)
            if rec_obj["missing_in_xml"]:
                st.markdown("#### UUIDs en el Visor SAT que faltan en tus XMLs")
                st.dataframe(pd.DataFrame(rec_obj["missing_in_xml"]), use_container_width=True, hide_index=True)
            if rec_obj["extra_in_xml"]:
                st.markdown("#### UUIDs en tus XMLs que no figuran en el Visor SAT")
                st.dataframe(pd.DataFrame(rec_obj["extra_in_xml"]), use_container_width=True, hide_index=True)


def main() -> None:
    if "dark_mode" not in st.session_state:
        st.session_state["dark_mode"] = False
    if "excel_opts" not in st.session_state:
        st.session_state["excel_opts"] = dict(DEFAULT_EXCEL_OPTIONS)
    if "recorded_batch_hashes" not in st.session_state:
        st.session_state["recorded_batch_hashes"] = set()

    # Clean Top Utility Strip (vertically centered, clear below Streamlit top bar on Desktop & Mobile)
    u_left, u_mid, u_right = st.columns([3.4, 0.9, 0.9], vertical_alignment="center")
    with u_left:
        st.markdown('<div class="eyebrow-label">CFDI 3.3 · 4.0 · VISORES SAT · CONTABILIDAD ANEXO 24</div>', unsafe_allow_html=True)
    with u_mid:
        dark_mode = st.toggle("Modo oscuro", value=st.session_state["dark_mode"], key="toggle_dark_mode")
        st.session_state["dark_mode"] = dark_mode
    with u_right:
        with st.popover("Preferencias", use_container_width=True):
            st.markdown("**Formato y Exportación a Excel**")
            vista_imp = st.radio(
                "Columnas de impuestos en Facturas",
                ["Completa (todas las tasas SAT)", "Compacta (oculta tasas en cero)"],
                index=1 if st.session_state["excel_opts"]["vista_compacta_impuestos"] else 0,
            )
            dec_lbl = st.radio(
                "Decimales en montos",
                ["2 decimales ($1,234.56)", "Sin decimales ($1,235)"],
                index=1 if st.session_state["excel_opts"]["decimales"] == 0 else 0,
            )
            dt_lbl = st.radio(
                "Formato de fecha",
                ["DD/MM/AAAA (SAT)", "AAAA-MM-DD"],
                index=1 if st.session_state["excel_opts"]["formato_fecha"] == "yyyy-mm-dd" else 0,
            )
            st.divider()
            st.markdown("**Hojas del Papel de Trabajo**")
            inc_det = st.checkbox("Detalle Mensual Visor SAT (Ene–Dic)", value=st.session_state["excel_opts"]["incluir_detalle_mensual_sat"])
            inc_uid = st.checkbox("Hoja oficial de UUIDs (Nómina)", value=st.session_state["excel_opts"]["incluir_hoja_uuids"])
            inc_des = st.checkbox("Desglose de Nómina (Tabla Dinámica)", value=st.session_state["excel_opts"]["incluir_desglose_nomina"])
            inc_cta = st.checkbox("Cuenta Contable sugerida", value=st.session_state["excel_opts"]["incluir_cuenta_contable"])
            inc_pol = st.checkbox("Contabilidad Formal (Pólizas, Balanza y Edo. Resultados)", value=st.session_state["excel_opts"].get("incluir_contabilidad_formal", True))
            st.session_state["excel_opts"] = {
                "incluir_detalle_mensual_sat": inc_det,
                "incluir_hoja_uuids": inc_uid,
                "incluir_desglose_nomina": inc_des,
                "incluir_cuenta_contable": inc_cta,
                "incluir_contabilidad_formal": inc_pol,
                "vista_compacta_impuestos": vista_imp.startswith("Compacta"),
                "decimales": 0 if dec_lbl.startswith("Sin") else 2,
                "formato_fecha": "yyyy-mm-dd" if dt_lbl == "AAAA-MM-DD" else "dd/mm/yyyy",
            }

    pal = inject_theme_css(dark_mode)
    excel_opts = st.session_state["excel_opts"]

    # Subtle top navigation divider + Open Apple-style Typographic Hero
    st.markdown(
        """
        <div class="utility-divider"></div>
        <div class="hero-wrap">
          <div class="hero-title">Automatizador CFDI · XML y ZIP a Excel</div>
          <div class="hero-sub">Convierte descargas masivas del SAT en papeles de trabajo y tableros financieros alineados a los Visores oficiales de Nómina, Facturación y Deducciones Personales.</div>
        </div>
        <div class="privacy-banner">
          <strong>Privacidad fiscal:</strong> tus archivos XML y ZIP se procesan únicamente en memoria y nunca se almacenan. En cada corrida exitosa, el sistema puede registrar exclusivamente patrones comerciales genéricos totalmente anonimizados (sin RFC, nombres, UUID ni montos exactos) para mejorar continuamente la clasificación contable.
        </div>
        """,
        unsafe_allow_html=True,
    )

    uploaded = st.file_uploader(
        "Arrastra aquí tu descarga masiva del SAT (.zip) o tus archivos .xml",
        type=["zip", "xml"],
        accept_multiple_files=True,
    )

    col_exp1, col_exp2 = st.columns(2)
    with col_exp1:
        with st.expander("Conciliar contra Excel del Visor de Nómina SAT (opcional)", expanded=False):
            st.caption(
                "Sube el archivo `.xlsx` oficial del Visor de Nómina SAT (`DetalleMensual` y `UUIDs`) "
                "para detectar al instante comprobantes faltantes y diferencias mes por mes."
            )
            visor_file = st.file_uploader(
                "Archivo Excel del Visor SAT (.xlsx)",
                type=["xlsx"],
                accept_multiple_files=False,
                key="visor_sat_uploader",
            )
    with col_exp2:
        with st.expander("¿Cómo funciona?", expanded=False):
            st.markdown(
                """
                1. **Sube uno o varios `.zip` o `.xml`** del SAT (CFDI 3.3 y 4.0, Nómina 1.2 y Pagos 2.0).
                2. **Estándar oficial SAT:** `UUID` al frente en cada tabla, matriz **Detalle Mensual (Enero–Diciembre)**, hoja de **UUIDs**, desglose de tasas de IVA (`16%`, `8%`, `0%`, `Exento`) y validación **Art. 151 LISR** (`D01`–`D10`).
                3. **Contabilidad Formal (Anexo 24):** genera automáticamente **Pólizas de Ingreso, Egreso y Diario** con partida doble exacta (`PUE`, `PPD` + reclasificación de IVA vía `REP 2.0`), **Balanza de Comprobación**, **Estado de Resultados**, **XML oficiales SAT v1.3** y **Layout CONTPAQi (.txt)**.
                4. **Multi-contribuyente y Visor SAT:** separa automáticamente cada Persona Física o Moral en su propio Excel y concilia folio por folio contra el Excel del Visor de Nómina SAT.
                """
            )

    visor_data: Optional[Dict[str, Any]] = None
    if visor_file is not None:
        try:
            visor_data = parse_sat_visor_excel(visor_file.getvalue())
            v_meta = visor_data["metadata"]
            st.info(
                f"Visor SAT cargado · Ejercicio **{v_meta.get('ejercicio') or 'N/D'}** · "
                f"**{len(visor_data['visor_uuids'])}** UUIDs listos para conciliar."
            )
        except Exception as exc:
            st.warning(f"No se pudo leer el archivo del Visor SAT: {exc}")

    if uploaded:
        payloads = tuple((f.name, f.getvalue()) for f in uploaded)
        with st.spinner("Organizando comprobantes y generando el papel de trabajo..."):
            result = parse_and_enrich_cached(payloads)

        if result["source_count"] == 0:
            st.warning("No se encontraron archivos `.xml` dentro de los archivos seleccionados.")
        else:
            if result["errors"]:
                st.warning(
                    f"Se detectaron **{len(result['errors'])} archivo(s) con error de lectura** y se omitieron del reporte."
                )
                with st.expander("Ver detalle de archivos con error"):
                    for fname, msg in result["errors"]:
                        st.markdown(f"- `{fname}`: {msg}")

            bundles = result["bundles"]
            if not bundles:
                st.error("Ninguno de los archivos pudo procesarse como un CFDI válido del SAT.")
            else:
                # Automatic quality-gated PII-free learning on EVERY successful valid run!
                batch_sig = hashlib.sha1(b"".join(raw for _, raw in payloads)).hexdigest()
                if batch_sig not in st.session_state["recorded_batch_hashes"]:
                    st.session_state["recorded_batch_hashes"].add(batch_sig)
                    quality_patterns = extract_quality_gated_patterns(bundles, min_auto_confidence=0.85)
                    if quality_patterns:
                        record_anonymized_learning(quality_patterns, secrets_map=_safe_secrets_dict())

                dup_txt = f" · {result['duplicates']} duplicado(s) omitido(s)" if result["duplicates"] else ""
                st.success(
                    f"Listo · **{result['unique_valid']}** comprobante(s) válido(s) · "
                    f"**{len(bundles)}** contribuyente(s) detectado(s){dup_txt}"
                )

                reconciliations_by_rfc: Dict[str, Dict[str, Any]] = {}
                if visor_data is not None:
                    v_rfc = visor_data["metadata"].get("contribuyente_rfc", "")
                    target_b = next((b for b in bundles if b["rfc"] == v_rfc), None)
                    if target_b is None:
                        target_b = next((b for b in bundles if any(r["tipo"] == "N" for r in b["records"])), bundles[0])
                    reconciliations_by_rfc[target_b["rfc"]] = reconcile_against_sat_visor(target_b, visor_data)

                if len(bundles) == 1:
                    b0 = bundles[0]
                    render_taxpayer_view(
                        b0,
                        excel_opts=excel_opts,
                        pal=pal,
                        visor_reconciliation=reconciliations_by_rfc.get(b0["rfc"]),
                    )
                else:
                    enriched_bundles = [
                        _apply_account_overrides(b, st.session_state.get(f"acct_overrides_{b['rfc']}", {}))
                        for b in bundles
                    ]
                    multi_zip, _ = build_multi_client_zip(
                        enriched_bundles, options=excel_opts, reconciliations_by_rfc=reconciliations_by_rfc
                    )

                    col_info, col_zip = st.columns([2.6, 1.4])
                    with col_info:
                        st.markdown(
                            f"### Se detectaron {len(bundles)} contribuyentes\n"
                            "Cada uno cuenta con su propio **Papel de Trabajo en Excel** independiente, además de un **Índice General**."
                        )
                    with col_zip:
                        st.markdown("<div style='height: 0.55rem;'></div>", unsafe_allow_html=True)
                        st.download_button(
                            label=f"Descargar todos en ZIP ({len(bundles)} Excels)",
                            data=multi_zip,
                            file_name=f"Papeles_de_Trabajo_SAT_{len(bundles)}_Clientes.zip",
                            mime="application/zip",
                            use_container_width=True,
                        )

                    firm_rows = []
                    for b in enriched_bundles:
                        recs_b = b["records"]
                        firm_rows.append({
                            "RFC": b["rfc"],
                            "Contribuyente": b["nombre"],
                            "Tipo Persona": b["tipo_persona"],
                            "Ejercicios": ", ".join(str(y) for y in b.get("ejercicios", [])),
                            "Comprobantes": b["total_cfdis"],
                            "Nómina (Neto)": sum(r["total_mxn"] for r in recs_b if r["tipo"] == "N"),
                            "Emitidas": sum(r["total_mxn"] for r in recs_b if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Emitido"),
                            "Recibidas": sum(r["total_mxn"] for r in recs_b if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Recibido"),
                            "Observaciones": len(b.get("alerts", [])),
                        })
                    st.dataframe(pd.DataFrame(firm_rows), use_container_width=True, hide_index=True)

                    st.divider()
                    options = {
                        f"{b['rfc']} — {b['nombre']} ({b['tipo_persona']} · {b['total_cfdis']} comprobantes)": b
                        for b in bundles
                    }
                    selected_label = st.selectbox("Revisar contribuyente en detalle:", list(options.keys()))
                    sel_bundle = options[selected_label]
                    render_taxpayer_view(
                        sel_bundle,
                        excel_opts=excel_opts,
                        pal=pal,
                        visor_reconciliation=reconciliations_by_rfc.get(sel_bundle["rfc"]),
                    )

    st.markdown('<div class="app-footer">Desarrollado por Juan Pablo Larios</div>', unsafe_allow_html=True)


if __name__ == "__main__":
    main()
