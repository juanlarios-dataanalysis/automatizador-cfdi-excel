"""
Automatizador CFDI — XML y ZIP a Excel (v2.0)

Aplicación web ejecutiva para contadores y contribuyentes en México:
  - Alineada a los 4 Visores oficiales del SAT (Nómina, Facturas Emitidas y
    Recibidas, Deducciones Personales Art. 151 LISR y Complementos de Pago).
  - Conciliación 1-a-1 opcional contra el Excel oficial del Visor de Nómina SAT.
  - Filtros interactivos en tiempo real, UUID visible en todas las vistas,
    tema Claro / Oscuro, preferencias personalizables y edición en tabla de
    cuentas contables con anonimización libre de PII.

Procesamiento estrictamente en memoria RAM.
"""

from __future__ import annotations

import copy
import sys
from datetime import date
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

# Prevent stale-module ImportError during Streamlit Cloud hot-reloads after git push
if "src.excel_builder" in sys.modules and not hasattr(sys.modules["src.excel_builder"], "DEFAULT_EXCEL_OPTIONS"):
    for _mod_name in [m for m in list(sys.modules) if m == "src" or m.startswith("src.")]:
        del sys.modules[_mod_name]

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
    submit_anonymized_feedback_optional,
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
# APPLE-INSPIRED LIGHT / DARK THEME ENGINE (ZERO EMOJIS)
# ==============================================================================
def inject_theme_css(dark_mode: bool) -> None:
    if dark_mode:
        bg = "#0B0E14"
        surface = "#141922"
        surface_alt = "#1B2230"
        border = "#283244"
        ink = "#F2F5F9"
        muted = "#9BA7B8"
        accent = "#4F86C6"
        accent_hover = "#3D73B3"
        hero_bg = "linear-gradient(135deg, #131B2B 0%, #1B2A44 100%)"
        hero_border = "#2A3B58"
        notice_bg = "rgba(79, 134, 198, 0.12)"
    else:
        bg = "#FFFFFF"
        surface = "#F5F5F7"
        surface_alt = "#FAFAFC"
        border = "#E5E5EA"
        ink = "#1D1D1F"
        muted = "#6E6E73"
        accent = "#1D3557"
        accent_hover = "#142640"
        hero_bg = "linear-gradient(135deg, #1D3557 0%, #274772 100%)"
        hero_border = "#1D3557"
        notice_bg = "rgba(29, 53, 87, 0.06)"

    st.markdown(
        f"""
        <style>
          html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
            background-color: {bg} !important;
            color: {ink} !important;
            font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Inter", "Segoe UI", sans-serif !important;
          }}
          [data-testid="stHeader"] {{
            background-color: {bg} !important;
          }}
          [data-testid="stToolbar"] {{
            color: {muted} !important;
          }}
          h1, h2, h3, h4, p, span, label, .stMarkdown {{
            color: {ink};
          }}
          [data-testid="stCaptionContainer"] p {{
            color: {muted} !important;
          }}
          .eyebrow-bar {{
            font-size: 0.72rem;
            font-weight: 600;
            letter-spacing: 0.10em;
            text-transform: uppercase;
            color: {muted};
            padding-top: 0.45rem;
          }}
          .hero-card {{
            background: {hero_bg};
            border: 1px solid {hero_border};
            border-radius: 14px;
            padding: 1.45rem 1.75rem;
            margin-top: 0.35rem;
            margin-bottom: 1.0rem;
          }}
          .hero-card h1 {{
            color: #FFFFFF !important;
            font-size: 1.72rem;
            font-weight: 650;
            letter-spacing: -0.02em;
            margin: 0 0 0.3rem 0;
          }}
          .hero-card p {{
            color: #D7E3F4 !important;
            font-size: 0.94rem;
            margin: 0;
            line-height: 1.45;
          }}
          .privacy-strip {{
            background-color: {notice_bg};
            border: 1px solid {border};
            border-left: 3px solid {accent};
            border-radius: 10px;
            padding: 0.72rem 1rem;
            font-size: 0.87rem;
            color: {ink};
            margin-bottom: 1.05rem;
          }}
          .privacy-strip strong {{
            color: {ink};
          }}
          [data-testid="stFileUploader"] section {{
            background-color: {surface} !important;
            border: 1px dashed {border} !important;
            border-radius: 12px !important;
          }}
          [data-testid="stFileUploader"] section small,
          [data-testid="stFileUploader"] section span {{
            color: {muted} !important;
          }}
          [data-testid="stMetric"] {{
            background-color: {surface};
            border: 1px solid {border};
            border-radius: 12px;
            padding: 0.85rem 1rem;
          }}
          [data-testid="stMetricLabel"] p {{
            color: {muted} !important;
            font-size: 0.78rem !important;
            font-weight: 500 !important;
          }}
          [data-testid="stMetricValue"] {{
            font-size: 1.38rem !important;
            font-weight: 650 !important;
            color: {ink} !important;
          }}
          [data-testid="stExpander"] {{
            background-color: {surface_alt} !important;
            border: 1px solid {border} !important;
            border-radius: 12px !important;
          }}
          [data-testid="stExpander"] summary p {{
            color: {ink} !important;
            font-weight: 500 !important;
          }}
          .stDownloadButton > button {{
            background-color: {accent} !important;
            color: #FFFFFF !important;
            font-weight: 600 !important;
            border-radius: 10px !important;
            border: none !important;
            padding: 0.55rem 1rem !important;
          }}
          .stDownloadButton > button:hover {{
            background-color: {accent_hover} !important;
            color: #FFFFFF !important;
          }}
          .stButton > button, [data-testid="stPopover"] > button {{
            background-color: {surface} !important;
            color: {ink} !important;
            border: 1px solid {border} !important;
            border-radius: 10px !important;
            font-weight: 500 !important;
          }}
          .stSelectbox > div > div, .stMultiSelect > div > div, .stTextInput > div > div > input {{
            background-color: {surface} !important;
            color: {ink} !important;
            border-color: {border} !important;
            border-radius: 9px !important;
          }}
          button[data-baseweb="tab"] p {{
            color: {muted} !important;
            font-weight: 500 !important;
          }}
          button[data-baseweb="tab"][aria-selected="true"] p {{
            color: {ink} !important;
            font-weight: 650 !important;
          }}
          .status-pill-ok {{
            display: inline-block;
            background: rgba(16, 185, 129, 0.14);
            color: {"#34D399" if dark_mode else "#065F46"};
            border: 1px solid rgba(16, 185, 129, 0.35);
            padding: 0.3rem 0.75rem;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
          }}
          .status-pill-warn {{
            display: inline-block;
            background: rgba(239, 68, 68, 0.14);
            color: {"#F87171" if dark_mode else "#991B1B"};
            border: 1px solid rgba(239, 68, 68, 0.35);
            padding: 0.3rem 0.75rem;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
          }}
          .app-footer {{
            margin-top: 2.8rem;
            padding-top: 0.9rem;
            border-top: 1px solid {border};
            text-align: center;
            font-size: 0.84rem;
            color: {muted};
          }}
        </style>
        """,
        unsafe_allow_html=True,
    )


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


def _style_plotly(fig, dark_mode: bool) -> Any:
    txt_col = "#E6EDF3" if dark_mode else "#1D1D1F"
    grid_col = "rgba(255,255,255,0.08)" if dark_mode else "rgba(0,0,0,0.06)"
    fig.update_layout(
        height=330,
        margin=dict(l=10, r=20, t=42, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=txt_col, family="-apple-system, BlinkMacSystemFont, Inter, sans-serif"),
        xaxis=dict(gridcolor=grid_col, zerolinecolor=grid_col),
        yaxis=dict(gridcolor="rgba(0,0,0,0)"),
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


def render_taxpayer_view(
    raw_bundle: Dict[str, Any],
    excel_opts: Dict[str, Any],
    dark_mode: bool,
    visor_reconciliation: Optional[Dict[str, Any]] = None,
    opt_in_feedback: bool = False,
) -> None:
    rfc = raw_bundle["rfc"]
    overrides_key = f"acct_overrides_{rfc}"
    if overrides_key not in st.session_state:
        st.session_state[overrides_key] = {}

    full_bundle = _apply_account_overrides(raw_bundle, st.session_state[overrides_key])
    decimals = int(excel_opts["decimales"])
    fmt_dt = str(excel_opts["formato_fecha"])

    # Header + Primary Export Controls
    col_title, col_dl = st.columns([2.8, 1.5])
    with col_title:
        st.subheader(full_bundle["nombre"])
        meta = [f"**RFC:** `{rfc}`", f"**Tipo:** {full_bundle['tipo_persona']}"]
        if full_bundle.get("regimen_fiscal"):
            meta.append(f"**Régimen:** {full_bundle['regimen_fiscal']}")
        if full_bundle.get("ejercicios"):
            meta.append(f"**Ejercicios:** {', '.join(str(y) for y in full_bundle['ejercicios'])}")
        st.caption("  |  ".join(meta))

    # Interactive Filter Bar
    all_recs = full_bundle["records"]
    ej_opts = ["Todos"] + sorted({str(r["ejercicio"]) for r in all_recs if r.get("ejercicio")})
    mes_opts = ["Todos"] + [MESES_ES[m] for m in sorted({r["mes_num"] for r in all_recs if r.get("mes_num")})]
    ef_opts = ["Todos"] + sorted({r["efecto"] for r in all_recs if r.get("efecto")})
    met_opts = ["Todos"] + sorted({r["metodo_pago"] for r in all_recs if r.get("metodo_pago")})
    cp_opts = ["Todas"] + sorted({
        (r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]))
        for r in all_recs
    })

    with st.expander("Filtros y búsqueda", expanded=False):
        f1, f2, f3, f4 = st.columns(4)
        sel_ej = f1.selectbox("Ejercicio", ej_opts, key=f"f_ej_{rfc}")
        sel_mes = f2.selectbox("Periodo (Mes)", mes_opts, key=f"f_mes_{rfc}")
        sel_ef = f3.selectbox("Tipo de Comprobante", ef_opts, key=f"f_ef_{rfc}")
        sel_met = f4.selectbox("Método de Pago", met_opts, key=f"f_met_{rfc}")

        f5, f6, f7 = st.columns([1.8, 2.0, 1.1])
        sel_cp = f5.selectbox("Contraparte (Emisor / Receptor)", cp_opts, key=f"f_cp_{rfc}")
        sel_q = f6.text_input("Buscar por UUID, RFC o Concepto", placeholder="Ej. 6AF514D6, honorarios, gasolina...", key=f"f_q_{rfc}")
        sel_obs = f7.checkbox("Solo con observaciones", value=False, key=f"f_obs_{rfc}")

    filters = {
        "ejercicio": sel_ej,
        "mes": sel_mes,
        "efecto": sel_ef,
        "metodo": sel_met,
        "contraparte": sel_cp,
        "query": sel_q,
        "solo_obs": sel_obs,
    }
    filters_active = (
        sel_ej != "Todos"
        or sel_mes != "Todos"
        or sel_ef != "Todos"
        or sel_met != "Todos"
        or sel_cp != "Todas"
        or bool(sel_q.strip())
        or sel_obs
    )

    view_bundle = _filter_bundle_records(full_bundle, filters) if filters_active else full_bundle
    fname_full = f"Papel_de_Trabajo_{rfc}_{safe_filename_slug(full_bundle['nombre'])}.xlsx"
    xlsx_full = build_taxpayer_workbook(
        full_bundle, options=excel_opts, visor_reconciliation=visor_reconciliation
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
            xlsx_filt = build_taxpayer_workbook(view_bundle, options=excel_opts)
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

    # KPI Row
    nom_neto = sum(r["total_mxn"] for r in nom_recs)
    emi_tot = sum(r["total_mxn"] for r in fac_emi)
    rec_tot = sum(r["total_mxn"] for r in fac_rec)
    isr_nom = sum(r["ded_isr"] for r in nom_recs)

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Comprobantes", f"{len(recs):,}")
    k2.metric("Nómina (Neto)", fmt_mxn(nom_neto, decimals) if nom_recs else "—")
    k3.metric("Facturas Emitidas", fmt_mxn(emi_tot, decimals) if fac_emi else "—")
    k4.metric("Facturas Recibidas", fmt_mxn(rec_tot, decimals) if fac_rec else "—")
    k5.metric(
        "Observaciones",
        len(alerts),
        delta="Revisar" if alerts else "Sin incidencias",
        delta_color="inverse" if alerts else "normal",
    )

    if not recs:
        st.info("Ningún comprobante coincide con los filtros seleccionados.")
        return

    # Dynamic Tabs
    tab_labels = ["Resumen", "Detalle Mensual (SAT)"]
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

    bar_primary = "#4F86C6" if dark_mode else "#1D3557"
    bar_secondary = "#34A874" if dark_mode else "#2E6B4E"

    # ------------------------------------------------------------------
    # TAB 1: RESUMEN
    # ------------------------------------------------------------------
    with tabs[t_idx]:
        t_idx += 1
        c_left, c_right = st.columns(2)
        if fac_rec:
            df_cat = pd.DataFrame([
                {"Cuenta Contable": r["cuenta_contable"], "Total MXN": r["total_mxn"]}
                for r in fac_rec
            ]).groupby("Cuenta Contable", as_index=False)["Total MXN"].sum().sort_values("Total MXN", ascending=True)
            fig = px.bar(
                df_cat, x="Total MXN", y="Cuenta Contable", orientation="h",
                title="Gastos por Cuenta Contable", color_discrete_sequence=[bar_primary], text_auto=",.0f",
            )
            fig.update_layout(yaxis_title="")
            c_left.plotly_chart(_style_plotly(fig, dark_mode), use_container_width=True, config={"displayModeBar": False})
        elif nom_recs:
            df_n_sum = pd.DataFrame([
                {
                    "Ejercicio": str(r.get("ejercicio") or ""),
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "ISR Retenido": r["ded_isr"],
                }
                for r in nom_recs
            ]).groupby("Ejercicio", as_index=False).sum()
            fig = px.bar(
                df_n_sum, x="Ejercicio", y=["Gravado", "Exento", "ISR Retenido"],
                barmode="group", title="Nómina por Ejercicio de Fecha de Pago",
                color_discrete_sequence=[bar_primary, "#6BA3D6", "#C94A4A"],
            )
            fig.update_layout(yaxis_title="MXN", legend_title="")
            c_left.plotly_chart(_style_plotly(fig, dark_mode), use_container_width=True, config={"displayModeBar": False})

        if fac_emi:
            df_emi_m = pd.DataFrame([
                {"Receptor": r.get("receptor_canon", r["receptor_nombre"]), "Total MXN": r["total_mxn"]}
                for r in fac_emi
            ]).groupby("Receptor", as_index=False)["Total MXN"].sum().sort_values("Total MXN", ascending=True)
            fig2 = px.bar(
                df_emi_m, x="Total MXN", y="Receptor", orientation="h",
                title="Ingresos Facturados por Cliente", color_discrete_sequence=[bar_secondary], text_auto=",.0f",
            )
            fig2.update_layout(yaxis_title="")
            c_right.plotly_chart(_style_plotly(fig2, dark_mode), use_container_width=True, config={"displayModeBar": False})
        elif nom_recs:
            df_emp = pd.DataFrame([
                {
                    "Ejercicio": r.get("ejercicio") or "",
                    "Retenedor / Contraparte": r.get("emisor_canon", r["emisor_nombre"]),
                    "Recibos": 1,
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "ISR Retenido": r["ded_isr"],
                    "Neto Pagado": r["total"],
                }
                for r in nom_recs
            ]).groupby(["Ejercicio", "Retenedor / Contraparte"], as_index=False).sum()
            c_right.markdown("**Resumen de Nómina por Ejercicio (Fecha de Pago)**")
            c_right.dataframe(df_emp, use_container_width=True, hide_index=True)

        if isr_nom > 0:
            st.info(f"ISR retenido acumulado en nómina: **{fmt_mxn(isr_nom, decimals)}** en {len(nom_recs)} recibo(s).")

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
    # TAB: NÓMINA (UUID UP FRONT!)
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

    # Helper for Editable Factura Tables (UUID UP FRONT + Inline Cuenta Contable Editor!)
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
        st.caption("Puedes ajustar directamente la columna **Cuenta Contable** haciendo doble clic; tu Excel se actualizará al instante.")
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

        # Detect any accountant corrections -> update overrides & optionally prepare PII-free feedback
        changed_rows = []
        rec_by_uuid = {r["uuid"]: r for r in f_recs}
        for orig_cat, new_cat, uid in zip(df_f["Cuenta Contable"], edited["Cuenta Contable"], df_f["UUID"]):
            if new_cat and new_cat != orig_cat:
                st.session_state[overrides_key][uid] = new_cat
                changed_rows.append((rec_by_uuid[uid], new_cat))

        if changed_rows:
            if opt_in_feedback:
                anon_payload = [anonymize_feedback_record(rec, cat) for rec, cat in changed_rows]
                submit_anonymized_feedback_optional(anon_payload)
            st.rerun()

    if fac_emi:
        with tabs[t_idx]:
            t_idx += 1
            render_editable_facturas(fac_emi, is_emi=True, key_suffix="emi")

    if fac_rec:
        with tabs[t_idx]:
            t_idx += 1
            render_editable_facturas(fac_rec, is_emi=False, key_suffix="rec")

    # ------------------------------------------------------------------
    # TAB: DEDUCCIONES PERSONALES (ART. 151 LISR)
    # ------------------------------------------------------------------
    if ded_pers:
        with tabs[t_idx]:
            t_idx += 1
            proc_tot = sum(r["total"] for r in ded_pers if r.get("deduccion_personal_estatus") == "Procede")
            noproc_tot = sum(r["total"] for r in ded_pers if r.get("deduccion_personal_estatus") == "No procede")
            d1, d2, d3 = st.columns(3)
            d1.metric("Total Deducciones (D01–D10)", fmt_mxn(sum(r["total"] for r in ded_pers), decimals))
            d2.metric("Procedentes (Bancarizadas)", fmt_mxn(proc_tot, decimals))
            d3.metric("No Procedentes (Efectivo / Error)", fmt_mxn(noproc_tot, decimals))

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

    # ------------------------------------------------------------------
    # TAB: PAGOS REP
    # ------------------------------------------------------------------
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

    # ------------------------------------------------------------------
    # TAB: OBSERVACIONES
    # ------------------------------------------------------------------
    if alerts:
        with tabs[t_idx]:
            t_idx += 1
            df_al = pd.DataFrame(alerts).rename(columns={"Severidad": "Prioridad"})
            if "Fecha" in df_al.columns:
                df_al["Fecha"] = df_al["Fecha"].apply(lambda d: fmt_date_val(d, fmt_dt))
            st.dataframe(df_al, use_container_width=True, hide_index=True)

    # ------------------------------------------------------------------
    # TAB: CONCILIACIÓN VISOR SAT
    # ------------------------------------------------------------------
    if visor_reconciliation is not None:
        with tabs[t_idx]:
            rec_obj = visor_reconciliation
            pill = (
                '<span class="status-pill-ok">Cuadrado al 100% contra el Visor SAT</span>'
                if rec_obj["cuadrado"]
                else '<span class="status-pill-warn">Se detectaron diferencias contra el Visor SAT</span>'
            )
            st.markdown(pill, unsafe_allow_html=True)
            st.markdown("<div style='height:0.5rem;'></div>", unsafe_allow_html=True)

            r1, r2, r3, r4 = st.columns(4)
            r1.metric("UUIDs en Visor SAT", rec_obj["visor_uuid_count"])
            r2.metric("UUIDs Coincidentes", rec_obj["matched_count"])
            r3.metric("Faltantes en tus XMLs", len(rec_obj["missing_in_xml"]))
            r4.metric("Adicionales en tus XMLs", len(rec_obj["extra_in_xml"]))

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
    if "opt_in_feedback" not in st.session_state:
        st.session_state["opt_in_feedback"] = False

    # Top Apple-style Utility Bar (Theme Switcher + Preferencias)
    u_left, u_mid, u_right = st.columns([3.4, 0.9, 0.9])
    with u_left:
        st.markdown('<div class="eyebrow-bar">CFDI 3.3 · 4.0 · ESTÁNDAR VISORES SAT</div>', unsafe_allow_html=True)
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
            inc_det = st.checkbox("Detalle Mensual estilo Visor SAT (Ene–Dic)", value=st.session_state["excel_opts"]["incluir_detalle_mensual_sat"])
            inc_uid = st.checkbox("Hoja oficial de UUIDs (Nómina)", value=st.session_state["excel_opts"]["incluir_hoja_uuids"])
            inc_des = st.checkbox("Desglose de Nómina (Tabla Dinámica)", value=st.session_state["excel_opts"]["incluir_desglose_nomina"])
            inc_cta = st.checkbox("Cuenta Contable sugerida", value=st.session_state["excel_opts"]["incluir_cuenta_contable"])
            st.divider()
            opt_in_fb = st.checkbox(
                "Compartir correcciones anonimizadas",
                value=st.session_state["opt_in_feedback"],
                help="Opcional. Si editas una cuenta contable, solo se envía el concepto genérico sin RFC, nombres, UUID ni montos exactos.",
            )
            st.session_state["opt_in_feedback"] = opt_in_fb
            st.session_state["excel_opts"] = {
                "incluir_detalle_mensual_sat": inc_det,
                "incluir_hoja_uuids": inc_uid,
                "incluir_desglose_nomina": inc_des,
                "incluir_cuenta_contable": inc_cta,
                "vista_compacta_impuestos": vista_imp.startswith("Compacta"),
                "decimales": 0 if dec_lbl.startswith("Sin") else 2,
                "formato_fecha": "yyyy-mm-dd" if dt_lbl == "AAAA-MM-DD" else "dd/mm/yyyy",
            }

    inject_theme_css(dark_mode)
    excel_opts = st.session_state["excel_opts"]

    # Clean Hero & Privacy Notice (Zero Emojis)
    st.markdown(
        """
        <div class="hero-card">
          <h1>Automatizador CFDI · XML y ZIP a Excel</h1>
          <p>Convierte descargas masivas del SAT en papeles de trabajo alineados a los Visores oficiales de Nómina, Facturación y Deducciones Personales.</p>
        </div>
        <div class="privacy-strip">
          <strong>Privacidad garantizada:</strong> tus archivos XML y ZIP se procesan exclusivamente en memoria durante esta sesión y nunca se guardan en ningún servidor.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Primary Uploader
    uploaded = st.file_uploader(
        "Arrastra aquí tu descarga masiva del SAT (.zip) o tus archivos .xml",
        type=["zip", "xml"],
        accept_multiple_files=True,
    )

    # Discreet Expanders: SAT Visor Reconciliation + Guide
    col_exp1, col_exp2 = st.columns(2)
    with col_exp1:
        with st.expander("Conciliar contra Excel del Visor de Nómina SAT (opcional)", expanded=False):
            st.caption(
                "Sube el archivo `.xlsx` descargado del Visor de Nómina del SAT (`DetalleMensual` y `UUIDs`) "
                "para detectar automáticamente comprobantes faltantes y diferencias mes por mes."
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
                1. **Sube uno o varios `.zip` o `.xml`** descargados del portal del SAT (CFDI 3.3 y 4.0, Nómina 1.2 y Pagos 2.0).
                2. **Alineación oficial SAT:** incluye `UUID` visible en cada tabla, matriz **Detalle Mensual (Enero–Diciembre)** por Fecha de Pago, hoja oficial de **UUIDs**, desglose de tasas de IVA (`16%`, `8%`, `0%`, `Exento`) y validación **Art. 151 LISR** en Deducciones Personales (`D01`–`D10`).
                3. **Uno o varios contribuyentes:** si subes un lote mixto, separa automáticamente cada Persona Física o Moral en su propio archivo Excel.
                4. **Conciliación contra Visor SAT:** opcionalmente adjunta el Excel del Visor del SAT para cuadrar UUIDs y montos mensuales en segundos.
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
                dup_txt = f" · {result['duplicates']} duplicado(s) omitido(s)" if result["duplicates"] else ""
                st.success(
                    f"Listo · **{result['unique_valid']}** comprobante(s) válido(s) · "
                    f"**{len(bundles)}** contribuyente(s) detectado(s){dup_txt}"
                )

                # Match SAT Visor reconciliation to matching taxpayer (or first with payroll)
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
                        dark_mode=dark_mode,
                        visor_reconciliation=reconciliations_by_rfc.get(b0["rfc"]),
                        opt_in_feedback=st.session_state["opt_in_feedback"],
                    )
                else:
                    # Apply any per-client account overrides before multi-client ZIP export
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
                        dark_mode=dark_mode,
                        visor_reconciliation=reconciliations_by_rfc.get(sel_bundle["rfc"]),
                        opt_in_feedback=st.session_state["opt_in_feedback"],
                    )

    st.markdown('<div class="app-footer">Desarrollado por Juan Pablo Larios</div>', unsafe_allow_html=True)


if __name__ == "__main__":
    main()
