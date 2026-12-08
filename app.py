"""
SAT CFDI AI Workbench — Standalone Web App for Mexican Accountants.

Autonomous processing of SAT Descarga Masiva (.zip / .xml):
  - Single or multi-client automatic detection (Personas Físicas & Personas Morales)
  - 100% deterministic SAT Anexo 20 parsing (CFDI 3.3 & 4.0, Nómina 1.2, REP 2.0)
  - Autonomous ML Expense Categorization (trained on 52,514 official SAT codes)
  - Hybrid Isolation Forest + Mexican LISR/CFF Fiscal Risk Audit
  - 1-click download of clean, formula-driven Excel workpapers (.xlsx or multi-client .zip)

Files are processed strictly in RAM and are never persisted to disk.
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

from src.cfdi_parser import (
    detect_and_split_taxpayers,
    iter_xml_from_uploads,
    iter_xml_sources,
    parse_batch,
)
from src.excel_builder import (
    build_multi_client_zip,
    build_taxpayer_workbook,
    safe_filename_slug,
)
from src.ml_engine import MODELS_DIR, SATCFDIMLEngine

PROJECT_ROOT = Path(__file__).resolve().parent
DEMO_ZIP_PATH = PROJECT_ROOT / "sample_data" / "Demo_Descarga_Masiva_SAT_MultiCliente.zip"

st.set_page_config(
    page_title="SAT CFDI AI Workbench | Papel de Trabajo Contable",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Subtle classic accounting CSS styling
st.markdown(
    """
    <style>
      .main-header {
        background: linear-gradient(90deg, #1F3864 0%, #2C4D82 100%);
        color: #FFFFFF;
        padding: 1.15rem 1.5rem;
        border-radius: 10px;
        margin-bottom: 1rem;
      }
      .main-header h1 {
        color: #FFFFFF;
        font-size: 1.65rem;
        margin: 0 0 0.25rem 0;
        font-weight: 700;
      }
      .main-header p {
        color: #DCE6F7;
        margin: 0;
        font-size: 0.95rem;
      }
      .privacy-badge {
        background-color: #EDF2F8;
        border-left: 4px solid #1F3864;
        padding: 0.65rem 1rem;
        border-radius: 6px;
        font-size: 0.88rem;
        color: #1F2937;
        margin-bottom: 1rem;
      }
      .stDownloadButton > button {
        background-color: #1F3864;
        color: #FFFFFF;
        font-weight: 600;
        border-radius: 6px;
        border: none;
      }
      .stDownloadButton > button:hover {
        background-color: #15284A;
        color: #FFFFFF;
      }
      [data-testid="stMetricValue"] {
        font-size: 1.42rem !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_resource(show_spinner="Cargando modelos de Machine Learning SAT...")
def load_ml_engine() -> SATCFDIMLEngine:
    return SATCFDIMLEngine(MODELS_DIR)


def run_autonomous_pipeline(
    sources: List[Tuple[str, bytes]], engine: SATCFDIMLEngine
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    records, errors, duplicates = parse_batch(sources)
    bundles = detect_and_split_taxpayers(records)
    bundles = [engine.enrich_taxpayer_bundle(b) for b in bundles]

    single_xlsx: bytes = b""
    single_fname: str = ""
    multi_zip: bytes = b""
    per_client_map: Dict[str, Tuple[str, bytes]] = {}

    if len(bundles) == 1:
        b0 = bundles[0]
        single_fname = f"Papel_de_Trabajo_{b0['rfc']}_{safe_filename_slug(b0['nombre'])}.xlsx"
        single_xlsx = build_taxpayer_workbook(b0)
        per_client_map[b0["rfc"]] = (single_fname, single_xlsx)
    elif len(bundles) > 1:
        multi_zip, per_client_list = build_multi_client_zip(bundles)
        for b, (fname, xbytes) in zip(bundles, per_client_list):
            per_client_map[b["rfc"]] = (fname, xbytes)

    elapsed_ms = (time.perf_counter() - t0) * 1000.0
    return {
        "bundles": bundles,
        "total_xml_scanned": len(sources),
        "unique_valid": len(records),
        "duplicates": duplicates,
        "errors": errors,
        "elapsed_ms": elapsed_ms,
        "single_xlsx": single_xlsx,
        "single_fname": single_fname,
        "multi_zip": multi_zip,
        "per_client_map": per_client_map,
    }


def fmt_mxn(val: float) -> str:
    return f"${val:,.2f}"


def render_taxpayer_detail(bundle: Dict[str, Any], fname: str, xlsx_bytes: bytes) -> None:
    recs = bundle["records"]
    nom_recs = [r for r in recs if r["tipo"] == "N"]
    fac_rec = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Recibido"]
    fac_emi = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Emitido"]
    rep_recs = [r for r in recs if r["tipo"] == "P"]
    alerts = bundle.get("alerts", [])

    col_title, col_dl = st.columns([3, 1.3])
    with col_title:
        st.subheader(f"{bundle['nombre']}")
        meta = [f"**RFC:** `{bundle['rfc']}`", f"**Tipo:** {bundle['tipo_persona']}"]
        if bundle.get("regimen_fiscal"):
            meta.append(f"**Régimen:** {bundle['regimen_fiscal']}")
        if bundle.get("ejercicios"):
            meta.append(f"**Ejercicios:** {', '.join(str(y) for y in bundle['ejercicios'])}")
        st.caption("  |  ".join(meta))
    with col_dl:
        st.download_button(
            label="⬇️ Descargar Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_{bundle['rfc']}",
        )

    # Top KPI strip
    nom_neto = sum(r["total_mxn"] for r in nom_recs)
    emi_tot = sum(r["total_mxn"] for r in fac_emi)
    rec_tot = sum(r["total_mxn"] for r in fac_rec)
    isr_nom = sum(r["ded_isr"] for r in nom_recs)

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("CFDIs Únicos", f"{bundle['total_cfdis']:,}")
    k2.metric("Nómina (Neto)", fmt_mxn(nom_neto) if nom_recs else "—")
    k3.metric("Facturas Emitidas", fmt_mxn(emi_tot) if fac_emi else "—")
    k4.metric("Facturas Recibidas", fmt_mxn(rec_tot) if fac_rec else "—")
    k5.metric("Alertas Fiscales / ML", len(alerts), delta="Revisar" if alerts else "Limpio", delta_color="inverse" if alerts else "normal")

    # Dynamic Tabs (cleanly show only what exists!)
    tab_labels = ["Resumen y Clasificación ML"]
    if nom_recs:
        tab_labels.append(f"Nómina ({len(nom_recs)})")
    if fac_emi:
        tab_labels.append(f"Emitidas ({len(fac_emi)})")
    if fac_rec:
        tab_labels.append(f"Recibidas ({len(fac_rec)})")
    if rep_recs:
        tab_labels.append(f"Pagos REP ({len(rep_recs)})")
    if alerts:
        tab_labels.append(f"Alertas Fiscales ({len(alerts)})")

    tabs = st.tabs(tab_labels)
    t_idx = 0

    # Tab 1: Resumen & ML Category Chart
    with tabs[t_idx]:
        t_idx += 1
        c_left, c_right = st.columns(2)
        if fac_rec:
            df_cat = pd.DataFrame([
                {"Cuenta Contable (ML)": r["cuenta_contable"], "Total MXN": r["total_mxn"]}
                for r in fac_rec
            ])
            grp_cat = df_cat.groupby("Cuenta Contable (ML)", as_index=False)["Total MXN"].sum().sort_values("Total MXN", ascending=True)
            fig = px.bar(
                grp_cat,
                x="Total MXN",
                y="Cuenta Contable (ML)",
                orientation="h",
                title="Gastos por Cuenta Contable (ML)",
                color_discrete_sequence=["#1F3864"],
                text_auto=",.0f",
            )
            fig.update_layout(height=340, margin=dict(l=10, r=20, t=42, b=10), yaxis_title="")
            c_left.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
        elif nom_recs:
            df_n_sum = pd.DataFrame([
                {
                    "Ejercicio": str((r["fecha_pago"] or r["fecha_emision"]).year),
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "ISR Retenido": r["ded_isr"],
                    "Neto Pagado": r["total"],
                }
                for r in nom_recs
            ]).groupby("Ejercicio", as_index=False).sum()
            fig = px.bar(
                df_n_sum,
                x="Ejercicio",
                y=["Gravado", "Exento", "ISR Retenido"],
                barmode="group",
                title="Nómina por Ejercicio de Fecha de Pago (Criterio SAT)",
                color_discrete_sequence=["#1F3864", "#4A77B5", "#C0392B"],
            )
            fig.update_layout(height=340, margin=dict(l=10, r=20, t=42, b=10), yaxis_title="MXN")
            c_left.plotly_chart(fig, use_container_width=True)

        if fac_emi:
            df_emi_m = pd.DataFrame([
                {"Receptor": r.get("receptor_canon", r["receptor_nombre"]), "Total MXN": r["total_mxn"]}
                for r in fac_emi
            ]).groupby("Receptor", as_index=False)["Total MXN"].sum().sort_values("Total MXN", ascending=True)
            fig2 = px.bar(
                df_emi_m,
                x="Total MXN",
                y="Receptor",
                orientation="h",
                title="Ingresos Facturados por Cliente",
                color_discrete_sequence=["#2E6B4E"],
                text_auto=",.0f",
            )
            fig2.update_layout(height=340, margin=dict(l=10, r=20, t=42, b=10), yaxis_title="")
            c_right.plotly_chart(fig2, use_container_width=True, config={"displayModeBar": False})
        elif nom_recs:
            df_emp = pd.DataFrame([
                {
                    "Ejercicio": (r["fecha_pago"] or r["fecha_emision"]).year,
                    "Contraparte": r.get("emisor_canon", r["emisor_nombre"]),
                    "Recibos": 1,
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "ISR": r["ded_isr"],
                    "Neto Pagado": r["total"],
                }
                for r in nom_recs
            ]).groupby(["Ejercicio", "Contraparte"], as_index=False).sum()
            c_right.markdown("**Resumen de Nómina por Ejercicio (Fecha de Pago)**")
            c_right.dataframe(df_emp, use_container_width=True, hide_index=True)

        if isr_nom > 0:
            st.info(f"ISR Retenido acumulado en Nómina: **{fmt_mxn(isr_nom)}** across {len(nom_recs)} recibo(s).")

    # Tab: Nómina
    if nom_recs:
        with tabs[t_idx]:
            t_idx += 1
            df_nom = pd.DataFrame([
                {
                    "Ejercicio": (r["fecha_pago"] or r["fecha_emision"]).year,
                    "Fecha de Pago": r["fecha_pago"],
                    "Fecha Emisión": r["fecha_emision"],
                    "Periodo": r["periodo"],
                    "Rol": r["rol_contribuyente"],
                    "Contraparte": r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "Otros Pagos": r["otros_pagos"],
                    "ISR": r["ded_isr"],
                    "IMSS": r["ded_imss"],
                    "Otras Ded.": r["ded_otras"],
                    "Neto Pagado": r["total"],
                    "Observación": r.get("observacion_fiscal", ""),
                }
                for r in nom_recs
            ])
            st.dataframe(df_nom, use_container_width=True, hide_index=True)

    # Tab: Emitidas
    if fac_emi:
        with tabs[t_idx]:
            t_idx += 1
            df_e = pd.DataFrame([
                {
                    "Fecha": r["fecha_emision"],
                    "Efecto": r["efecto"],
                    "RFC Receptor": r["receptor_rfc"],
                    "Receptor": r.get("receptor_canon", r["receptor_nombre"]),
                    "Método": r["metodo_pago"],
                    "Forma Pago": r["forma_pago"],
                    "Concepto": r["conceptos"],
                    "Subtotal": r["subtotal"],
                    "IVA Tras.": r["imp_trasladados"],
                    "Retenciones": r["imp_retenidos"],
                    "Total": r["total"],
                    "Cuenta Contable (ML)": r.get("cuenta_contable", ""),
                    "Confianza": f"{r.get('confianza_ml', 0.0):.0%}",
                    "Observación Fiscal": r.get("observacion_fiscal", ""),
                }
                for r in fac_emi
            ])
            st.dataframe(df_e, use_container_width=True, hide_index=True)

    # Tab: Recibidas
    if fac_rec:
        with tabs[t_idx]:
            t_idx += 1
            df_r = pd.DataFrame([
                {
                    "Fecha": r["fecha_emision"],
                    "Efecto": r["efecto"],
                    "RFC Emisor": r["emisor_rfc"],
                    "Emisor": r.get("emisor_canon", r["emisor_nombre"]),
                    "Uso CFDI": r["uso_cfdi"],
                    "Método": r["metodo_pago"],
                    "Forma Pago": r["forma_pago"],
                    "Concepto": r["conceptos"],
                    "Subtotal": r["subtotal"],
                    "IVA Tras.": r["imp_trasladados"],
                    "Retenciones": r["imp_retenidos"],
                    "Total": r["total"],
                    "Cuenta Contable (ML)": r.get("cuenta_contable", ""),
                    "Confianza": f"{r.get('confianza_ml', 0.0):.0%}",
                    "Observación Fiscal": r.get("observacion_fiscal", ""),
                }
                for r in fac_rec
            ])
            st.dataframe(df_r, use_container_width=True, hide_index=True)

    # Tab: Pagos REP
    if rep_recs:
        with tabs[t_idx]:
            t_idx += 1
            rep_rows = []
            for r in rep_recs:
                for p in r.get("pagos_rep", []):
                    rep_rows.append({
                        "Fecha Pago": p.get("fecha_pago") or r["fecha_emision"],
                        "Rol": r["rol_contribuyente"],
                        "Contraparte": r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                        "UUID Factura Pagada": p.get("id_documento", ""),
                        "Parcialidad": p.get("parcialidad", 1),
                        "Forma Pago": p.get("forma_pago", ""),
                        "Importe Pagado": p.get("imp_pagado", 0.0),
                        "Saldo Insoluto": p.get("saldo_insoluto", 0.0),
                    })
            st.dataframe(pd.DataFrame(rep_rows), use_container_width=True, hide_index=True)

    # Tab: Alertas Fiscales
    if alerts:
        with tabs[t_idx]:
            df_al = pd.DataFrame(alerts)
            st.dataframe(df_al, use_container_width=True, hide_index=True)


def main() -> None:
    engine = load_ml_engine()

    # Header
    st.markdown(
        """
        <div class="main-header">
          <h1>SAT CFDI AI Workbench — Papel de Trabajo Contable Autónomo</h1>
          <p>Descarga Masiva SAT (CFDI 3.3 / 4.0, Nómina 1.2, REP 2.0) · Separación Automática Multi-Contribuyente · Clasificación Contable y Auditoría ML</p>
        </div>
        <div class="privacy-badge">
          🔒 <strong>Privacidad Fiscal:</strong> Todos los archivos XML y ZIP se procesan exclusivamente en memoria RAM durante tu sesión y nunca se almacenan en disco ni en la nube.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Sidebar: ML Model Card + Upload Info
    with st.sidebar:
        st.markdown("### Motor de Inteligencia Artificial")
        if engine.is_ready and engine.metrics:
            ec = engine.metrics.get("expense_classifier", {})
            ad = engine.metrics.get("anomaly_detector", {})
            st.success("Modelos ML activos y listos")
            m1, m2 = st.columns(2)
            m1.metric("Accuracy ML", f"{ec.get('accuracy', 0)*100:.1f}%")
            m2.metric("Macro F1", f"{ec.get('macro_f1', 0)*100:.1f}%")
            st.caption(
                f"Entrenado con **{ec.get('train_samples_total', 0):,}** ejemplos del catálogo oficial SAT `c_ClaveProdServ` "
                f"({ec.get('num_classes', 14)} cuentas contables) + detector de anomalías **Isolation Forest** "
                f"(F1 anomalías: **{ad.get('f1', 0)*100:.1f}%**)."
            )
        else:
            st.warning("Modelos ML no encontrados en `models/`. Ejecuta el notebook de entrenamiento.")

        st.divider()
        st.markdown("### ¿Cómo funciona?")
        st.markdown(
            """
            1. **Sube uno o varios `.zip`** (Descarga Masiva del SAT) o archivos `.xml` sueltos.
            2. Si subes XMLs de **1 contribuyente**, se genera **1 Excel limpio** (*Papel de Trabajo*) con fórmulas vivas (`SUMIFS`, `COUNTIFS`, `SUM`).
            3. Si mezclas XMLs de **varios clientes** (Personas Físicas y Morales), el motor los **separa automáticamente** y genera **1 Excel por cliente** + un Índice General en `.zip`.
            4. El motor ML sugiere la **Cuenta Contable** y marca alertas fiscales (*Efectivo > $2,000*, *PPD sin REP*, *Cruce de ejercicio*, *Duplicados* y *Atípicos ML*).
            """
        )
        st.divider()
        st.caption("Desarrollado por Juan Pablo Larios · Ciencia de Datos Aplicada a Finanzas y Contabilidad MX")

    # Upload + 1-Click Demo Section
    col_up, col_demo = st.columns([3, 1.35])
    with col_up:
        uploaded = st.file_uploader(
            "Arrastra aquí tu Descarga Masiva del SAT (.zip) o archivos .xml (uno o múltiples clientes)",
            type=["zip", "xml"],
            accept_multiple_files=True,
        )
    with col_demo:
        st.markdown("<div style='height: 1.7rem;'></div>", unsafe_allow_html=True)
        run_demo = st.button(
            "🧪 Probar Demo Multi-Cliente (3 Contribuyentes)",
            use_container_width=True,
            help="Carga un ZIP sintético realista (sin datos personales) con 2 Personas Físicas + 1 Persona Moral, Nómina 1.2, REP 2.0 y alertas fiscales.",
        )

    if run_demo:
        st.session_state["use_demo"] = True
    if uploaded:
        st.session_state["use_demo"] = False

    sources: List[Tuple[str, bytes]] = []
    source_label = ""

    if uploaded:
        raw_uploads = [(f.name, f.getvalue()) for f in uploaded]
        sources = iter_xml_from_uploads(raw_uploads)
        source_label = f"{len(uploaded)} archivo(s) subido(s)"
    elif st.session_state.get("use_demo") and DEMO_ZIP_PATH.exists():
        sources = iter_xml_sources(DEMO_ZIP_PATH)
        source_label = "Demo Multi-Cliente SAT (2 Personas Físicas + 1 Persona Moral)"

    if not sources:
        st.info("👆 Sube tu archivo `.zip` / `.xml` del SAT o haz clic en **Probar Demo Multi-Cliente** para ver el flujo autónomo en acción.")
        return

    with st.spinner("Procesando CFDIs, detectando contribuyentes y ejecutando auditoría ML..."):
        result = run_autonomous_pipeline(sources, engine)

    bundles = result["bundles"]
    if not bundles:
        st.error("No se encontraron comprobantes CFDI válidos en los archivos cargados.")
        if result["errors"]:
            with st.expander("Ver errores de lectura"):
                st.write(result["errors"])
        return

    # Execution summary bar
    st.success(
        f"Listo en **{result['elapsed_ms']:.0f} ms** ({source_label}) · "
        f"**{result['unique_valid']}** CFDIs únicos procesados · "
        f"**{len(bundles)}** contribuyente(s) detectado(s) automáticamente"
        + (f" · {result['duplicates']} duplicado(s) omitido(s)" if result["duplicates"] else "")
    )

    # SINGLE TAXPAYER MODE
    if len(bundles) == 1:
        b0 = bundles[0]
        render_taxpayer_detail(b0, result["single_fname"], result["single_xlsx"])
        return

    # MULTI-TAXPAYER FIRM MODE
    st.markdown("### Modo Despacho Multi-Contribuyente Detectado Automáticamente")
    col_info, col_zip = st.columns([2.6, 1.4])
    with col_info:
        st.markdown(
            f"Se identificaron **{len(bundles)} entidades fiscales distintas** dentro del mismo lote. "
            "Se generó un **Papel de Trabajo en Excel independiente por cada contribuyente** + un **Índice General del Despacho**."
        )
    with col_zip:
        st.download_button(
            label=f"📦 Descargar ZIP Completo ({len(bundles)} Excels + Índice)",
            data=result["multi_zip"],
            file_name=f"Papeles_de_Trabajo_SAT_{len(bundles)}_Clientes.zip",
            mime="application/zip",
            use_container_width=True,
        )

    firm_rows = []
    for b in bundles:
        recs = b["records"]
        firm_rows.append({
            "RFC": b["rfc"],
            "Contribuyente": b["nombre"],
            "Tipo Persona": b["tipo_persona"],
            "Ejercicios": ", ".join(str(y) for y in b.get("ejercicios", [])),
            "CFDIs": b["total_cfdis"],
            "Nómina (Neto)": sum(r["total_mxn"] for r in recs if r["tipo"] == "N"),
            "Emitidos": sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Emitido"),
            "Recibidos": sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Recibido"),
            "Alertas Fiscales": len(b.get("alerts", [])),
        })
    st.dataframe(pd.DataFrame(firm_rows), use_container_width=True, hide_index=True)

    st.divider()
    options = {f"{b['rfc']} — {b['nombre']} ({b['tipo_persona']} · {b['total_cfdis']} CFDIs)": b for b in bundles}
    selected_label = st.selectbox("Inspeccionar contribuyente individual:", list(options.keys()))
    sel_bundle = options[selected_label]
    sel_fname, sel_bytes = result["per_client_map"][sel_bundle["rfc"]]
    render_taxpayer_detail(sel_bundle, sel_fname, sel_bytes)


if __name__ == "__main__":
    main()
