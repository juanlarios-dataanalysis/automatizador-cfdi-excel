"""
Automatizador CFDI — XML y ZIP a Excel

Aplicación web independiente para convertir archivos XML y descargas masivas
(.zip) del SAT (CFDI 3.3 y 4.0, Nómina 1.2 y Pagos 2.0) en papeles de trabajo
limpios en Excel, con separación automática por contribuyente.

Todos los archivos se procesan exclusivamente en memoria RAM.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

from src.cfdi_parser import (
    detect_and_split_taxpayers,
    iter_xml_from_uploads,
    parse_batch,
)
from src.excel_builder import (
    build_multi_client_zip,
    build_taxpayer_workbook,
    safe_filename_slug,
)
from src.ml_engine import MODELS_DIR, SATCFDIMLEngine

st.set_page_config(
    page_title="Automatizador CFDI | XML y ZIP a Excel",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Diseño limpio y adaptable tanto a modo claro como a modo oscuro
st.markdown(
    """
    <style>
      .app-header {
        background: linear-gradient(90deg, #1F3864 0%, #2B4C7E 100%);
        color: #FFFFFF;
        padding: 1.2rem 1.5rem;
        border-radius: 10px;
        margin-bottom: 0.9rem;
      }
      .app-header h1 {
        color: #FFFFFF;
        font-size: 1.65rem;
        margin: 0 0 0.25rem 0;
        font-weight: 700;
      }
      .app-header p {
        color: #DCE6F7;
        margin: 0;
        font-size: 0.95rem;
      }
      .privacy-notice {
        background-color: rgba(43, 76, 126, 0.10);
        border-left: 4px solid #2B4C7E;
        padding: 0.65rem 1rem;
        border-radius: 6px;
        font-size: 0.88rem;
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
      .app-footer {
        margin-top: 2.5rem;
        padding-top: 0.85rem;
        border-top: 1px solid rgba(128, 128, 128, 0.22);
        text-align: center;
        font-size: 0.85rem;
        opacity: 0.72;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_resource(show_spinner=False)
def load_engine() -> SATCFDIMLEngine:
    return SATCFDIMLEngine(MODELS_DIR)


def process_uploads(
    sources: List[Tuple[str, bytes]], engine: SATCFDIMLEngine
) -> Dict[str, Any]:
    records, errors, duplicates = parse_batch(sources)
    bundles = detect_and_split_taxpayers(records)
    bundles = [engine.enrich_taxpayer_bundle(b) for b in bundles]

    single_xlsx = b""
    single_fname = ""
    multi_zip = b""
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

    return {
        "bundles": bundles,
        "unique_valid": len(records),
        "duplicates": duplicates,
        "errors": errors,
        "single_xlsx": single_xlsx,
        "single_fname": single_fname,
        "multi_zip": multi_zip,
        "per_client_map": per_client_map,
    }


def fmt_mxn(val: float) -> str:
    return f"${val:,.2f}"


def render_taxpayer_view(bundle: Dict[str, Any], fname: str, xlsx_bytes: bytes) -> None:
    recs = bundle["records"]
    nom_recs = [r for r in recs if r["tipo"] == "N"]
    fac_rec = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Recibido"]
    fac_emi = [r for r in recs if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Emitido"]
    rep_recs = [r for r in recs if r["tipo"] == "P"]
    alerts = bundle.get("alerts", [])

    col_title, col_dl = st.columns([3, 1.35])
    with col_title:
        st.subheader(bundle["nombre"])
        meta = [f"**RFC:** `{bundle['rfc']}`", f"**Tipo:** {bundle['tipo_persona']}"]
        if bundle.get("regimen_fiscal"):
            meta.append(f"**Régimen:** {bundle['regimen_fiscal']}")
        if bundle.get("ejercicios"):
            meta.append(f"**Ejercicios:** {', '.join(str(y) for y in bundle['ejercicios'])}")
        st.caption("  |  ".join(meta))
    with col_dl:
        st.download_button(
            label="Descargar Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_{bundle['rfc']}",
        )

    nom_neto = sum(r["total_mxn"] for r in nom_recs)
    emi_tot = sum(r["total_mxn"] for r in fac_emi)
    rec_tot = sum(r["total_mxn"] for r in fac_rec)
    isr_nom = sum(r["ded_isr"] for r in nom_recs)

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Comprobantes", f"{bundle['total_cfdis']:,}")
    k2.metric("Nómina (Neto)", fmt_mxn(nom_neto) if nom_recs else "—")
    k3.metric("Facturas Emitidas", fmt_mxn(emi_tot) if fac_emi else "—")
    k4.metric("Facturas Recibidas", fmt_mxn(rec_tot) if fac_rec else "—")
    k5.metric(
        "Observaciones",
        len(alerts),
        delta="Revisar" if alerts else "Sin problemas",
        delta_color="inverse" if alerts else "normal",
    )

    tab_labels = ["Resumen"]
    if nom_recs:
        tab_labels.append(f"Nómina ({len(nom_recs)})")
    if fac_emi:
        tab_labels.append(f"Emitidas ({len(fac_emi)})")
    if fac_rec:
        tab_labels.append(f"Recibidas ({len(fac_rec)})")
    if rep_recs:
        tab_labels.append(f"Pagos REP ({len(rep_recs)})")
    if alerts:
        tab_labels.append(f"Observaciones ({len(alerts)})")

    tabs = st.tabs(tab_labels)
    t_idx = 0

    # Pestaña 1: Resumen gráfico y tabular
    with tabs[t_idx]:
        t_idx += 1
        c_left, c_right = st.columns(2)

        if fac_rec:
            df_cat = pd.DataFrame([
                {"Cuenta Contable": r["cuenta_contable"], "Total MXN": r["total_mxn"]}
                for r in fac_rec
            ])
            grp_cat = (
                df_cat.groupby("Cuenta Contable", as_index=False)["Total MXN"]
                .sum()
                .sort_values("Total MXN", ascending=True)
            )
            fig = px.bar(
                grp_cat,
                x="Total MXN",
                y="Cuenta Contable",
                orientation="h",
                title="Gastos por Cuenta Contable",
                color_discrete_sequence=["#2B4C7E"],
                text_auto=",.0f",
            )
            fig.update_layout(
                height=340,
                margin=dict(l=10, r=20, t=42, b=10),
                yaxis_title="",
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
            )
            c_left.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
        elif nom_recs:
            df_n_sum = pd.DataFrame([
                {
                    "Ejercicio": str((r["fecha_pago"] or r["fecha_emision"]).year),
                    "Gravado": r["perc_grav"],
                    "Exento": r["perc_exen"],
                    "ISR Retenido": r["ded_isr"],
                }
                for r in nom_recs
            ]).groupby("Ejercicio", as_index=False).sum()
            fig = px.bar(
                df_n_sum,
                x="Ejercicio",
                y=["Gravado", "Exento", "ISR Retenido"],
                barmode="group",
                title="Nómina por Ejercicio de Fecha de Pago",
                color_discrete_sequence=["#2B4C7E", "#5A8AC6", "#C0392B"],
            )
            fig.update_layout(
                height=340,
                margin=dict(l=10, r=20, t=42, b=10),
                yaxis_title="MXN",
                legend_title="",
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
            )
            c_left.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

        if fac_emi:
            df_emi_m = (
                pd.DataFrame([
                    {"Receptor": r.get("receptor_canon", r["receptor_nombre"]), "Total MXN": r["total_mxn"]}
                    for r in fac_emi
                ])
                .groupby("Receptor", as_index=False)["Total MXN"]
                .sum()
                .sort_values("Total MXN", ascending=True)
            )
            fig2 = px.bar(
                df_emi_m,
                x="Total MXN",
                y="Receptor",
                orientation="h",
                title="Ingresos Facturados por Cliente",
                color_discrete_sequence=["#2E6B4E"],
                text_auto=",.0f",
            )
            fig2.update_layout(
                height=340,
                margin=dict(l=10, r=20, t=42, b=10),
                yaxis_title="",
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
            )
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
            st.info(f"ISR retenido acumulado en nómina: **{fmt_mxn(isr_nom)}** en {len(nom_recs)} recibo(s).")

    # Nómina
    if nom_recs:
        with tabs[t_idx]:
            t_idx += 1
            df_nom = pd.DataFrame([
                {
                    "Ejercicio": (r["fecha_pago"] or r["fecha_emision"]).year,
                    "Fecha de Pago": r["fecha_pago"],
                    "Fecha de Emisión": r["fecha_emision"],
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

    # Emitidas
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
                    "Forma de Pago": r["forma_pago"],
                    "Concepto": r["conceptos"],
                    "Subtotal": r["subtotal"],
                    "IVA Tras.": r["imp_trasladados"],
                    "Retenciones": r["imp_retenidos"],
                    "Total": r["total"],
                    "Cuenta Contable": r.get("cuenta_contable", ""),
                    "Observación": r.get("observacion_fiscal", ""),
                }
                for r in fac_emi
            ])
            st.dataframe(df_e, use_container_width=True, hide_index=True)

    # Recibidas
    if fac_rec:
        with tabs[t_idx]:
            t_idx += 1
            df_r = pd.DataFrame([
                {
                    "Fecha": r["fecha_emision"],
                    "Efecto": r["efecto"],
                    "RFC Emisor": r["emisor_rfc"],
                    "Emisor": r.get("emisor_canon", r["emisor_nombre"]),
                    "Uso de CFDI": r["uso_cfdi"],
                    "Método": r["metodo_pago"],
                    "Forma de Pago": r["forma_pago"],
                    "Concepto": r["conceptos"],
                    "Subtotal": r["subtotal"],
                    "IVA Tras.": r["imp_trasladados"],
                    "Retenciones": r["imp_retenidos"],
                    "Total": r["total"],
                    "Cuenta Contable": r.get("cuenta_contable", ""),
                    "Observación": r.get("observacion_fiscal", ""),
                }
                for r in fac_rec
            ])
            st.dataframe(df_r, use_container_width=True, hide_index=True)

    # Pagos REP
    if rep_recs:
        with tabs[t_idx]:
            t_idx += 1
            rep_rows = []
            for r in rep_recs:
                for p in r.get("pagos_rep", []):
                    rep_rows.append({
                        "Fecha de Pago": p.get("fecha_pago") or r["fecha_emision"],
                        "Rol": r["rol_contribuyente"],
                        "Contraparte": r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
                        "UUID Factura Pagada": p.get("id_documento", ""),
                        "Parcialidad": p.get("parcialidad", 1),
                        "Forma de Pago": p.get("forma_pago", ""),
                        "Importe Pagado": p.get("imp_pagado", 0.0),
                        "Saldo Insoluto": p.get("saldo_insoluto", 0.0),
                    })
            st.dataframe(pd.DataFrame(rep_rows), use_container_width=True, hide_index=True)

    # Observaciones
    if alerts:
        with tabs[t_idx]:
            df_al = pd.DataFrame(alerts).rename(columns={"Severidad": "Prioridad"})
            st.dataframe(df_al, use_container_width=True, hide_index=True)


def main() -> None:
    engine = load_engine()

    # Encabezado principal limpio y en español
    st.markdown(
        """
        <div class="app-header">
          <h1>Automatizador CFDI · XML y ZIP a Excel</h1>
          <p>Convierte descargas masivas del SAT (CFDI 3.3 y 4.0, Nómina y Pagos) en papeles de trabajo listos para revisar.</p>
        </div>
        <div class="privacy-notice">
          🔒 <strong>Privacidad garantizada:</strong> tus archivos XML y ZIP se procesan únicamente en memoria durante esta sesión y nunca se guardan en ningún servidor.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Carga directa de archivos
    uploaded = st.file_uploader(
        "Arrastra aquí tu descarga masiva del SAT (.zip) o tus archivos .xml",
        type=["zip", "xml"],
        accept_multiple_files=True,
    )

    # Guía desplegable discreta (cerrada por defecto)
    with st.expander("¿Cómo funciona?", expanded=False):
        st.markdown(
            """
            1. **Sube uno o varios archivos `.zip` o `.xml`** descargados del portal del SAT.
            2. **Un solo contribuyente:** se genera un archivo **Excel limpio** (*Papel de Trabajo*) con fórmulas vivas (`SUMIFS`, `COUNTIFS`, `SUM`), clasificación contable y formato listo para imprimir.
            3. **Varios contribuyentes en el mismo lote:** se detectan y separan automáticamente (Personas Físicas y Morales) para entregarte **un Excel por cliente** más un índice general dentro de un solo `.zip`.
            4. **Revisión automática:** si algún archivo tiene error de lectura, diferencia aritmética, pago en efectivo mayor a $2,000 MXN, cruce de ejercicio en nómina, factura PPD sin complemento de pago o posible duplicado, se señala automáticamente en la pestaña de **Observaciones**.
            """
        )

    if uploaded:
        raw_uploads = [(f.name, f.getvalue()) for f in uploaded]
        sources = iter_xml_from_uploads(raw_uploads)

        if not sources:
            st.warning("No se encontraron archivos `.xml` dentro de los archivos seleccionados. Verifica que el `.zip` o archivo sea válido.")
        else:
            with st.spinner("Organizando comprobantes y generando el papel de trabajo..."):
                result = process_uploads(sources, engine)

            # Avisos claros si hubo archivos con error de lectura
            if result["errors"]:
                st.warning(
                    f"Se encontraron **{len(result['errors'])} archivo(s) con problemas de lectura** y se omitieron del reporte."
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

                if len(bundles) == 1:
                    b0 = bundles[0]
                    render_taxpayer_view(b0, result["single_fname"], result["single_xlsx"])
                else:
                    col_info, col_zip = st.columns([2.6, 1.4])
                    with col_info:
                        st.markdown(
                            f"### Se detectaron {len(bundles)} contribuyentes\n"
                            "Cada uno cuenta con su propio **Papel de Trabajo en Excel** independiente, además de un **Índice General**."
                        )
                    with col_zip:
                        st.markdown("<div style='height: 0.6rem;'></div>", unsafe_allow_html=True)
                        st.download_button(
                            label=f"Descargar todos en ZIP ({len(bundles)} Excels)",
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
                            "Comprobantes": b["total_cfdis"],
                            "Nómina (Neto)": sum(r["total_mxn"] for r in recs if r["tipo"] == "N"),
                            "Emitidas": sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Emitido"),
                            "Recibidas": sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Recibido"),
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
                    sel_fname, sel_bytes = result["per_client_map"][sel_bundle["rfc"]]
                    render_taxpayer_view(sel_bundle, sel_fname, sel_bytes)

    # Pie de página minimalista
    st.markdown('<div class="app-footer">Desarrollado por Juan Pablo Larios</div>', unsafe_allow_html=True)


if __name__ == "__main__":
    main()
