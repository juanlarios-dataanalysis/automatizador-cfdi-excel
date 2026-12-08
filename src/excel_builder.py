"""
Accountant-Grade SAT CFDI Excel Generator ("Papel de Trabajo Contable").

Builds clean, sober, print-ready .xlsx workbooks with live Excel formulas
(`COUNTIFS`, `SUMIFS`, `SUM`), Mexican dates (`dd/mm/yyyy`), accounting
number formatting (`$#,##0.00;($#,##0.00);"-"`), and zero unnecessary clutter.

Supports both:
  - Single taxpayer -> 1 clean `.xlsx` workbook
  - Multiple taxpayers -> 1 `.zip` archive containing 1 clean `.xlsx` per
    taxpayer + `00_Indice_General_Despacho.xlsx`.
"""

from __future__ import annotations

import io
import math
import re
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .sat_catalogs import EFECTO_SAT

# ==============================================================================
# CLASSIC ACCOUNTING PALETTE & TYPOGRAPHY
# ==============================================================================
HDR_FILL = PatternFill("solid", fgColor="1F3864")       # Sober accounting navy
ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")     # Subtle alternating row
TOT_FILL = PatternFill("solid", fgColor="EDF2F8")       # Totals row fill
NOTE_FILL = PatternFill("solid", fgColor="FFFBEB")      # Warm reconciliation note
ALERT_HIGH = PatternFill("solid", fgColor="FEE2E2")     # High fiscal risk
ALERT_MED = PatternFill("solid", fgColor="FEF3C7")      # Review needed

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F3864")
FONT_SUB = Font(name="Calibri", size=10, color="4B5563")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="1F3864")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_DATA = Font(name="Calibri", size=10, color="111827")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="111827")
FONT_NOTE = Font(name="Calibri", size=9.5, italic=True, color="78350F")
FONT_HIGH = Font(name="Calibri", size=10, bold=True, color="991B1B")
FONT_MED = Font(name="Calibri", size=10, bold=True, color="92400E")

BORDER_CELL = Border(
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
    top=Side(style="thin", color="D9E1F2"),
    bottom=Side(style="thin", color="D9E1F2"),
)
BORDER_TOTAL = Border(
    top=Side(style="thin", color="1F3864"),
    bottom=Side(style="double", color="1F3864"),
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
)

FMT_ACCT = '$#,##0.00;($#,##0.00);"-"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_PCT = "0%"
FMT_DATE = "dd/mm/yyyy"


def _configure_print_landscape(ws) -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _apply_widths(ws, widths: Dict[int, int]) -> None:
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def _style_header_row(ws, row_idx: int, headers: List[str], height: int = 28) -> None:
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=row_idx, column=ci, value=h)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_CELL
    ws.row_dimensions[row_idx].height = height


def safe_filename_slug(text: str, max_len: int = 36) -> str:
    clean = re.sub(r"[^A-Za-z0-9]+", "_", str(text or "").strip()).strip("_")
    return clean[:max_len] or "Contribuyente"


def _write_factura_sheet(
    wb: Workbook,
    sheet_name: str,
    recs: List[Dict[str, Any]],
    counterparty_label: str,
    is_emitido: bool,
) -> int:
    ws = wb.create_sheet(sheet_name)
    headers = [
        "Ejercicio", "Fecha de Emisión", "Efecto", f"RFC {counterparty_label}", counterparty_label,
        "Folio Fiscal (UUID)", "Uso de CFDI", "Método", "Forma de Pago", "Concepto",
        "Subtotal", "Descuento", "Imp. Trasladados", "Imp. Retenidos", "Total",
        "Cuenta Contable (ML)", "Confianza", "Observación Fiscal",
    ]
    _style_header_row(ws, 1, headers, height=28)

    for idx, r in enumerate(recs, start=2):
        ej = r["fecha_emision"].year if r["fecha_emision"] else ""
        cp_rfc = r["receptor_rfc"] if is_emitido else r["emisor_rfc"]
        cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emitido else r.get("emisor_canon", r["emisor_nombre"])
        vals = [
            ej,
            r["fecha_emision"],
            EFECTO_SAT.get(r["tipo"], r["tipo"]),
            cp_rfc,
            cp_nom,
            r["uuid"],
            r["uso_cfdi"],
            r["metodo_pago"],
            r["forma_pago"],
            r["conceptos"],
            r["subtotal"],
            r["descuento"],
            r["imp_trasladados"],
            r["imp_retenidos"],
            f"=K{idx}-L{idx}+M{idx}-N{idx}",
            r.get("cuenta_contable", ""),
            r.get("confianza_ml", 0.0),
            r.get("observacion_fiscal", ""),
        ]
        zebra = (idx % 2 == 1)
        wrap_lines = max(
            1,
            math.ceil(len(str(r["uso_cfdi"])) / 34),
            math.ceil(len(str(r["conceptos"])) / 40),
            math.ceil(len(str(r.get("observacion_fiscal", ""))) / 36),
        )
        ws.row_dimensions[idx].height = max(21, min(68, wrap_lines * 15 + 6))

        for ci, val in enumerate(vals, start=1):
            cell = ws.cell(row=idx, column=ci, value=val)
            cell.font = FONT_BOLD if ci == 15 else FONT_DATA
            cell.border = BORDER_CELL
            if zebra:
                cell.fill = ZEBRA_FILL
            if ci in (1, 3, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 2:
                cell.number_format = FMT_DATE
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif 11 <= ci <= 15:
                cell.number_format = FMT_ACCT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif ci == 17:
                cell.number_format = FMT_PCT
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 18:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if r.get("nivel_riesgo") == "Alto":
                    cell.fill = ALERT_HIGH
                    cell.font = FONT_HIGH
                elif r.get("nivel_riesgo") == "Revisar":
                    cell.fill = ALERT_MED
                    cell.font = FONT_MED
            elif ci in (7, 10, 16):
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    last_r = 1 + len(recs)
    tot_r = last_r + 1
    ws.cell(row=tot_r, column=1, value="Total")
    for ci in range(1, 19):
        c = ws.cell(row=tot_r, column=ci)
        c.fill = TOT_FILL
        c.border = BORDER_TOTAL
        c.font = FONT_BOLD
        if ci == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif 11 <= ci <= 15:
            col_l = get_column_letter(ci)
            c.value = f"=SUM({col_l}2:{col_l}{last_r})"
            c.number_format = FMT_ACCT
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[tot_r].height = 23
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:R{last_r}"
    _apply_widths(
        ws,
        {
            1: 11, 2: 15, 3: 11, 4: 16, 5: 28, 6: 38, 7: 34, 8: 10, 9: 24, 10: 40,
            11: 15, 12: 14, 13: 16, 14: 15, 15: 15, 16: 30, 17: 11, 18: 36,
        },
    )
    _configure_print_landscape(ws)
    return last_r


def build_taxpayer_workbook(
    bundle: Dict[str, Any],
    output: Optional[Union[Path, str]] = None,
) -> bytes:
    """
    Build a complete, accountant-grade Papel de Trabajo Contable workbook for a single
    taxpayer bundle. Optionally saves to `output` and always returns `.xlsx` bytes.
    """
    records = bundle["records"]
    nomina_recs = sorted(
        [r for r in records if r["tipo"] == "N"],
        key=lambda r: (r["fecha_pago"] or r["fecha_emision"] or date(1900, 1, 1), r["uuid"]),
    )
    fac_recibidas = sorted(
        [r for r in records if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Recibido"],
        key=lambda r: (r["fecha_emision"] or date(1900, 1, 1), r["uuid"]),
    )
    fac_emitidas = sorted(
        [r for r in records if r["tipo"] in ("I", "E", "T") and r["rol_contribuyente"] == "Emitido"],
        key=lambda r: (r["fecha_emision"] or date(1900, 1, 1), r["uuid"]),
    )
    pagos_recs = sorted(
        [r for r in records if r["tipo"] == "P"],
        key=lambda r: (r["fecha_emision"] or date(1900, 1, 1), r["uuid"]),
    )
    alerts = bundle.get("alerts", [])

    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True
    ws_res = wb.active
    ws_res.title = "Resumen"
    ws_res.views.sheetView[0].showGridLines = True

    # ==========================================================================
    # SHEET: Nómina + Desglose Nómina (only if payroll exists)
    # ==========================================================================
    nom_last = 1
    if nomina_recs:
        ws_nom = wb.create_sheet("Nómina")
        nom_headers = [
            "Ejercicio", "Fecha de Pago", "Fecha de Emisión", "Periodo", "Días",
            "Rol", "RFC Contraparte", "Contraparte (Patrón / Empleado)", "Régimen",
            "Tipo Nómina", "Folio Fiscal (UUID)", "Percepciones Gravadas",
            "Percepciones Exentas", "Total Percepciones", "Otros Pagos",
            "ISR Retenido", "IMSS / Seg. Social", "Otras Deducciones",
            "Total Deducciones", "Neto Pagado",
        ]
        _style_header_row(ws_nom, 1, nom_headers, height=28)

        for idx, r in enumerate(nomina_recs, start=2):
            fp = r["fecha_pago"] or r["fecha_emision"]
            ej = fp.year if fp else ""
            is_emi = r["rol_contribuyente"] == "Emitido"
            cp_rfc = r["receptor_rfc"] if is_emi else r["emisor_rfc"]
            cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"])

            row_vals = [
                ej,
                r["fecha_pago"],
                r["fecha_emision"],
                r["periodo"],
                r["dias"],
                r["rol_contribuyente"],
                cp_rfc,
                cp_nom,
                r["regimen_nomina"],
                r["tipo_nomina"],
                r["uuid"],
                r["perc_grav"],
                r["perc_exen"],
                f"=L{idx}+M{idx}",          # Total Percepciones
                r["otros_pagos"],
                r["ded_isr"],
                r["ded_imss"],
                r["ded_otras"],
                f"=P{idx}+Q{idx}+R{idx}",   # Total Deducciones
                f"=N{idx}+O{idx}-S{idx}",   # Neto Pagado
            ]
            zebra = (idx % 2 == 1)
            ws_nom.row_dimensions[idx].height = 20
            for ci, val in enumerate(row_vals, start=1):
                cell = ws_nom.cell(row=idx, column=ci, value=val)
                cell.font = FONT_BOLD if ci == 20 else FONT_DATA
                cell.border = BORDER_CELL
                if zebra:
                    cell.fill = ZEBRA_FILL
                if ci in (1, 5, 6):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if ci == 5:
                        cell.number_format = FMT_INT
                elif ci in (2, 3):
                    cell.number_format = FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci >= 12:
                    cell.number_format = FMT_ACCT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        nom_last = 1 + len(nomina_recs)
        tot_r = nom_last + 1
        ws_nom.cell(row=tot_r, column=1, value="Total")
        for ci in range(1, 21):
            c = ws_nom.cell(row=tot_r, column=ci)
            c.fill = TOT_FILL
            c.border = BORDER_TOTAL
            c.font = FONT_BOLD
            if ci == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif ci == 5:
                c.value = f"=SUM(E2:E{nom_last})"
                c.number_format = FMT_INT
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci >= 12:
                col_l = get_column_letter(ci)
                c.value = f"=SUM({col_l}2:{col_l}{nom_last})"
                c.number_format = FMT_ACCT
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_nom.row_dimensions[tot_r].height = 22
        ws_nom.freeze_panes = "A2"
        ws_nom.auto_filter.ref = f"A1:T{nom_last}"
        _apply_widths(
            ws_nom,
            {
                1: 11, 2: 14, 3: 15, 4: 24, 5: 8, 6: 11, 7: 16, 8: 34, 9: 25, 10: 13, 11: 38,
                12: 16, 13: 16, 14: 16, 15: 14, 16: 15, 17: 16, 18: 16, 19: 16, 20: 16,
            },
        )
        _configure_print_landscape(ws_nom)

        # Desglose Nómina (Pivot-ready — no bottom total row)
        ws_desg = wb.create_sheet("Desglose Nómina")
        desg_headers = [
            "Ejercicio", "Fecha de Pago", "Rol", "Contraparte", "Folio Fiscal (UUID)",
            "Sección", "Clave SAT", "Concepto", "Gravado", "Exento", "Importe",
        ]
        _style_header_row(ws_desg, 1, desg_headers, height=26)

        r_cur = 2
        for r in nomina_recs:
            fp = r["fecha_pago"] or r["fecha_emision"]
            ej = fp.year if fp else ""
            cp_nom = (
                r.get("receptor_canon", r["receptor_nombre"])
                if r["rol_contribuyente"] == "Emitido"
                else r.get("emisor_canon", r["emisor_nombre"])
            )
            for item in r["desglose"]:
                vals = [
                    ej, r["fecha_pago"], r["rol_contribuyente"], cp_nom, r["uuid"],
                    item["Sección"], item["Clave SAT"], item["Concepto"],
                    item["Gravado"], item["Exento"], item["Importe"],
                ]
                zebra = (r_cur % 2 == 1)
                ws_desg.row_dimensions[r_cur].height = 19
                for ci, val in enumerate(vals, start=1):
                    cell = ws_desg.cell(row=r_cur, column=ci, value=val)
                    cell.font = FONT_DATA
                    cell.border = BORDER_CELL
                    if zebra:
                        cell.fill = ZEBRA_FILL
                    if ci in (1, 3, 7):
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ci == 2:
                        cell.number_format = FMT_DATE
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ci >= 9:
                        cell.number_format = FMT_ACCT
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                r_cur += 1

        desg_last = r_cur - 1
        ws_desg.freeze_panes = "A2"
        if desg_last >= 2:
            ws_desg.auto_filter.ref = f"A1:K{desg_last}"
        _apply_widths(
            ws_desg,
            {1: 11, 2: 14, 3: 11, 4: 34, 5: 38, 6: 13, 7: 11, 8: 36, 9: 15, 10: 15, 11: 15},
        )
        _configure_print_landscape(ws_desg)

    # ==========================================================================
    # SHEETS: Facturas Recibidas & Facturas Emitidas
    # ==========================================================================
    rec_sheet_name = "Facturas Recibidas" if fac_emitidas else "Facturas"
    fac_rec_last = 1
    if fac_recibidas:
        fac_rec_last = _write_factura_sheet(wb, rec_sheet_name, fac_recibidas, "Emisor", is_emitido=False)

    fac_emi_last = 1
    if fac_emitidas:
        fac_emi_last = _write_factura_sheet(wb, "Facturas Emitidas", fac_emitidas, "Receptor", is_emitido=True)

    # ==========================================================================
    # SHEET: Complementos de Pago (REP) — only if Tipo=P exists
    # ==========================================================================
    if pagos_recs:
        ws_rep = wb.create_sheet("Complementos de Pago")
        rep_headers = [
            "Ejercicio", "Fecha de Pago", "Rol", "RFC Contraparte", "Contraparte",
            "UUID Complemento (REP)", "UUID Factura Relacionada", "Parcialidad",
            "Forma de Pago", "Moneda", "Saldo Anterior", "Importe Pagado", "Saldo Insoluto",
        ]
        _style_header_row(ws_rep, 1, rep_headers, height=28)

        r_cur = 2
        for r in pagos_recs:
            is_emi = r["rol_contribuyente"] == "Emitido"
            cp_rfc = r["receptor_rfc"] if is_emi else r["emisor_rfc"]
            cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"])
            for p in r.get("pagos_rep", []):
                fp = p.get("fecha_pago") or r["fecha_emision"]
                ej = fp.year if fp else ""
                vals = [
                    ej, fp, r["rol_contribuyente"], cp_rfc, cp_nom, r["uuid"],
                    p.get("id_documento", ""), p.get("parcialidad", 1), p.get("forma_pago", ""),
                    p.get("moneda", "MXN"), p.get("saldo_anterior", 0.0),
                    p.get("imp_pagado", 0.0), p.get("saldo_insoluto", 0.0),
                ]
                zebra = (r_cur % 2 == 1)
                ws_rep.row_dimensions[r_cur].height = 20
                for ci, val in enumerate(vals, start=1):
                    cell = ws_rep.cell(row=r_cur, column=ci, value=val)
                    cell.font = FONT_BOLD if ci == 12 else FONT_DATA
                    cell.border = BORDER_CELL
                    if zebra:
                        cell.fill = ZEBRA_FILL
                    if ci in (1, 3, 8, 10):
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                        if ci == 8:
                            cell.number_format = FMT_INT
                    elif ci == 2:
                        cell.number_format = FMT_DATE
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ci >= 11:
                        cell.number_format = FMT_ACCT
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                r_cur += 1

        rep_last = r_cur - 1
        if rep_last >= 2:
            tot_r = rep_last + 1
            ws_rep.cell(row=tot_r, column=1, value="Total")
            for ci in range(1, 14):
                c = ws_rep.cell(row=tot_r, column=ci)
                c.fill = TOT_FILL
                c.border = BORDER_TOTAL
                c.font = FONT_BOLD
                if ci >= 11:
                    col_l = get_column_letter(ci)
                    c.value = f"=SUM({col_l}2:{col_l}{rep_last})"
                    c.number_format = FMT_ACCT
                    c.alignment = Alignment(horizontal="right", vertical="center")
            ws_rep.row_dimensions[tot_r].height = 22
            ws_rep.auto_filter.ref = f"A1:M{rep_last}"
        ws_rep.freeze_panes = "A2"
        _apply_widths(
            ws_rep,
            {1: 11, 2: 14, 3: 11, 4: 16, 5: 30, 6: 38, 7: 38, 8: 11, 9: 24, 10: 10, 11: 15, 12: 15, 13: 15},
        )
        _configure_print_landscape(ws_rep)

    # ==========================================================================
    # SHEET: Alertas Fiscales (only created when real alerts exist!)
    # ==========================================================================
    if alerts:
        ws_al = wb.create_sheet("Alertas Fiscales")
        al_headers = ["Severidad", "Rol", "Efecto", "Fecha", "Contraparte", "Folio Fiscal (UUID)", "Total (MXN)", "Observación Fiscal / ML"]
        _style_header_row(ws_al, 1, al_headers, height=26)

        sev_order = {"Alto": 0, "Revisar": 1}
        sorted_alerts = sorted(alerts, key=lambda x: (sev_order.get(x["Severidad"], 9), x["Fecha"] or date(1900, 1, 1)))
        for idx, al in enumerate(sorted_alerts, start=2):
            vals = [al["Severidad"], al["Rol"], al["Efecto"], al["Fecha"], al["Contraparte"], al["UUID"], al["Total"], al["Observación"]]
            ws_al.row_dimensions[idx].height = 22
            for ci, val in enumerate(vals, start=1):
                cell = ws_al.cell(row=idx, column=ci, value=val)
                cell.font = FONT_DATA
                cell.border = BORDER_CELL
                if ci == 1:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if val == "Alto":
                        cell.fill = ALERT_HIGH
                        cell.font = FONT_HIGH
                    else:
                        cell.fill = ALERT_MED
                        cell.font = FONT_MED
                elif ci in (2, 3):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 4:
                    cell.number_format = FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 7:
                    cell.number_format = FMT_ACCT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(ci == 8))
        ws_al.freeze_panes = "A2"
        ws_al.auto_filter.ref = f"A1:H{1 + len(sorted_alerts)}"
        _apply_widths(ws_al, {1: 12, 2: 11, 3: 11, 4: 14, 5: 32, 6: 38, 7: 16, 8: 56})
        _configure_print_landscape(ws_al)

    # ==========================================================================
    # SHEET 1: Resumen (100% Live SUMIFS / COUNTIFS / SUM Formulas)
    # ==========================================================================
    ws_res["A1"] = "Papel de Trabajo — CFDI"
    ws_res["A1"].font = FONT_TITLE
    ws_res.row_dimensions[1].height = 24

    sub_parts = [f"Contribuyente: {bundle['nombre']} (RFC: {bundle['rfc']})", bundle["tipo_persona"]]
    if bundle.get("regimen_fiscal"):
        sub_parts.append(f"Régimen: {bundle['regimen_fiscal']}")
    ws_res["A2"] = "  |  ".join(sub_parts)
    ws_res["A2"].font = FONT_SUB
    ws_res.row_dimensions[2].height = 18

    curr_r = 4
    sec_num = 1

    # Section: Resumen de Nómina
    if nomina_recs:
        ws_res.cell(row=curr_r, column=1, value=f"{sec_num}. Resumen de Nómina (por Ejercicio de Fecha de Pago y Contraparte)").font = FONT_SEC
        sec_num += 1
        curr_r += 1
        sum_nom_hdrs = [
            "Ejercicio", "RFC Contraparte", "Contraparte", "Recibos",
            "Percepciones Gravadas", "Percepciones Exentas", "Otros Pagos",
            "ISR Retenido", "IMSS / Seg. Social", "Otras Deducciones", "Neto Pagado",
        ]
        _style_header_row(ws_res, curr_r, sum_nom_hdrs, height=28)
        t_start = curr_r + 1

        combos = sorted({
            (
                (r["fecha_pago"] or r["fecha_emision"]).year,
                r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"],
                r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
            )
            for r in nomina_recs
        })
        for idx, (ej, rfc, nom) in enumerate(combos):
            rr = t_start + idx
            ws_res.row_dimensions[rr].height = 21
            crit = f"'Nómina'!$A$2:$A${nom_last},A{rr},'Nómina'!$G$2:$G${nom_last},B{rr}"
            ws_res.cell(row=rr, column=1, value=ej)
            ws_res.cell(row=rr, column=2, value=rfc)
            ws_res.cell(row=rr, column=3, value=nom)
            ws_res.cell(row=rr, column=4, value=f"=COUNTIFS({crit})").number_format = FMT_INT
            ws_res.cell(row=rr, column=5, value=f"=SUMIFS('Nómina'!$L$2:$L${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=6, value=f"=SUMIFS('Nómina'!$M$2:$M${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=7, value=f"=SUMIFS('Nómina'!$O$2:$O${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=8, value=f"=SUMIFS('Nómina'!$P$2:$P${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=9, value=f"=SUMIFS('Nómina'!$Q$2:$Q${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=10, value=f"=SUMIFS('Nómina'!$R$2:$R${nom_last},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=11, value=f"=SUMIFS('Nómina'!$T$2:$T${nom_last},{crit})").number_format = FMT_ACCT
            for ci in range(1, 12):
                cell = ws_res.cell(row=rr, column=ci)
                cell.font = FONT_BOLD if ci == 11 else FONT_DATA
                cell.border = BORDER_CELL
                if idx % 2 == 1:
                    cell.fill = ZEBRA_FILL
                if ci in (1, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci >= 5:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        t_end = t_start + len(combos) - 1
        t_tot = t_end + 1
        ws_res.cell(row=t_tot, column=1, value="Total Nómina")
        for ci in range(1, 12):
            c = ws_res.cell(row=t_tot, column=ci)
            c.font = FONT_BOLD
            c.fill = TOT_FILL
            c.border = BORDER_TOTAL
            if ci == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif ci == 4:
                c.value = f"=SUM(D{t_start}:D{t_end})"
                c.number_format = FMT_INT
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci >= 5:
                col_l = get_column_letter(ci)
                c.value = f"=SUM({col_l}{t_start}:{col_l}{t_end})"
                c.number_format = FMT_ACCT
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_res.row_dimensions[t_tot].height = 23
        curr_r = t_tot + 3

    # Helper to render Summary Tables for Facturas Emitidas / Recibidas (exact A:K width!)
    def add_factura_summary_block(title: str, recs: List[Dict[str, Any]], sheet_ref: str, last_row: int, is_emi: bool, total_label: str) -> None:
        nonlocal curr_r, sec_num
        ws_res.cell(row=curr_r, column=1, value=f"{sec_num}. {title}").font = FONT_SEC
        sec_num += 1
        curr_r += 1
        cp_lbl = "Receptor" if is_emi else "Emisor"
        hdrs = [
            "Ejercicio", f"RFC {cp_lbl}", cp_lbl, "CFDI", "Cuenta Contable (ML)",
            "Uso de CFDI", "Subtotal", "Descuento", "Imp. Trasladados", "Imp. Retenidos", "Total",
        ]
        _style_header_row(ws_res, curr_r, hdrs, height=28)
        t_start = curr_r + 1
        qsheet = f"'{sheet_ref}'"

        f_combos = sorted({
            (
                r["fecha_emision"].year if r["fecha_emision"] else "",
                r["receptor_rfc"] if is_emi else r["emisor_rfc"],
                r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"]),
                r.get("cuenta_contable", ""),
                r["uso_cfdi"],
            )
            for r in recs
        })
        for idx, (ej, rfc, nom, cta, uso) in enumerate(f_combos):
            rr = t_start + idx
            crit = (
                f"{qsheet}!$A$2:$A${last_row},A{rr},"
                f"{qsheet}!$D$2:$D${last_row},B{rr},"
                f"{qsheet}!$P$2:$P${last_row},E{rr},"
                f"{qsheet}!$G$2:$G${last_row},F{rr}"
            )
            ws_res.cell(row=rr, column=1, value=ej)
            ws_res.cell(row=rr, column=2, value=rfc)
            ws_res.cell(row=rr, column=3, value=nom)
            ws_res.cell(row=rr, column=4, value=f"=COUNTIFS({crit})").number_format = FMT_INT
            ws_res.cell(row=rr, column=5, value=cta)
            ws_res.cell(row=rr, column=6, value=uso)
            ws_res.cell(row=rr, column=7, value=f"=SUMIFS({qsheet}!$K$2:$K${last_row},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=8, value=f"=SUMIFS({qsheet}!$L$2:$L${last_row},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=9, value=f"=SUMIFS({qsheet}!$M$2:$M${last_row},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=10, value=f"=SUMIFS({qsheet}!$N$2:$N${last_row},{crit})").number_format = FMT_ACCT
            ws_res.cell(row=rr, column=11, value=f"=SUMIFS({qsheet}!$O$2:$O${last_row},{crit})").number_format = FMT_ACCT

            w_lines = max(1, math.ceil(len(str(cta)) / 24), math.ceil(len(str(uso)) / 24))
            ws_res.row_dimensions[rr].height = max(21, w_lines * 15 + 8)
            for ci in range(1, 12):
                cell = ws_res.cell(row=rr, column=ci)
                cell.font = FONT_BOLD if ci == 11 else FONT_DATA
                cell.border = BORDER_CELL
                if idx % 2 == 1:
                    cell.fill = ZEBRA_FILL
                if ci in (1, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci in (5, 6):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif ci >= 7:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        t_end = t_start + len(f_combos) - 1
        t_tot = t_end + 1
        ws_res.cell(row=t_tot, column=1, value=total_label)
        for ci in range(1, 12):
            c = ws_res.cell(row=t_tot, column=ci)
            c.font = FONT_BOLD
            c.fill = TOT_FILL
            c.border = BORDER_TOTAL
            if ci == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif ci == 4:
                c.value = f"=SUM(D{t_start}:D{t_end})"
                c.number_format = FMT_INT
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci >= 7:
                col_l = get_column_letter(ci)
                c.value = f"=SUM({col_l}{t_start}:{col_l}{t_end})"
                c.number_format = FMT_ACCT
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_res.row_dimensions[t_tot].height = 23
        curr_r = t_tot + 3

    if fac_emitidas:
        add_factura_summary_block(
            "Resumen de Facturas Emitidas (Ingresos)",
            fac_emitidas,
            "Facturas Emitidas",
            fac_emi_last,
            is_emi=True,
            total_label="Total Emitidas",
        )
    if fac_recibidas:
        add_factura_summary_block(
            "Resumen de Facturas Recibidas (Gastos / Deducciones)",
            fac_recibidas,
            rec_sheet_name,
            fac_rec_last,
            is_emi=False,
            total_label="Total Recibidas",
        )

    # Notas de Conciliación & Resumen de Alertas
    ws_res.cell(row=curr_r, column=1, value="Notas de Conciliación").font = FONT_SEC
    curr_r += 1
    notes: List[str] = []
    if nomina_recs:
        notes.append("• Los recibos de nómina se clasifican por Ejercicio de Fecha de Pago (criterio oficial del Visor de Nómina del SAT).")
        cross_year = [
            r for r in nomina_recs
            if r["fecha_pago"] and r["fecha_emision"] and r["fecha_pago"].year != r["fecha_emision"].year
        ]
        if cross_year:
            by_em: Dict[str, List[str]] = {}
            for r in cross_year:
                key = f"{r.get('emisor_canon', r['emisor_nombre'])} ({r['fecha_pago'].year} timbrado en {r['fecha_emision'].year})"
                by_em.setdefault(key, []).append(r["fecha_pago"].strftime("%d/%m/%Y"))
            detail = "; ".join(f"{k}: {', '.join(v)}" for k, v in by_em.items())
            notes.append(f"• Atención — Recibos con Fecha de Pago en ejercicio distinto a Fecha de Emisión ({len(cross_year)}): {detail}.")

    if alerts:
        high_c = sum(1 for a in alerts if a["Severidad"] == "Alto")
        med_c = sum(1 for a in alerts if a["Severidad"] == "Revisar")
        notes.append(
            f"• Auditoría Fiscal / ML: Se detectaron {len(alerts)} observación(es) ({high_c} prioridad alta, {med_c} por revisar). Ver pestaña 'Alertas Fiscales' para detalle inmediato."
        )
    else:
        notes.append("• Validación Fiscal / ML: Sin alertas de deducibilidad, duplicados ni diferencias aritméticas en el lote.")

    for note in notes:
        ws_res.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=11)
        for ci in range(1, 12):
            mc = ws_res.cell(row=curr_r, column=ci)
            mc.fill = NOTE_FILL
            mc.border = BORDER_CELL
        nc = ws_res.cell(row=curr_r, column=1, value=note)
        nc.font = FONT_NOTE
        nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        n_lines = max(1, math.ceil(len(note) / 145))
        ws_res.row_dimensions[curr_r].height = n_lines * 18 + 10
        curr_r += 1

    _apply_widths(
        ws_res,
        {1: 15, 2: 16, 3: 34, 4: 10, 5: 26, 6: 26, 7: 16, 8: 16, 9: 16, 10: 16, 11: 16},
    )
    _configure_print_landscape(ws_res)

    buf = io.BytesIO()
    wb.save(buf)
    xlsx_bytes = buf.getvalue()
    if output is not None:
        Path(output).write_bytes(xlsx_bytes)
    return xlsx_bytes


def build_firm_index_workbook(bundles: List[Dict[str, Any]]) -> bytes:
    """Build a crisp master index Excel (`00_Indice_General_Despacho.xlsx`) for multi-client batches."""
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True
    ws = wb.active
    ws.title = "Índice de Clientes"

    ws["A1"] = "Índice General de Contribuyentes — Descarga Masiva SAT"
    ws["A1"].font = FONT_TITLE
    ws.row_dimensions[1].height = 24
    ws["A2"] = f"Total de contribuyentes detectados automáticamente: {len(bundles)}"
    ws["A2"].font = FONT_SUB
    ws.row_dimensions[2].height = 18

    headers = [
        "RFC", "Contribuyente", "Tipo Persona", "Ejercicios", "Total CFDIs",
        "Nómina (Neto)", "Emitidos (Total)", "Recibidos (Total)", "Alertas Fiscales", "Archivo Excel Generado",
    ]
    _style_header_row(ws, 4, headers, height=28)

    for idx, b in enumerate(bundles, start=5):
        recs = b["records"]
        nom_neto = round(sum(r["total_mxn"] for r in recs if r["tipo"] == "N"), 2)
        emi_tot = round(sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Emitido"), 2)
        rec_tot = round(sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Recibido"), 2)
        fname = f"Papel_de_Trabajo_{b['rfc']}_{safe_filename_slug(b['nombre'])}.xlsx"

        vals = [
            b["rfc"],
            b["nombre"],
            b["tipo_persona"],
            ", ".join(str(y) for y in b.get("ejercicios", [])),
            b["total_cfdis"],
            nom_neto,
            emi_tot,
            rec_tot,
            len(b.get("alerts", [])),
            fname,
        ]
        ws.row_dimensions[idx].height = 21
        zebra = (idx % 2 == 0)
        for ci, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=ci, value=val)
            c.font = FONT_DATA
            c.border = BORDER_CELL
            if zebra:
                c.fill = ZEBRA_FILL
            if ci in (3, 4, 5, 9):
                c.alignment = Alignment(horizontal="center", vertical="center")
                if ci in (5, 9):
                    c.number_format = FMT_INT
                if ci == 9 and val > 0:
                    c.fill = ALERT_MED
                    c.font = FONT_MED
            elif ci in (6, 7, 8):
                c.number_format = FMT_ACCT
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    last_r = 4 + len(bundles)
    tot_r = last_r + 1
    ws.cell(row=tot_r, column=1, value="Total Despacho")
    for ci in range(1, 11):
        c = ws.cell(row=tot_r, column=ci)
        c.fill = TOT_FILL
        c.border = BORDER_TOTAL
        c.font = FONT_BOLD
        if ci in (5, 9):
            col_l = get_column_letter(ci)
            c.value = f"=SUM({col_l}5:{col_l}{last_r})"
            c.number_format = FMT_INT
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif ci in (6, 7, 8):
            col_l = get_column_letter(ci)
            c.value = f"=SUM({col_l}5:{col_l}{last_r})"
            c.number_format = FMT_ACCT
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[tot_r].height = 23
    ws.freeze_panes = "A5"
    _apply_widths(ws, {1: 16, 2: 34, 3: 16, 4: 15, 5: 12, 6: 16, 7: 16, 8: 16, 9: 15, 10: 44})
    _configure_print_landscape(ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_multi_client_zip(bundles: List[Dict[str, Any]]) -> Tuple[bytes, List[Tuple[str, bytes]]]:
    """Generate 1 Excel per taxpayer + master index and package them into an in-memory .zip."""
    per_client_files: List[Tuple[str, bytes]] = []
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        index_bytes = build_firm_index_workbook(bundles)
        zf.writestr("00_Indice_General_Despacho.xlsx", index_bytes)
        for b in bundles:
            fname = f"Papel_de_Trabajo_{b['rfc']}_{safe_filename_slug(b['nombre'])}.xlsx"
            xbytes = build_taxpayer_workbook(b)
            per_client_files.append((fname, xbytes))
            zf.writestr(fname, xbytes)
    return zip_buf.getvalue(), per_client_files
