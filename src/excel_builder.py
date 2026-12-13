"""
Official SAT-Aligned Excel Generator ("Papel de Trabajo Contable v2.0").

Generates clean, sober, formula-driven `.xlsx` workbooks aligned with all 4
official Mexican SAT Visores:
  1. `Resumen` — Executive taxpayer summary (live SUMIFS / COUNTIFS / SUM).
  2. `Detalle Mensual Nómina` — 12-month horizontal matrix (`Total | Enero ... Diciembre`)
     mirroring SAT's official Visor de Nómina export (live formulas).
  3. `UUIDs Nómina` — Official SAT Visor `UUIDs` reconciliation table.
  4. `Nómina` & `Desglose Nómina` — UUID front-and-center + Pivot-ready detail.
  5. `Detalle Mensual Facturas` — 12-month matrix separating PUE vs. PPD, IVA 16%/8%/0%/Exento,
     IEPS, ISR/IVA Retenciones, Notas de Crédito, and REP cashflow.
  6. `Facturas Emitidas` / `Facturas Recibidas` — UUID front-and-center, full tax-rate
     breakdown (with optional compact mode hiding all-zero tax columns).
  7. `Deducciones Personales` — Art. 151 LISR (D01-D10) with bancarización status.
  8. `Complementos de Pago`, `Observaciones`, and `Conciliación Visor SAT` (when provided).
"""

from __future__ import annotations

import io
import math
import re
import zipfile
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .accounting_exporters import append_accounting_sheets
from .accounting_policies import AccountingConfig, AccountingLedgerBundle, generate_accounting_ledger
from .sat_catalogs import DEDUCCION_PERSONAL_USOS, EFECTO_SAT, MESES_ES
from .sat_visor_reconciler import VISOR_ROW_KEYS, compute_xml_nomina_monthly

# ==============================================================================
# DEFAULT USER EXPORT PREFERENCES
# ==============================================================================
DEFAULT_EXCEL_OPTIONS: Dict[str, Any] = {
    "incluir_detalle_mensual_sat": True,
    "incluir_hoja_uuids": True,
    "incluir_desglose_nomina": True,
    "incluir_cuenta_contable": True,
    "incluir_contabilidad_formal": True,
    "vista_compacta_impuestos": False,
    "decimales": 2,
    "formato_fecha": "dd/mm/yyyy",
}

# ==============================================================================
# SOBER EXECUTIVE ACCOUNTING PALETTE
# ==============================================================================
HDR_FILL = PatternFill("solid", fgColor="1F3864")       # Classic navy header
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")    # Soft slate sub-banner
SAT_ROW_FILL = PatternFill("solid", fgColor="E8EEF5")   # SAT Visor summary row highlight
ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")     # Subtle alternating row
TOT_FILL = PatternFill("solid", fgColor="EDF2F8")       # Totals row fill
NOTE_FILL = PatternFill("solid", fgColor="FFFBEB")      # Warm reconciliation note
OK_FILL = PatternFill("solid", fgColor="ECFDF5")        # Clean match / Procede
ALERT_HIGH = PatternFill("solid", fgColor="FEE2E2")     # High priority / No procede
ALERT_MED = PatternFill("solid", fgColor="FEF3C7")      # Review needed

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F3864")
FONT_SUB = Font(name="Calibri", size=10, color="4B5563")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="1F3864")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_SUBHDR = Font(name="Calibri", size=10, bold=True, color="1F3864")
FONT_DATA = Font(name="Calibri", size=10, color="111827")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="111827")
FONT_NOTE = Font(name="Calibri", size=9.5, italic=True, color="78350F")
FONT_OK = Font(name="Calibri", size=10, bold=True, color="065F46")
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

FMT_INT = '#,##0;(#,##0);"-"'


def _acct_fmt(decimales: int) -> str:
    return '$#,##0;($#,##0);"-"' if decimales == 0 else '$#,##0.00;($#,##0.00);"-"'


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


# ==============================================================================
# FACTURAS SHEET (UUID UP FRONT + FULL OR COMPACT SAT TAX-RATE BREAKDOWN)
# ==============================================================================
def _write_factura_sheet(
    wb: Workbook,
    sheet_name: str,
    recs: List[Dict[str, Any]],
    counterparty_label: str,
    is_emitido: bool,
    opts: Dict[str, Any],
) -> Tuple[int, Dict[str, str]]:
    """
    Write Facturas Emitidas or Recibidas sheet with UUID up front and live Total formula.
    Returns (last_data_row, col_letter_map) so summary & monthly sheets reference exact columns.
    """
    ws = wb.create_sheet(sheet_name)
    fmt_acct = _acct_fmt(int(opts["decimales"]))
    fmt_date = str(opts["formato_fecha"])
    compact = bool(opts["vista_compacta_impuestos"])
    incl_cta = bool(opts["incluir_cuenta_contable"])

    # Determine which optional tax-rate columns have non-zero values if compact mode is ON
    has_iva8 = any(abs(r.get("base_iva_8", 0.0)) > 0.005 or abs(r.get("iva_8", 0.0)) > 0.005 for r in recs)
    has_iva0 = any(abs(r.get("base_iva_0", 0.0)) > 0.005 for r in recs)
    has_exento = any(abs(r.get("base_exenta", 0.0)) > 0.005 for r in recs)
    has_ieps = any(abs(r.get("ieps_trasladado", 0.0)) > 0.005 for r in recs)
    has_ret_isr = any(abs(r.get("isr_retenido_fac", 0.0)) > 0.005 for r in recs)
    has_ret_iva = any(abs(r.get("iva_retenido_fac", 0.0)) > 0.005 for r in recs)
    has_desc = any(abs(r.get("descuento", 0.0)) > 0.005 for r in recs)
    has_rel = any(bool(r.get("uuid_relacionado_str")) for r in recs)

    # Column specifications: (key, header, width, kind)
    cols: List[Tuple[str, str, int, str]] = [
        ("ejercicio", "Ejercicio", 10, "center"),
        ("periodo_mes", "Periodo", 12, "center"),
        ("uuid", "Folio Fiscal (UUID)", 38, "left"),
        ("fecha_emision", "Fecha de Emisión", 14, "date"),
        ("serie_folio", "Serie / Folio", 13, "center"),
        ("efecto", "Efecto", 10, "center"),
        ("cp_rfc", f"RFC {counterparty_label}", 16, "left"),
        ("cp_nom", counterparty_label, 28, "left"),
        ("uso_cfdi", "Uso de CFDI", 32, "wrap"),
        ("metodo_pago", "Método", 9, "center"),
        ("forma_pago", "Forma de Pago", 24, "left"),
        ("clave_ps", "Clave SAT", 12, "center"),
        ("conceptos", "Concepto", 38, "wrap"),
        ("subtotal", "Subtotal", 15, "acct"),
    ]
    if not compact or has_desc:
        cols.append(("descuento", "Descuento", 14, "acct"))
    cols.append(("base_iva_16", "Base IVA 16%", 15, "acct"))
    cols.append(("iva_16", "IVA 16%", 14, "acct"))
    if not compact or has_iva8:
        cols.append(("base_iva_8", "Base IVA 8%", 14, "acct"))
        cols.append(("iva_8", "IVA 8%", 13, "acct"))
    if not compact or has_iva0:
        cols.append(("base_iva_0", "Base IVA 0%", 14, "acct"))
    if not compact or has_exento:
        cols.append(("base_exenta", "Base Exenta", 14, "acct"))
    if not compact or has_ieps:
        cols.append(("ieps_trasladado", "IEPS", 13, "acct"))
    if not compact or has_ret_isr:
        cols.append(("isr_retenido_fac", "ISR Retenido", 14, "acct"))
    if not compact or has_ret_iva:
        cols.append(("iva_retenido_fac", "IVA Retenido", 14, "acct"))
    cols.append(("imp_trasladados", "Total Imp. Tras.", 15, "acct"))
    cols.append(("imp_retenidos", "Total Retenciones", 15, "acct"))
    cols.append(("total", "Total", 15, "total"))
    if not compact or has_rel:
        cols.append(("uuid_rel", "UUID Relacionado", 36, "left"))
    if incl_cta:
        cols.append(("cuenta_contable", "Cuenta Contable", 28, "wrap"))
    cols.append(("observacion", "Observación", 36, "obs"))

    col_idx_map = {k: i + 1 for i, (k, _, _, _) in enumerate(cols)}
    col_letter_map = {k: get_column_letter(i + 1) for i, (k, _, _, _) in enumerate(cols)}

    _style_header_row(ws, 1, [h for _, h, _, _ in cols], height=28)

    sub_l = col_letter_map["subtotal"]
    desc_l = col_letter_map.get("descuento")
    tras_l = col_letter_map["imp_trasladados"]
    ret_l = col_letter_map["imp_retenidos"]

    for idx, r in enumerate(recs, start=2):
        cp_rfc = r["receptor_rfc"] if is_emitido else r["emisor_rfc"]
        cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emitido else r.get("emisor_canon", r["emisor_nombre"])
        sf = "-".join(p for p in (r.get("serie", ""), r.get("folio", "")) if p)

        total_formula = (
            f"={sub_l}{idx}-{desc_l}{idx}+{tras_l}{idx}-{ret_l}{idx}"
            if desc_l
            else f"={sub_l}{idx}+{tras_l}{idx}-{ret_l}{idx}"
        )

        row_data: Dict[str, Any] = {
            "ejercicio": r.get("ejercicio") or "",
            "periodo_mes": r.get("periodo_mes") or "",
            "uuid": r["uuid"],
            "fecha_emision": r["fecha_emision"],
            "serie_folio": sf,
            "efecto": EFECTO_SAT.get(r["tipo"], r["tipo"]),
            "cp_rfc": cp_rfc,
            "cp_nom": cp_nom,
            "uso_cfdi": r["uso_cfdi"],
            "metodo_pago": r["metodo_pago"],
            "forma_pago": r["forma_pago"],
            "clave_ps": r.get("clave_prod_serv_principal", ""),
            "conceptos": r["conceptos"],
            "subtotal": r["subtotal"],
            "descuento": r["descuento"],
            "base_iva_16": r.get("base_iva_16", 0.0),
            "iva_16": r.get("iva_16", 0.0),
            "base_iva_8": r.get("base_iva_8", 0.0),
            "iva_8": r.get("iva_8", 0.0),
            "base_iva_0": r.get("base_iva_0", 0.0),
            "base_exenta": r.get("base_exenta", 0.0),
            "ieps_trasladado": r.get("ieps_trasladado", 0.0),
            "isr_retenido_fac": r.get("isr_retenido_fac", 0.0),
            "iva_retenido_fac": r.get("iva_retenido_fac", 0.0),
            "imp_trasladados": r["imp_trasladados"],
            "imp_retenidos": r["imp_retenidos"],
            "total": total_formula,
            "uuid_rel": r.get("uuid_relacionado_str", ""),
            "cuenta_contable": r.get("cuenta_contable", ""),
            "observacion": r.get("observacion_fiscal", ""),
        }

        zebra = (idx % 2 == 1)
        wrap_lines = max(
            1,
            math.ceil(len(str(r["uso_cfdi"])) / 32),
            math.ceil(len(str(r["conceptos"])) / 38),
            math.ceil(len(str(r.get("observacion_fiscal", ""))) / 36),
        )
        ws.row_dimensions[idx].height = max(21, min(68, wrap_lines * 15 + 6))

        for ci, (k, _, _, kind) in enumerate(cols, start=1):
            val = row_data[k]
            cell = ws.cell(row=idx, column=ci, value=val)
            cell.font = FONT_BOLD if kind == "total" else FONT_DATA
            cell.border = BORDER_CELL
            if zebra:
                cell.fill = ZEBRA_FILL
            if kind == "center":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif kind == "date":
                cell.number_format = fmt_date
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif kind in ("acct", "total"):
                cell.number_format = fmt_acct
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "wrap":
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif kind == "obs":
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if r.get("nivel_riesgo") == "Alto":
                    cell.fill = ALERT_HIGH
                    cell.font = FONT_HIGH
                elif r.get("nivel_riesgo") == "Revisar":
                    cell.fill = ALERT_MED
                    cell.font = FONT_MED
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    last_r = 1 + len(recs)
    tot_r = last_r + 1
    ws.cell(row=tot_r, column=1, value="Total")
    for ci, (k, _, _, kind) in enumerate(cols, start=1):
        c = ws.cell(row=tot_r, column=ci)
        c.fill = TOT_FILL
        c.border = BORDER_TOTAL
        c.font = FONT_BOLD
        if ci == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif kind in ("acct", "total"):
            col_l = get_column_letter(ci)
            c.value = f"=SUM({col_l}2:{col_l}{last_r})"
            c.number_format = fmt_acct
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[tot_r].height = 23
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last_r}"
    _apply_widths(ws, {i + 1: w for i, (_, _, w, _) in enumerate(cols)})
    _configure_print_landscape(ws)
    return last_r, col_letter_map


# ==============================================================================
# DETALLE MENSUAL NÓMINA (EXACT SAT VISOR DE NÓMINA 12-MONTH HORIZONTAL MATRIX)
# ==============================================================================
def _write_detalle_mensual_nomina_sheet(
    wb: Workbook,
    bundle: Dict[str, Any],
    nomina_recs: List[Dict[str, Any]],
    nom_last: int,
    desg_last: int,
    has_desglose: bool,
    opts: Dict[str, Any],
) -> None:
    ws = wb.create_sheet("Detalle Mensual Nómina")
    fmt_acct = _acct_fmt(int(opts["decimales"]))

    ws["A1"] = "Información de Ingresos y Retenciones por Sueldos y Salarios — Detalle Mensual (Estándar SAT)"
    ws["A1"].font = FONT_TITLE
    ws.row_dimensions[1].height = 24

    # Group by (Ejercicio, RFC Contraparte, Nombre Contraparte)
    groups = sorted({
        (
            r.get("ejercicio") or 0,
            r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"],
            r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
            r["rol_contribuyente"],
        )
        for r in nomina_recs
    })

    curr_r = 3
    for ej, cp_rfc, cp_nom, rol in groups:
        grp_recs = [
            r for r in nomina_recs
            if (r.get("ejercicio") or 0) == ej
            and (r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"]) == cp_rfc
            and r["rol_contribuyente"] == rol
        ]
        # Exact SAT-style taxpayer + retenedor banner
        ws.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=8)
        ws.merge_cells(start_row=curr_r, start_column=9, end_row=curr_r, end_column=15)
        for ci in range(1, 16):
            mc = ws.cell(curr_r, ci)
            mc.fill = SUBHDR_FILL
            mc.border = BORDER_CELL
            mc.font = FONT_SUBHDR
        ws.cell(curr_r, 1, value=f"Contribuyente: {bundle['nombre']}  |  RFC: {bundle['rfc']}")
        cp_title = "Empleado" if rol == "Emitido" else "Retenedor"
        ws.cell(curr_r, 9, value=f"{cp_title}: {cp_nom}  |  RFC: {cp_rfc}  |  Ejercicio: {ej}")
        ws.row_dimensions[curr_r].height = 22
        curr_r += 1

        # Column headers: Signo | Concepto | Total | Enero .. Diciembre
        hdrs = ["", "Concepto", "Total"] + [MESES_ES[m] for m in range(1, 13)]
        _style_header_row(ws, curr_r, hdrs, height=26)
        hdr_r = curr_r
        curr_r += 1

        # Helper to build live COUNTIFS / SUMIFS against 'Nómina' & 'Desglose Nómina'
        # On 'Nómina': A=Ejercicio, B=Periodo(Mes), H=Rol, I=RFC Contraparte, N=Gravado, O=Exento, P=TotalPerc, Q=OtrosPagos, R=ISR
        # On 'Desglose Nómina': A=Ejercicio, B=Periodo(Mes), D=Rol, E=RFC Contraparte, H=Sección, I=Clave SAT, K=Gravado, L=Exento, M=Importe
        def nom_count_f(m_col: str) -> str:
            return (
                f"=COUNTIFS('Nómina'!$A$2:$A${nom_last},{ej},"
                f"'Nómina'!$B$2:$B${nom_last},{m_col}${hdr_r},"
                f"'Nómina'!$H$2:$H${nom_last},\"{rol}\","
                f"'Nómina'!$I$2:$I${nom_last},\"{cp_rfc}\")"
            )

        def nom_sum_f(sum_col: str, m_col: str) -> str:
            return (
                f"=SUMIFS('Nómina'!${sum_col}$2:${sum_col}${nom_last},"
                f"'Nómina'!$A$2:$A${nom_last},{ej},"
                f"'Nómina'!$B$2:$B${nom_last},{m_col}${hdr_r},"
                f"'Nómina'!$H$2:$H${nom_last},\"{rol}\","
                f"'Nómina'!$I$2:$I${nom_last},\"{cp_rfc}\")"
            )

        def desg_sum_f(sum_col: str, seccion: str, clave_sat: str, m_col: str) -> str:
            return (
                f"=SUMIFS('Desglose Nómina'!${sum_col}$2:${sum_col}${desg_last},"
                f"'Desglose Nómina'!$A$2:$A${desg_last},{ej},"
                f"'Desglose Nómina'!$B$2:$B${desg_last},{m_col}${hdr_r},"
                f"'Desglose Nómina'!$D$2:$D${desg_last},\"{rol}\","
                f"'Desglose Nómina'!$E$2:$E${desg_last},\"{cp_rfc}\","
                f"'Desglose Nómina'!$H$2:$H${desg_last},\"{seccion}\","
                f"'Desglose Nómina'!$I$2:$I${desg_last},\"{clave_sat}\")"
            )

        # Precompute fallback monthly values for adjustment rows if Desglose is disabled
        monthly_adj: Dict[str, Dict[int, float]] = {
            k: {m: 0.0 for m in range(1, 13)}
            for k in (
                "aj_sueldos", "aj_exentos", "agui_ex", "aj_agui",
                "pvac_ex", "aj_pvac", "ptu_ex", "aj_ptu",
                "aj_isr", "isr_ant", "comp_sf", "reint_ant",
                "sub_ent", "sub_cau",
            )
        }
        for r in grp_recs:
            mm = r.get("mes_num")
            if mm and 1 <= mm <= 12:
                monthly_adj["aj_sueldos"][mm] = round(monthly_adj["aj_sueldos"][mm] + r.get("nom_ajustes_sueldos", 0.0), 2)
                monthly_adj["aj_exentos"][mm] = round(monthly_adj["aj_exentos"][mm] + r.get("nom_ajustes_exentos", 0.0), 2)
                monthly_adj["agui_ex"][mm] = round(monthly_adj["agui_ex"][mm] + r.get("nom_aguinaldo_exento", 0.0), 2)
                monthly_adj["aj_agui"][mm] = round(monthly_adj["aj_agui"][mm] + r.get("nom_ajuste_aguinaldo_exento", 0.0), 2)
                monthly_adj["pvac_ex"][mm] = round(monthly_adj["pvac_ex"][mm] + r.get("nom_prima_vac_exenta", 0.0), 2)
                monthly_adj["aj_pvac"][mm] = round(monthly_adj["aj_pvac"][mm] + r.get("nom_ajuste_prima_vac_exenta", 0.0), 2)
                monthly_adj["ptu_ex"][mm] = round(monthly_adj["ptu_ex"][mm] + r.get("nom_ptu_exenta", 0.0), 2)
                monthly_adj["aj_ptu"][mm] = round(monthly_adj["aj_ptu"][mm] + r.get("nom_ajuste_ptu_exenta", 0.0), 2)
                monthly_adj["aj_isr"][mm] = round(monthly_adj["aj_isr"][mm] + r.get("nom_ajuste_isr", 0.0), 2)
                monthly_adj["isr_ant"][mm] = round(monthly_adj["isr_ant"][mm] + r.get("nom_isr_ej_anterior", 0.0), 2)
                monthly_adj["comp_sf"][mm] = round(monthly_adj["comp_sf"][mm] + r.get("nom_comp_saldo_favor", 0.0), 2)
                monthly_adj["reint_ant"][mm] = round(monthly_adj["reint_ant"][mm] + r.get("nom_reintegro_isr_ant", 0.0), 2)
                monthly_adj["sub_ent"][mm] = round(monthly_adj["sub_ent"][mm] + r.get("nom_subsidio_entregado", 0.0), 2)
                monthly_adj["sub_cau"][mm] = round(monthly_adj["sub_cau"][mm] + r.get("nom_subsidio_causado", 0.0), 2)

        def write_matrix_row(
            sign: str,
            label: str,
            month_builder,
            is_summary: bool = False,
            is_count: bool = False,
        ) -> int:
            nonlocal curr_r
            rr = curr_r
            ws.row_dimensions[rr].height = 21 if is_summary else 19
            ws.cell(rr, 1, value=sign).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(rr, 2, value=label).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(rr, 3, value=f"=SUM(D{rr}:O{rr})")

            for m_idx in range(1, 13):
                col_i = 3 + m_idx
                m_col = get_column_letter(col_i)
                ws.cell(rr, col_i, value=month_builder(m_idx, m_col))

            for ci in range(1, 16):
                c = ws.cell(rr, ci)
                c.border = BORDER_CELL
                c.font = FONT_BOLD if is_summary else FONT_DATA
                if is_summary:
                    c.fill = SAT_ROW_FILL
                if ci >= 3:
                    c.number_format = FMT_INT if is_count else fmt_acct
                    c.alignment = Alignment(horizontal="right", vertical="center")
            curr_r += 1
            return rr

        # 1. Comprobantes recibidos / emitidos
        lbl_comp = "Comprobantes emitidos" if rol == "Emitido" else "Comprobantes recibidos"
        write_matrix_row("", lbl_comp, lambda m, mc: nom_count_f(mc), is_summary=True, is_count=True)

        # 2. Total de ingresos por sueldos y salarios (= Ingresos - Ajustes)
        r_tot_ing = curr_r
        r_ing = r_tot_ing + 1
        r_aj_ing = r_tot_ing + 2
        write_matrix_row("", "Total de ingresos por sueldos y salarios", lambda m, mc: f"={mc}{r_ing}-{mc}{r_aj_ing}", is_summary=True)
        write_matrix_row("", "Ingresos por sueldos y salarios", lambda m, mc: nom_sum_f("P", mc))
        write_matrix_row("(-)", "Total ajustes sueldos y salarios (gravados y exentos)", lambda m, mc: monthly_adj["aj_sueldos"][m])

        # 3. Total de ingresos exentos por sueldos y salarios (= Exentos - Ajustes exentos)
        r_tot_ex = curr_r
        r_ex = r_tot_ex + 1
        r_aj_ex = r_tot_ex + 2
        write_matrix_row("", "Total de ingresos exentos por sueldos y salarios", lambda m, mc: f"={mc}{r_ex}-{mc}{r_aj_ex}", is_summary=True)
        write_matrix_row("", "Ingresos exentos por sueldos y salarios", lambda m, mc: nom_sum_f("O", mc))
        write_matrix_row("(-)", "Total ajustes sueldos y salarios exentos", lambda m, mc: monthly_adj["aj_exentos"][m])

        # 4. Ingresos gravados netos (Base acumulable directa para Declaración Anual!)
        write_matrix_row("", "Total de ingresos gravados (acumulables)", lambda m, mc: f"={mc}{r_tot_ing}-{mc}{r_tot_ex}", is_summary=True)

        # 5. Aguinaldo exento (002 - 024)
        r_agui_tot = curr_r
        r_agui = r_agui_tot + 1
        r_aj_agui = r_agui_tot + 2
        write_matrix_row("", "Aguinaldo exento", lambda m, mc: f"={mc}{r_agui}-{mc}{r_aj_agui}", is_summary=True)
        write_matrix_row(
            "", "Aguinaldo exento (Clave 002)",
            lambda m, mc: desg_sum_f("L", "Percepción", "002", mc) if has_desglose else monthly_adj["agui_ex"][m],
        )
        write_matrix_row(
            "(-)", "Total ajustes aguinaldo exento (Clave 024)",
            lambda m, mc: desg_sum_f("M", "Deducción", "024", mc) if has_desglose else monthly_adj["aj_agui"][m],
        )

        # 6. Prima vacacional exenta (021 - 042)
        r_pv_tot = curr_r
        r_pv = r_pv_tot + 1
        r_aj_pv = r_pv_tot + 2
        write_matrix_row("", "Prima vacacional exenta", lambda m, mc: f"={mc}{r_pv}-{mc}{r_aj_pv}", is_summary=True)
        write_matrix_row(
            "", "Prima vacacional exenta (Clave 021)",
            lambda m, mc: desg_sum_f("L", "Percepción", "021", mc) if has_desglose else monthly_adj["pvac_ex"][m],
        )
        write_matrix_row(
            "(-)", "Total ajustes prima vacacional exenta (Clave 042)",
            lambda m, mc: desg_sum_f("M", "Deducción", "042", mc) if has_desglose else monthly_adj["aj_pvac"][m],
        )

        # 7. PTU exenta (003 - 026)
        r_ptu_tot = curr_r
        r_ptu = r_ptu_tot + 1
        r_aj_ptu = r_ptu_tot + 2
        write_matrix_row("", "PTU exenta", lambda m, mc: f"={mc}{r_ptu}-{mc}{r_aj_ptu}", is_summary=True)
        write_matrix_row(
            "", "PTU exenta (Clave 003)",
            lambda m, mc: desg_sum_f("L", "Percepción", "003", mc) if has_desglose else monthly_adj["ptu_ex"][m],
        )
        write_matrix_row(
            "(-)", "Total ajustes PTU exenta (Clave 026)",
            lambda m, mc: desg_sum_f("M", "Deducción", "026", mc) if has_desglose else monthly_adj["aj_ptu"][m],
        )

        # 8. Total del impuesto retenido (exact SAT rows 34-39!)
        r_isr_tot = curr_r
        r_isr = r_isr_tot + 1
        r_aj_isr = r_isr_tot + 2
        r_isr_ant = r_isr_tot + 3
        r_comp_sf = r_isr_tot + 4
        r_reint = r_isr_tot + 5
        write_matrix_row(
            "", "Total del impuesto retenido",
            lambda m, mc: f"={mc}{r_isr}-{mc}{r_aj_isr}+{mc}{r_isr_ant}-{mc}{r_comp_sf}-{mc}{r_reint}",
            is_summary=True,
        )
        write_matrix_row("", "Impuesto retenido (ISR Clave 002)", lambda m, mc: nom_sum_f("R", mc))
        write_matrix_row("(-)", "Total ajustes impuesto retenido", lambda m, mc: monthly_adj["aj_isr"][m])
        write_matrix_row(
            "(+)", "Total ISR retenido de ejercicio anterior (Clave 101)",
            lambda m, mc: desg_sum_f("M", "Deducción", "101", mc) if has_desglose else monthly_adj["isr_ant"][m],
        )
        write_matrix_row(
            "(-)", "Total aplicación de saldo a favor por compensación anual (Clave 004)",
            lambda m, mc: desg_sum_f("M", "Otro Pago", "004", mc) if has_desglose else monthly_adj["comp_sf"][m],
        )
        write_matrix_row(
            "(-)", "Total reintegro de ISR retenido en exceso de ejercicio anterior (Clave 005)",
            lambda m, mc: desg_sum_f("M", "Otro Pago", "005", mc) if has_desglose else monthly_adj["reint_ant"][m],
        )

        # 9. Subsidio para el empleo
        write_matrix_row("", "Subsidio para el empleo entregado (Clave 002)", lambda m, mc: monthly_adj["sub_ent"][m], is_summary=True)
        write_matrix_row("", "Subsidio causado informado", lambda m, mc: monthly_adj["sub_cau"][m])

        curr_r += 2

    ws.freeze_panes = "D5"
    widths = {1: 6, 2: 52, 3: 16}
    for ci in range(4, 16):
        widths[ci] = 14
    _apply_widths(ws, widths)
    _configure_print_landscape(ws)


# ==============================================================================
# DETALLE MENSUAL FACTURAS (VISOR DE FACTURAS EMITIDAS Y RECIBIDAS 12-MONTH MATRIX)
# ==============================================================================
def _write_detalle_mensual_facturas_sheet(
    wb: Workbook,
    bundle: Dict[str, Any],
    fac_emi: List[Dict[str, Any]],
    emi_last: int,
    emi_cols: Dict[str, str],
    fac_rec: List[Dict[str, Any]],
    rec_last: int,
    rec_cols: Dict[str, str],
    rec_sheet_name: str,
    opts: Dict[str, Any],
) -> None:
    ws = wb.create_sheet("Detalle Mensual Facturas")
    fmt_acct = _acct_fmt(int(opts["decimales"]))

    ws["A1"] = "Detalle Mensual de Facturación (Estándar Visor SAT — PUE / PPD / Tasas de IVA y Retenciones)"
    ws["A1"].font = FONT_TITLE
    ws.row_dimensions[1].height = 24
    ws["A2"] = f"Contribuyente: {bundle['nombre']} (RFC: {bundle['rfc']})"
    ws["A2"].font = FONT_SUB
    ws.row_dimensions[2].height = 18

    curr_r = 4

    def write_block(title: str, recs: List[Dict[str, Any]], sheet_ref: str, last_r: int, cmap: Dict[str, str]) -> None:
        nonlocal curr_r
        ejercicios = sorted({r.get("ejercicio") for r in recs if r.get("ejercicio")})
        qsh = f"'{sheet_ref}'"
        ej_col = cmap["ejercicio"]
        mes_col = cmap["periodo_mes"]
        ef_col = cmap["efecto"]
        met_col = cmap["metodo_pago"]
        tot_col = cmap["total"]

        for ej in ejercicios:
            ws.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=14)
            for ci in range(1, 15):
                mc = ws.cell(curr_r, ci)
                mc.fill = SUBHDR_FILL
                mc.border = BORDER_CELL
                mc.font = FONT_SUBHDR
            ws.cell(curr_r, 1, value=f"{title} — Ejercicio {ej}")
            ws.row_dimensions[curr_r].height = 22
            curr_r += 1

            hdrs = ["Concepto", "Total"] + [MESES_ES[m] for m in range(1, 13)]
            _style_header_row(ws, curr_r, hdrs, height=26)
            hdr_r = curr_r
            curr_r += 1

            def add_row(label: str, builder, is_summary: bool = False, is_count: bool = False) -> None:
                nonlocal curr_r
                rr = curr_r
                ws.row_dimensions[rr].height = 21 if is_summary else 19
                ws.cell(rr, 1, value=label).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(rr, 2, value=f"=SUM(C{rr}:N{rr})")
                for m_idx in range(1, 13):
                    ci = 2 + m_idx
                    mc = get_column_letter(ci)
                    ws.cell(rr, ci, value=builder(mc))
                for ci in range(1, 15):
                    c = ws.cell(rr, ci)
                    c.border = BORDER_CELL
                    c.font = FONT_BOLD if is_summary else FONT_DATA
                    if is_summary:
                        c.fill = SAT_ROW_FILL
                    if ci >= 2:
                        c.number_format = FMT_INT if is_count else fmt_acct
                        c.alignment = Alignment(horizontal="right", vertical="center")
                curr_r += 1

            def sum_f(target_key: str, mc: str, extra: str = "") -> str:
                if target_key not in cmap:
                    return 0.0
                tc = cmap[target_key]
                return (
                    f"=SUMIFS({qsh}!${tc}$2:${tc}${last_r},"
                    f"{qsh}!${ej_col}$2:${ej_col}${last_r},{ej},"
                    f"{qsh}!${mes_col}$2:${mes_col}${last_r},{mc}${hdr_r}{extra})"
                )

            def cnt_f(mc: str, extra: str = "") -> str:
                return (
                    f"=COUNTIFS({qsh}!${ej_col}$2:${ej_col}${last_r},{ej},"
                    f"{qsh}!${mes_col}$2:${mes_col}${last_r},{mc}${hdr_r}{extra})"
                )

            add_row("Comprobantes (Ingreso)", lambda mc: cnt_f(mc, f",{qsh}!${ef_col}$2:${ef_col}${last_r},\"Ingreso\""), is_summary=True, is_count=True)
            add_row("Facturas PUE (Total)", lambda mc: sum_f("total", mc, f",{qsh}!${ef_col}$2:${ef_col}${last_r},\"Ingreso\",{qsh}!${met_col}$2:${met_col}${last_r},\"PUE\""), is_summary=True)
            add_row("Facturas PPD (Total)", lambda mc: sum_f("total", mc, f",{qsh}!${ef_col}$2:${ef_col}${last_r},\"Ingreso\",{qsh}!${met_col}$2:${met_col}${last_r},\"PPD\""))
            add_row("Notas de Crédito — Egreso (Total)", lambda mc: sum_f("total", mc, f",{qsh}!${ef_col}$2:${ef_col}${last_r},\"Egreso\""))
            add_row("Subtotal (Ingreso)", lambda mc: sum_f("subtotal", mc, f",{qsh}!${ef_col}$2:${ef_col}${last_r},\"Ingreso\""))
            if "descuento" in cmap:
                add_row("Descuento", lambda mc: sum_f("descuento", mc))
            add_row("Base IVA 16%", lambda mc: sum_f("base_iva_16", mc))
            add_row("IVA Trasladado 16%", lambda mc: sum_f("iva_16", mc), is_summary=True)
            if "base_iva_8" in cmap:
                add_row("Base IVA 8%", lambda mc: sum_f("base_iva_8", mc))
                add_row("IVA Trasladado 8%", lambda mc: sum_f("iva_8", mc))
            if "base_iva_0" in cmap:
                add_row("Base IVA 0%", lambda mc: sum_f("base_iva_0", mc))
            if "base_exenta" in cmap:
                add_row("Base Exenta", lambda mc: sum_f("base_exenta", mc))
            if "ieps_trasladado" in cmap:
                add_row("IEPS Trasladado", lambda mc: sum_f("ieps_trasladado", mc))
            if "isr_retenido_fac" in cmap:
                add_row("ISR Retenido", lambda mc: sum_f("isr_retenido_fac", mc))
            if "iva_retenido_fac" in cmap:
                add_row("IVA Retenido", lambda mc: sum_f("iva_retenido_fac", mc))
            add_row("Total Neto (Ingresos - Notas de Crédito)", lambda mc: f"=SUMIFS({qsh}!${tot_col}$2:${tot_col}${last_r},{qsh}!${ej_col}$2:${ej_col}${last_r},{ej},{qsh}!${mes_col}$2:${mes_col}${last_r},{mc}${hdr_r},{qsh}!${ef_col}$2:${ef_col}${last_r},\"Ingreso\")-SUMIFS({qsh}!${tot_col}$2:${tot_col}${last_r},{qsh}!${ej_col}$2:${ej_col}${last_r},{ej},{qsh}!${mes_col}$2:${mes_col}${last_r},{mc}${hdr_r},{qsh}!${ef_col}$2:${ef_col}${last_r},\"Egreso\")", is_summary=True)

            curr_r += 2

    if fac_emi:
        write_block("Facturas Emitidas (Ingresos)", fac_emi, "Facturas Emitidas", emi_last, emi_cols)
    if fac_rec:
        write_block("Facturas Recibidas (Gastos y Deducciones)", fac_rec, rec_sheet_name, rec_last, rec_cols)

    ws.freeze_panes = "C6"
    widths = {1: 40, 2: 16}
    for ci in range(3, 15):
        widths[ci] = 14
    _apply_widths(ws, widths)
    _configure_print_landscape(ws)


# ==============================================================================
# CONCILIACIÓN CONTRA VISOR SAT SHEET (WHEN ACCOUNTANT UPLOADS VISOR EXCEL)
# ==============================================================================
def _write_visor_reconciliation_sheet(
    wb: Workbook,
    reconciliation: Dict[str, Any],
    opts: Dict[str, Any],
) -> None:
    ws = wb.create_sheet("Conciliación Visor SAT")
    fmt_acct = _acct_fmt(int(opts["decimales"]))
    fmt_date = str(opts["formato_fecha"])
    meta = reconciliation["metadata"]

    ws["A1"] = "Conciliación Automática: XMLs Cargados vs. Excel del Visor de Nómina SAT"
    ws["A1"].font = FONT_TITLE
    ws.row_dimensions[1].height = 24

    status_txt = "CUADRADO AL 100% — Sin diferencias frente al Visor SAT" if reconciliation["cuadrado"] else "CON DIFERENCIAS — Revisar UUIDs faltantes o diferencias mensuales"
    ws["A2"] = (
        f"Ejercicio: {meta.get('ejercicio') or 'N/D'}  |  "
        f"Retenedor: {meta.get('retenedor_nombre') or meta.get('retenedor_rfc') or 'Todos'}  |  "
        f"Coincidentes: {reconciliation['matched_count']}  |  "
        f"Faltantes en XML: {len(reconciliation['missing_in_xml'])}  |  "
        f"Adicionales en XML: {len(reconciliation['extra_in_xml'])}"
    )
    ws["A2"].font = FONT_SUB
    ws.row_dimensions[2].height = 18

    ws.merge_cells("A3:P3")
    st_cell = ws.cell(3, 1, value=status_txt)
    st_cell.font = FONT_OK if reconciliation["cuadrado"] else FONT_HIGH
    st_cell.fill = OK_FILL if reconciliation["cuadrado"] else ALERT_HIGH
    st_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[3].height = 22

    curr_r = 5

    # Table 1: Monthly differences
    if reconciliation["monthly_diffs"]:
        ws.cell(curr_r, 1, value="1. Comparativo Mensual de Diferencias (Tus XMLs menos Visor SAT)").font = FONT_SEC
        curr_r += 1
        hdrs = ["Concepto", "Tus XMLs (Total)", "Visor SAT (Total)", "Diferencia Total"] + [MESES_ES[m] for m in range(1, 13)]
        _style_header_row(ws, curr_r, hdrs, height=26)
        curr_r += 1

        for row in reconciliation["monthly_diffs"]:
            is_cnt = (row["Concepto"] == "Comprobantes recibidos")
            vals = [row["Concepto"], row["Tus XMLs (Total)"], row["Visor SAT (Total)"], row["Diferencia Total"]] + [
                row[MESES_ES[m]] for m in range(1, 13)
            ]
            ws.row_dimensions[curr_r].height = 20
            for ci, val in enumerate(vals, start=1):
                c = ws.cell(curr_r, ci, value=val)
                c.border = BORDER_CELL
                c.font = FONT_BOLD if ci in (1, 4) else FONT_DATA
                if ci >= 2:
                    c.number_format = FMT_INT if is_cnt else fmt_acct
                    c.alignment = Alignment(horizontal="right", vertical="center")
                    if ci >= 4 and isinstance(val, (int, float)) and abs(val) > 0.02:
                        c.fill = ALERT_HIGH
                        c.font = FONT_HIGH
            curr_r += 1
        curr_r += 2

    # Table 2: Missing UUIDs (present in SAT Visor, missing from uploaded XMLs)
    if reconciliation["missing_in_xml"]:
        ws.cell(curr_r, 1, value=f"2. UUIDs presentes en el Visor SAT que FALTAN en tus XMLs ({len(reconciliation['missing_in_xml'])})").font = FONT_SEC
        curr_r += 1
        mh = ["UUID", "Versión Nómina", "Fecha Emisión", "Fecha Pago", "Fecha Inicial Pago", "Fecha Final Pago", "Ejercicio", "Periodo", "Error de Timbrado"]
        _style_header_row(ws, curr_r, mh, height=24)
        curr_r += 1
        for item in reconciliation["missing_in_xml"]:
            vals = [item.get(h, "") for h in mh]
            ws.row_dimensions[curr_r].height = 20
            for ci, val in enumerate(vals, start=1):
                c = ws.cell(curr_r, ci, value=val)
                c.border = BORDER_CELL
                c.font = FONT_DATA
                if ci in (3, 4, 5, 6) and isinstance(val, date):
                    c.number_format = fmt_date
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif ci in (2, 7, 8, 9):
                    c.alignment = Alignment(horizontal="center", vertical="center")
            curr_r += 1
        curr_r += 2

    # Table 3: Extra UUIDs (in uploaded XMLs, absent from Visor SAT)
    if reconciliation["extra_in_xml"]:
        ws.cell(curr_r, 1, value=f"3. UUIDs presentes en tus XMLs que NO aparecen en el Visor SAT ({len(reconciliation['extra_in_xml'])})").font = FONT_SEC
        curr_r += 1
        eh = ["UUID", "Fecha Emisión", "Fecha Pago", "Ejercicio", "Periodo", "Emisor", "Neto Pagado", "Motivo Probable"]
        _style_header_row(ws, curr_r, eh, height=24)
        curr_r += 1
        for item in reconciliation["extra_in_xml"]:
            vals = [item.get(h, "") for h in eh]
            ws.row_dimensions[curr_r].height = 20
            for ci, val in enumerate(vals, start=1):
                c = ws.cell(curr_r, ci, value=val)
                c.border = BORDER_CELL
                c.font = FONT_DATA
                if ci in (2, 3) and isinstance(val, date):
                    c.number_format = fmt_date
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 7:
                    c.number_format = fmt_acct
                    c.alignment = Alignment(horizontal="right", vertical="center")
            curr_r += 1

    widths = {1: 40, 2: 17, 3: 17, 4: 17}
    for ci in range(5, 17):
        widths[ci] = 14
    _apply_widths(ws, widths)
    _configure_print_landscape(ws)


# ==============================================================================
# MASTER TAXPAYER WORKBOOK BUILDER
# ==============================================================================
def build_taxpayer_workbook(
    bundle: Dict[str, Any],
    output: Optional[Union[Path, str]] = None,
    options: Optional[Dict[str, Any]] = None,
    visor_reconciliation: Optional[Dict[str, Any]] = None,
    accounting_ledger: Optional[AccountingLedgerBundle] = None,
    accounting_config: Optional[AccountingConfig] = None,
) -> bytes:
    """Build a complete official SAT-aligned Papel de Trabajo workbook for one taxpayer."""
    opts = dict(DEFAULT_EXCEL_OPTIONS)
    if options:
        opts.update(options)

    fmt_acct = _acct_fmt(int(opts["decimales"]))
    fmt_date = str(opts["formato_fecha"])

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
    ded_personales = [
        r for r in fac_recibidas
        if r["tipo"] == "I" and r.get("uso_cfdi_cod") in DEDUCCION_PERSONAL_USOS
    ]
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
    # NÓMINA + DESGLOSE NÓMINA + DETALLE MENSUAL NÓMINA + UUIDs NÓMINA
    # ==========================================================================
    nom_last = 1
    desg_last = 1
    has_desglose = False

    if nomina_recs:
        # Sheet: Nómina (UUID up front in Column C!)
        ws_nom = wb.create_sheet("Nómina")
        nom_headers = [
            "Ejercicio", "Periodo (Mes)", "Folio Fiscal (UUID)", "Fecha de Pago",
            "Fecha de Emisión", "Fecha Inicial Pago", "Fecha Final Pago", "Rol",
            "RFC Contraparte", "Contraparte (Retenedor / Empleado)", "Régimen",
            "Tipo Nómina", "Días", "Percepciones Gravadas", "Percepciones Exentas",
            "Total Percepciones", "Otros Pagos", "ISR Retenido", "IMSS / Seg. Social",
            "Otras Deducciones", "Total Deducciones", "Neto Pagado", "Error de Timbrado",
        ]
        _style_header_row(ws_nom, 1, nom_headers, height=28)

        for idx, r in enumerate(nomina_recs, start=2):
            is_emi = r["rol_contribuyente"] == "Emitido"
            cp_rfc = r["receptor_rfc"] if is_emi else r["emisor_rfc"]
            cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"])

            row_vals = [
                r.get("ejercicio") or "",
                r.get("periodo_mes") or "",
                r["uuid"],
                r["fecha_pago"],
                r["fecha_emision"],
                r.get("fecha_inicial_pago"),
                r.get("fecha_final_pago"),
                r["rol_contribuyente"],
                cp_rfc,
                cp_nom,
                r["regimen_nomina"],
                r["tipo_nomina"],
                r["dias"],
                r["perc_grav"],
                r["perc_exen"],
                f"=N{idx}+O{idx}",          # Total Percepciones (Col P)
                r["otros_pagos"],            # Otros Pagos (Col Q)
                r["ded_isr"],                # ISR Retenido (Col R)
                r["ded_imss"],               # IMSS (Col S)
                r["ded_otras"],              # Otras Ded. (Col T)
                f"=R{idx}+S{idx}+T{idx}",   # Total Deducciones (Col U)
                f"=P{idx}+Q{idx}-U{idx}",   # Neto Pagado (Col V)
                r.get("error_timbrado", "NO"),
            ]
            zebra = (idx % 2 == 1)
            ws_nom.row_dimensions[idx].height = 20
            for ci, val in enumerate(row_vals, start=1):
                cell = ws_nom.cell(row=idx, column=ci, value=val)
                cell.font = FONT_BOLD if ci == 22 else FONT_DATA
                cell.border = BORDER_CELL
                if zebra:
                    cell.fill = ZEBRA_FILL
                if ci in (1, 2, 8, 12, 13, 23):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if ci == 13:
                        cell.number_format = FMT_INT
                    if ci == 23 and val == "SI":
                        cell.fill = ALERT_HIGH
                        cell.font = FONT_HIGH
                elif ci in (4, 5, 6, 7):
                    cell.number_format = fmt_date
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif 14 <= ci <= 22:
                    cell.number_format = fmt_acct
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        nom_last = 1 + len(nomina_recs)
        tot_r = nom_last + 1
        ws_nom.cell(row=tot_r, column=1, value="Total")
        for ci in range(1, 24):
            c = ws_nom.cell(row=tot_r, column=ci)
            c.fill = TOT_FILL
            c.border = BORDER_TOTAL
            c.font = FONT_BOLD
            if ci == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif ci == 13:
                c.value = f"=SUM(M2:M{nom_last})"
                c.number_format = FMT_INT
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif 14 <= ci <= 22:
                col_l = get_column_letter(ci)
                c.value = f"=SUM({col_l}2:{col_l}{nom_last})"
                c.number_format = fmt_acct
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_nom.row_dimensions[tot_r].height = 22
        ws_nom.freeze_panes = "D2"
        ws_nom.auto_filter.ref = f"A1:W{nom_last}"
        _apply_widths(
            ws_nom,
            {
                1: 10, 2: 12, 3: 38, 4: 13, 5: 14, 6: 14, 7: 14, 8: 10, 9: 16, 10: 32,
                11: 24, 12: 12, 13: 8, 14: 16, 15: 16, 16: 16, 17: 14, 18: 15, 19: 15,
                20: 15, 21: 16, 22: 16, 23: 14,
            },
        )
        _configure_print_landscape(ws_nom)

        # Sheet: Desglose Nómina (Pivot-ready + feeds Detalle Mensual Nómina live formulas)
        if opts["incluir_desglose_nomina"]:
            ws_desg = wb.create_sheet("Desglose Nómina")
            desg_headers = [
                "Ejercicio", "Periodo (Mes)", "Fecha de Pago", "Rol", "RFC Contraparte",
                "Contraparte", "Folio Fiscal (UUID)", "Sección", "Clave SAT", "Concepto",
                "Gravado", "Exento", "Importe",
            ]
            _style_header_row(ws_desg, 1, desg_headers, height=26)

            r_cur = 2
            for r in nomina_recs:
                is_emi = r["rol_contribuyente"] == "Emitido"
                cp_rfc = r["receptor_rfc"] if is_emi else r["emisor_rfc"]
                cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"])
                for item in r["desglose"]:
                    vals = [
                        r.get("ejercicio") or "", r.get("periodo_mes") or "", r["fecha_pago"],
                        r["rol_contribuyente"], cp_rfc, cp_nom, r["uuid"],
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
                        if ci in (1, 2, 4, 9):
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif ci == 3:
                            cell.number_format = fmt_date
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif ci >= 11:
                            cell.number_format = fmt_acct
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                        else:
                            cell.alignment = Alignment(horizontal="left", vertical="center")
                    r_cur += 1

            desg_last = r_cur - 1
            has_desglose = desg_last >= 2
            ws_desg.freeze_panes = "A2"
            if has_desglose:
                ws_desg.auto_filter.ref = f"A1:M{desg_last}"
            _apply_widths(
                ws_desg,
                {1: 10, 2: 12, 3: 13, 4: 10, 5: 16, 6: 32, 7: 38, 8: 13, 9: 11, 10: 36, 11: 15, 12: 15, 13: 15},
            )
            _configure_print_landscape(ws_desg)

        # Sheet: Detalle Mensual Nómina (exact SAT Visor horizontal matrix)
        if opts["incluir_detalle_mensual_sat"]:
            _write_detalle_mensual_nomina_sheet(wb, bundle, nomina_recs, nom_last, desg_last, has_desglose, opts)

        # Sheet: UUIDs Nómina (exact SAT Visor `UUIDs` tab)
        if opts["incluir_hoja_uuids"]:
            ws_u = wb.create_sheet("UUIDs Nómina")
            ws_u["A1"] = "Comprobantes de Nómina Considerados — Conciliación de UUIDs (Estándar SAT)"
            ws_u["A1"].font = FONT_TITLE
            ws_u.row_dimensions[1].height = 24
            ws_u["A2"] = f"Contribuyente: {bundle['nombre']} (RFC: {bundle['rfc']})"
            ws_u["A2"].font = FONT_SUB
            ws_u.row_dimensions[2].height = 18

            u_headers = [
                "UUID", "Versión Nómina", "Fecha Emisión", "Fecha Pago",
                "Fecha Inicial Pago", "Fecha Final Pago", "Ejercicio", "Periodo",
                "RFC Retenedor / Contraparte", "Nombre Retenedor / Contraparte", "Error de Timbrado",
            ]
            _style_header_row(ws_u, 4, u_headers, height=26)
            for idx, r in enumerate(nomina_recs, start=5):
                is_emi = r["rol_contribuyente"] == "Emitido"
                cp_rfc = r["receptor_rfc"] if is_emi else r["emisor_rfc"]
                cp_nom = r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"])
                vals = [
                    r["uuid"], r.get("version_nomina") or "1.2", r["fecha_emision"], r["fecha_pago"],
                    r.get("fecha_inicial_pago"), r.get("fecha_final_pago"), r.get("ejercicio") or "",
                    r.get("periodo_mes") or "", cp_rfc, cp_nom, r.get("error_timbrado", "NO"),
                ]
                zebra = (idx % 2 == 0)
                ws_u.row_dimensions[idx].height = 20
                for ci, val in enumerate(vals, start=1):
                    c = ws_u.cell(idx, ci, value=val)
                    c.font = FONT_DATA
                    c.border = BORDER_CELL
                    if zebra:
                        c.fill = ZEBRA_FILL
                    if ci in (2, 7, 8, 11):
                        c.alignment = Alignment(horizontal="center", vertical="center")
                        if ci == 11 and val == "SI":
                            c.fill = ALERT_HIGH
                            c.font = FONT_HIGH
                    elif ci in (3, 4, 5, 6):
                        c.number_format = fmt_date
                        c.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        c.alignment = Alignment(horizontal="left", vertical="center")
            ws_u.freeze_panes = "A5"
            ws_u.auto_filter.ref = f"A4:K{4 + len(nomina_recs)}"
            _apply_widths(ws_u, {1: 38, 2: 14, 3: 14, 4: 14, 5: 16, 6: 16, 7: 11, 8: 13, 9: 18, 10: 34, 11: 16})
            _configure_print_landscape(ws_u)

    # ==========================================================================
    # FACTURAS EMITIDAS / RECIBIDAS + DETALLE MENSUAL FACTURAS
    # ==========================================================================
    rec_sheet_name = "Facturas Recibidas" if fac_emitidas else "Facturas"
    fac_rec_last, rec_cols = (1, {})
    if fac_recibidas:
        fac_rec_last, rec_cols = _write_factura_sheet(wb, rec_sheet_name, fac_recibidas, "Emisor", is_emitido=False, opts=opts)

    fac_emi_last, emi_cols = (1, {})
    if fac_emitidas:
        fac_emi_last, emi_cols = _write_factura_sheet(wb, "Facturas Emitidas", fac_emitidas, "Receptor", is_emitido=True, opts=opts)

    if opts["incluir_detalle_mensual_sat"] and (fac_emitidas or fac_recibidas):
        _write_detalle_mensual_facturas_sheet(
            wb, bundle, fac_emitidas, fac_emi_last, emi_cols,
            fac_recibidas, fac_rec_last, rec_cols, rec_sheet_name, opts,
        )

    # ==========================================================================
    # DEDUCCIONES PERSONALES (ART. 151 LISR — VISOR DEDUCCIONES PERSONALES)
    # ==========================================================================
    if ded_personales:
        ws_dp = wb.create_sheet("Deducciones Personales")
        ws_dp["A1"] = "Visor de Deducciones Personales (Art. 151 LISR — Claves D01 a D10)"
        ws_dp["A1"].font = FONT_TITLE
        ws_dp.row_dimensions[1].height = 24
        ws_dp["A2"] = f"Contribuyente: {bundle['nombre']} (RFC: {bundle['rfc']})"
        ws_dp["A2"].font = FONT_SUB
        ws_dp.row_dimensions[2].height = 18

        dp_hdrs = [
            "#", "Ejercicio", "Fecha de Emisión", "Folio Fiscal (UUID)", "RFC Emisor", "Emisor",
            "Clave SAT", "Concepto", "Tipo de Deducción (Uso CFDI)", "Forma de Pago",
            "Total", "Estatus Art. 151", "Motivo / Observación",
        ]
        _style_header_row(ws_dp, 4, dp_hdrs, height=28)
        for idx, r in enumerate(ded_personales, start=1):
            rr = 4 + idx
            estatus = r.get("deduccion_personal_estatus", "Revisar")
            vals = [
                idx, r.get("ejercicio") or "", r["fecha_emision"], r["uuid"],
                r["emisor_rfc"], r.get("emisor_canon", r["emisor_nombre"]),
                r.get("clave_prod_serv_principal", ""), r["conceptos"], r["uso_cfdi"],
                r["forma_pago"], r["total"], estatus, r.get("deduccion_personal_motivo", ""),
            ]
            ws_dp.row_dimensions[rr].height = 24
            for ci, val in enumerate(vals, start=1):
                c = ws_dp.cell(rr, ci, value=val)
                c.font = FONT_DATA
                c.border = BORDER_CELL
                if ci in (1, 2, 7, 12):
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if ci == 12:
                        if val == "Procede":
                            c.fill = OK_FILL
                            c.font = FONT_OK
                        elif val == "No procede":
                            c.fill = ALERT_HIGH
                            c.font = FONT_HIGH
                        else:
                            c.fill = ALERT_MED
                            c.font = FONT_MED
                elif ci == 3:
                    c.number_format = fmt_date
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 11:
                    c.number_format = fmt_acct
                    c.font = FONT_BOLD
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(ci in (8, 9, 13)))

        dp_last = 4 + len(ded_personales)
        dp_tot = dp_last + 1
        ws_dp.cell(dp_tot, 1, value="Total")
        for ci in range(1, 14):
            c = ws_dp.cell(dp_tot, ci)
            c.fill = TOT_FILL
            c.border = BORDER_TOTAL
            c.font = FONT_BOLD
            if ci == 11:
                c.value = f"=SUM(K5:K{dp_last})"
                c.number_format = fmt_acct
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_dp.row_dimensions[dp_tot].height = 22
        ws_dp.freeze_panes = "A5"
        ws_dp.auto_filter.ref = f"A4:M{dp_last}"
        _apply_widths(ws_dp, {1: 6, 2: 10, 3: 14, 4: 38, 5: 16, 6: 28, 7: 12, 8: 36, 9: 34, 10: 24, 11: 15, 12: 15, 13: 40})
        _configure_print_landscape(ws_dp)

    # ==========================================================================
    # COMPLEMENTOS DE PAGO (REP)
    # ==========================================================================
    if pagos_recs:
        ws_rep = wb.create_sheet("Complementos de Pago")
        rep_headers = [
            "Ejercicio", "Fecha de Pago", "Rol", "RFC Contraparte", "Contraparte",
            "UUID Complemento (REP)", "UUID Factura Relacionada", "Parcialidad",
            "Forma de Pago", "Moneda", "Saldo Anterior", "Importe Pagado", "IVA Pagado", "Saldo Insoluto",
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
                    p.get("imp_pagado", 0.0), p.get("iva_pagado", 0.0), p.get("saldo_insoluto", 0.0),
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
                        cell.number_format = fmt_date
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ci >= 11:
                        cell.number_format = fmt_acct
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                r_cur += 1

        rep_last = r_cur - 1
        if rep_last >= 2:
            tot_r = rep_last + 1
            ws_rep.cell(row=tot_r, column=1, value="Total")
            for ci in range(1, 15):
                c = ws_rep.cell(row=tot_r, column=ci)
                c.fill = TOT_FILL
                c.border = BORDER_TOTAL
                c.font = FONT_BOLD
                if ci >= 11:
                    col_l = get_column_letter(ci)
                    c.value = f"=SUM({col_l}2:{col_l}{rep_last})"
                    c.number_format = fmt_acct
                    c.alignment = Alignment(horizontal="right", vertical="center")
            ws_rep.row_dimensions[tot_r].height = 22
            ws_rep.auto_filter.ref = f"A1:N{rep_last}"
        ws_rep.freeze_panes = "A2"
        _apply_widths(ws_rep, {1: 10, 2: 14, 3: 10, 4: 16, 5: 28, 6: 38, 7: 38, 8: 11, 9: 24, 10: 9, 11: 15, 12: 15, 13: 14, 14: 15})
        _configure_print_landscape(ws_rep)

    # ==========================================================================
    # OBSERVACIONES
    # ==========================================================================
    if alerts:
        ws_al = wb.create_sheet("Observaciones")
        al_headers = ["Prioridad", "Rol", "Efecto", "Fecha", "Contraparte", "Folio Fiscal (UUID)", "Total (MXN)", "Observación"]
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
                    cell.number_format = fmt_date
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 7:
                    cell.number_format = fmt_acct
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(ci == 8))
        ws_al.freeze_panes = "A2"
        ws_al.auto_filter.ref = f"A1:H{1 + len(sorted_alerts)}"
        _apply_widths(ws_al, {1: 12, 2: 11, 3: 11, 4: 14, 5: 32, 6: 38, 7: 16, 8: 56})
        _configure_print_landscape(ws_al)

    # ==========================================================================
    # CONCILIACIÓN VISOR SAT (OPTIONAL)
    # ==========================================================================
    if visor_reconciliation is not None:
        _write_visor_reconciliation_sheet(wb, visor_reconciliation, opts)

    # ==========================================================================
    # SHEET 1: RESUMEN (100% LIVE SUMIFS / COUNTIFS / SUM FORMULAS)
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

    if nomina_recs:
        ws_res.cell(row=curr_r, column=1, value=f"{sec_num}. Resumen de Nómina (por Ejercicio de Fecha de Pago y Retenedor)").font = FONT_SEC
        sec_num += 1
        curr_r += 1
        sum_nom_hdrs = [
            "Ejercicio", "RFC Contraparte", "Contraparte", "Recibos",
            "Percepciones Gravadas", "Percepciones Exentas", "Otros Pagos",
            "ISR Retenido", "IMSS / Seg. Social", "Otras Deducciones", "Neto Pagado",
        ]
        _style_header_row(ws_res, curr_r, sum_nom_hdrs, height=28)
        t_start = curr_r + 1

        # On 'Nómina': A=Ejercicio, I=RFC Contraparte, N=Grav, O=Exen, Q=OtrosPagos, R=ISR, S=IMSS, T=OtrasDed, V=Neto
        combos = sorted({
            (
                r.get("ejercicio") or "",
                r["receptor_rfc"] if r["rol_contribuyente"] == "Emitido" else r["emisor_rfc"],
                r.get("receptor_canon", r["receptor_nombre"]) if r["rol_contribuyente"] == "Emitido" else r.get("emisor_canon", r["emisor_nombre"]),
            )
            for r in nomina_recs
        })
        for idx, (ej, rfc, nom) in enumerate(combos):
            rr = t_start + idx
            ws_res.row_dimensions[rr].height = 21
            crit = f"'Nómina'!$A$2:$A${nom_last},A{rr},'Nómina'!$I$2:$I${nom_last},B{rr}"
            ws_res.cell(row=rr, column=1, value=ej)
            ws_res.cell(row=rr, column=2, value=rfc)
            ws_res.cell(row=rr, column=3, value=nom)
            ws_res.cell(row=rr, column=4, value=f"=COUNTIFS({crit})").number_format = FMT_INT
            ws_res.cell(row=rr, column=5, value=f"=SUMIFS('Nómina'!$N$2:$N${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=6, value=f"=SUMIFS('Nómina'!$O$2:$O${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=7, value=f"=SUMIFS('Nómina'!$Q$2:$Q${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=8, value=f"=SUMIFS('Nómina'!$R$2:$R${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=9, value=f"=SUMIFS('Nómina'!$S$2:$S${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=10, value=f"=SUMIFS('Nómina'!$T$2:$T${nom_last},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=11, value=f"=SUMIFS('Nómina'!$V$2:$V${nom_last},{crit})").number_format = fmt_acct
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
                c.number_format = fmt_acct
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_res.row_dimensions[t_tot].height = 23
        curr_r = t_tot + 3

    def add_factura_summary_block(
        title: str,
        recs: List[Dict[str, Any]],
        sheet_ref: str,
        last_row: int,
        cmap: Dict[str, str],
        is_emi: bool,
        total_label: str,
    ) -> None:
        nonlocal curr_r, sec_num
        ws_res.cell(row=curr_r, column=1, value=f"{sec_num}. {title}").font = FONT_SEC
        sec_num += 1
        curr_r += 1
        cp_lbl = "Receptor" if is_emi else "Emisor"
        has_cta_col = "cuenta_contable" in cmap
        hdrs = [
            "Ejercicio", f"RFC {cp_lbl}", cp_lbl, "CFDI",
            "Cuenta Contable" if has_cta_col else "Forma de Pago",
            "Uso de CFDI", "Subtotal", "Descuento", "Imp. Trasladados", "Imp. Retenidos", "Total",
        ]
        _style_header_row(ws_res, curr_r, hdrs, height=28)
        t_start = curr_r + 1
        qsh = f"'{sheet_ref}'"

        ej_l = cmap["ejercicio"]
        rfc_l = cmap["cp_rfc"]
        uso_l = cmap["uso_cfdi"]
        col5_key = "cuenta_contable" if has_cta_col else "forma_pago"
        col5_l = cmap[col5_key]
        sub_l = cmap["subtotal"]
        desc_l = cmap.get("descuento")
        tras_l = cmap["imp_trasladados"]
        ret_l = cmap["imp_retenidos"]
        tot_l = cmap["total"]

        f_combos = sorted({
            (
                r.get("ejercicio") or "",
                r["receptor_rfc"] if is_emi else r["emisor_rfc"],
                r.get("receptor_canon", r["receptor_nombre"]) if is_emi else r.get("emisor_canon", r["emisor_nombre"]),
                r.get("cuenta_contable", "") if has_cta_col else r["forma_pago"],
                r["uso_cfdi"],
            )
            for r in recs
        })
        for idx, (ej, rfc, nom, col5_val, uso) in enumerate(f_combos):
            rr = t_start + idx
            crit = (
                f"{qsh}!${ej_l}$2:${ej_l}${last_row},A{rr},"
                f"{qsh}!${rfc_l}$2:${rfc_l}${last_row},B{rr},"
                f"{qsh}!${col5_l}$2:${col5_l}${last_row},E{rr},"
                f"{qsh}!${uso_l}$2:${uso_l}${last_row},F{rr}"
            )
            ws_res.cell(row=rr, column=1, value=ej)
            ws_res.cell(row=rr, column=2, value=rfc)
            ws_res.cell(row=rr, column=3, value=nom)
            ws_res.cell(row=rr, column=4, value=f"=COUNTIFS({crit})").number_format = FMT_INT
            ws_res.cell(row=rr, column=5, value=col5_val)
            ws_res.cell(row=rr, column=6, value=uso)
            ws_res.cell(row=rr, column=7, value=f"=SUMIFS({qsh}!${sub_l}$2:${sub_l}${last_row},{crit})").number_format = fmt_acct
            ws_res.cell(
                row=rr, column=8,
                value=f"=SUMIFS({qsh}!${desc_l}$2:${desc_l}${last_row},{crit})" if desc_l else 0.0,
            ).number_format = fmt_acct
            ws_res.cell(row=rr, column=9, value=f"=SUMIFS({qsh}!${tras_l}$2:${tras_l}${last_row},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=10, value=f"=SUMIFS({qsh}!${ret_l}$2:${ret_l}${last_row},{crit})").number_format = fmt_acct
            ws_res.cell(row=rr, column=11, value=f"=SUMIFS({qsh}!${tot_l}$2:${tot_l}${last_row},{crit})").number_format = fmt_acct

            w_lines = max(1, math.ceil(len(str(col5_val)) / 24), math.ceil(len(str(uso)) / 24))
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
                c.number_format = fmt_acct
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws_res.row_dimensions[t_tot].height = 23
        curr_r = t_tot + 3

    if fac_emitidas:
        add_factura_summary_block(
            "Resumen de Facturas Emitidas (Ingresos)",
            fac_emitidas, "Facturas Emitidas", fac_emi_last, emi_cols,
            is_emi=True, total_label="Total Emitidas",
        )
    if fac_recibidas:
        add_factura_summary_block(
            "Resumen de Facturas Recibidas (Gastos / Deducciones)",
            fac_recibidas, rec_sheet_name, fac_rec_last, rec_cols,
            is_emi=False, total_label="Total Recibidas",
        )

    # Notas de Conciliación
    ws_res.cell(row=curr_r, column=1, value="Notas de Conciliación").font = FONT_SEC
    curr_r += 1
    notes: List[str] = []
    if nomina_recs:
        notes.append("• Los recibos de nómina se clasifican por Ejercicio y Mes de Fecha de Pago (criterio oficial del Visor de Nómina del SAT). Ver hojas 'Detalle Mensual Nómina' y 'UUIDs Nómina'.")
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

    if visor_reconciliation is not None:
        if visor_reconciliation["cuadrado"]:
            notes.append(f"• Conciliación contra Visor SAT: Cuadrada al 100% ({visor_reconciliation['matched_count']} UUIDs coincidentes, $0.00 de diferencia).")
        else:
            notes.append(
                f"• Conciliación contra Visor SAT: Con diferencias ({len(visor_reconciliation['missing_in_xml'])} faltante(s) en XML, "
                f"{len(visor_reconciliation['extra_in_xml'])} adicional(es) en XML). Ver hoja 'Conciliación Visor SAT'."
            )

    if alerts:
        high_c = sum(1 for a in alerts if a["Severidad"] == "Alto")
        med_c = sum(1 for a in alerts if a["Severidad"] == "Revisar")
        notes.append(
            f"• Revisión recomendada: se detectaron {len(alerts)} observación(es) ({high_c} prioridad alta, {med_c} por revisar). Ver pestaña 'Observaciones'."
        )
    else:
        notes.append("• Validación completa: todos los comprobantes cuadran aritméticamente y no se detectaron inconsistencias.")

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

    if opts.get("incluir_contabilidad_formal", True):
        ledger = accounting_ledger or generate_accounting_ledger(bundle, config=accounting_config)
        append_accounting_sheets(wb, ledger, decimals=int(opts["decimales"]))

    buf = io.BytesIO()
    wb.save(buf)
    xlsx_bytes = buf.getvalue()
    if output is not None:
        Path(output).write_bytes(xlsx_bytes)
    return xlsx_bytes


def build_firm_index_workbook(bundles: List[Dict[str, Any]], options: Optional[Dict[str, Any]] = None) -> bytes:
    """Build master index Excel (`00_Indice_General_Despacho.xlsx`) for multi-client batches."""
    opts = dict(DEFAULT_EXCEL_OPTIONS)
    if options:
        opts.update(options)
    fmt_acct = _acct_fmt(int(opts["decimales"]))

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
        "Nómina (Neto)", "Emitidos (Total)", "Recibidos (Total)", "Observaciones", "Archivo Excel Generado",
    ]
    _style_header_row(ws, 4, headers, height=28)

    for idx, b in enumerate(bundles, start=5):
        recs = b["records"]
        nom_neto = round(sum(r["total_mxn"] for r in recs if r["tipo"] == "N"), 2)
        emi_tot = round(sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Emitido"), 2)
        rec_tot = round(sum(r["total_mxn"] for r in recs if r["tipo"] in ("I", "E") and r["rol_contribuyente"] == "Recibido"), 2)
        fname = f"Papel_de_Trabajo_{b['rfc']}_{safe_filename_slug(b['nombre'])}.xlsx"

        vals = [
            b["rfc"], b["nombre"], b["tipo_persona"],
            ", ".join(str(y) for y in b.get("ejercicios", [])),
            b["total_cfdis"], nom_neto, emi_tot, rec_tot,
            len(b.get("alerts", [])), fname,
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
                c.number_format = fmt_acct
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
            c.number_format = fmt_acct
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[tot_r].height = 23
    ws.freeze_panes = "A5"
    _apply_widths(ws, {1: 16, 2: 34, 3: 16, 4: 15, 5: 12, 6: 16, 7: 16, 8: 16, 9: 15, 10: 44})
    _configure_print_landscape(ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_multi_client_zip(
    bundles: List[Dict[str, Any]],
    options: Optional[Dict[str, Any]] = None,
    reconciliations_by_rfc: Optional[Dict[str, Dict[str, Any]]] = None,
    accounting_config: Optional[AccountingConfig] = None,
) -> Tuple[bytes, List[Tuple[str, bytes]]]:
    """Generate 1 SAT-aligned Excel per taxpayer + master index packaged in a .zip."""
    per_client_files: List[Tuple[str, bytes]] = []
    rec_map = reconciliations_by_rfc or {}
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        index_bytes = build_firm_index_workbook(bundles, options=options)
        zf.writestr("00_Indice_General_Despacho.xlsx", index_bytes)
        for b in bundles:
            fname = f"Papel_de_Trabajo_{b['rfc']}_{safe_filename_slug(b['nombre'])}.xlsx"
            xbytes = build_taxpayer_workbook(
                b,
                options=options,
                visor_reconciliation=rec_map.get(b["rfc"]),
                accounting_config=accounting_config,
            )
            per_client_files.append((fname, xbytes))
            zf.writestr(fname, xbytes)
    return zip_buf.getvalue(), per_client_files
