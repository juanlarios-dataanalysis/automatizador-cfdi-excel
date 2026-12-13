"""
Professional Accounting Exporters for SAT Anexo 24 v1.3, CONTPAQi TXT,
CSV Journal Ledger, and Formula-Driven Excel Workbooks.

Pure-Python module with zero UI framework dependencies:
  1. `export_anexo24_xml_zip`: Official Mexican SAT Electronic Accounting v1.3
     XML package (CatalogoCuentas 1.3, BalanzaComprobacion 1.3, PolizasPeriodo 1.3)
     with exact SAT namespaces, XML escaping, and PLZ:CompNal UUID linkage.
  2. `export_contpaqi_txt`: Standard pipe-delimited CONTPAQi Contabilidad import
     layout (`P` header / `M` movements, hyphen-free account codes, UUID column).
  3. `export_policies_csv`: Clean UTF-8-BOM flat journal ledger for universal import.
  4. `append_accounting_sheets`: Appends 4 formula-driven executive sheets
     (Polizas Contables, Balanza de Comprobacion, Estado de Resultados, Catalogo Anexo 24)
     to an openpyxl Workbook using the sober executive accounting palette.
"""

from __future__ import annotations

import csv
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal
from typing import Any, Dict, List, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .accounting_policies import AccountingLedgerBundle, AccountingPolicy, TrialBalanceRow

# Official SAT Anexo 24 v1.3 XML Namespaces
NS_XSI = "http://www.w3.org/2001/XMLSchema-instance"
NS_CAT = "http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/CatalogoCuentas"
NS_BCE = "http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/BalanzaComprobacion"
NS_PLZ = "http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/PolizasPeriodo"

XSD_CAT = f"{NS_CAT} http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/CatalogoCuentas/CatalogoCuentas_1_3.xsd"
XSD_BCE = f"{NS_BCE} http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/BalanzaComprobacion/BalanzaComprobacion_1_3.xsd"
XSD_PLZ = f"{NS_PLZ} http://www.sat.gob.mx/esquemas/ContabilidadE/1_3/PolizasPeriodo/PolizasPeriodo_1_3.xsd"

UUID_STD_RE = re.compile(r"^[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}$")

# Shared executive Excel styling (matches excel_builder.py palette)
_HDR_FILL = PatternFill("solid", fgColor="1F3864")
_SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
_ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")
_TOT_FILL = PatternFill("solid", fgColor="EDF2F8")
_OK_FILL = PatternFill("solid", fgColor="ECFDF5")
_WARN_FILL = PatternFill("solid", fgColor="FEF3C7")

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F3864")
_FONT_SUB = Font(name="Calibri", size=10, color="4B5563")
_FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_DATA = Font(name="Calibri", size=10, color="111827")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="111827")
_FONT_OK = Font(name="Calibri", size=10, bold=True, color="065F46")
_FONT_WARN = Font(name="Calibri", size=10, bold=True, color="92400E")

_BORDER_CELL = Border(
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
    top=Side(style="thin", color="D9E1F2"),
    bottom=Side(style="thin", color="D9E1F2"),
)
_BORDER_TOTAL = Border(
    top=Side(style="thin", color="1F3864"),
    bottom=Side(style="double", color="1F3864"),
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
)


def _fmt_dec(val: Decimal) -> str:
    return f"{val:.2f}"


def _clean_text(text: str, max_len: int = 200) -> str:
    cleaned = re.sub(r"\s+", " ", str(text or "")).strip()
    return cleaned[:max_len]


def _serialize_xml(root: ET.Element) -> bytes:
    """Serialize ElementTree nicely indented with UTF-8 XML declaration."""
    ET.indent(root, space="  ")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


# ==============================================================================
# 1. OFFICIAL SAT ANEXO 24 v1.3 XML EXPORTERS
# ==============================================================================
def build_catalogo_cuentas_xml(
    ledger: AccountingLedgerBundle,
    year: int,
    month: int,
) -> bytes:
    """Generate official SAT `CatalogoCuentas` v1.3 XML (`RFCAAAAMMCT.xml`)."""
    root = ET.Element(
        "catalogocuentas:Catalogo",
        {
            "xmlns:catalogocuentas": NS_CAT,
            "xmlns:xsi": NS_XSI,
            "xsi:schemaLocation": XSD_CAT,
            "Version": "1.3",
            "RFC": ledger.rfc,
            "Mes": f"{month:02d}",
            "Anio": str(year),
        },
    )
    for acct in ledger.chart_of_accounts:
        attrs: Dict[str, str] = {
            "CodAgrup": acct.sat_group_code,
            "NumCta": acct.account_code,
            "Desc": _clean_text(acct.name, 400),
            "Nivel": str(acct.level),
            "Natur": acct.nature,
        }
        if acct.parent_code and acct.level > 1:
            attrs["SubCtaDe"] = acct.parent_code
        ET.SubElement(root, "catalogocuentas:Ctas", attrs)
    return _serialize_xml(root)


def build_balanza_comprobacion_xml(
    rfc: str,
    year: int,
    month: int,
    rows: List[TrialBalanceRow],
    tipo_envio: str = "N",
) -> bytes:
    """Generate official SAT `BalanzaComprobacion` v1.3 XML (`RFCAAAAMMBN.xml`)."""
    root = ET.Element(
        "BCE:Balanza",
        {
            "xmlns:BCE": NS_BCE,
            "xmlns:xsi": NS_XSI,
            "xsi:schemaLocation": XSD_BCE,
            "Version": "1.3",
            "RFC": rfc,
            "Mes": f"{month:02d}",
            "Anio": str(year),
            "TipoEnvio": tipo_envio,
        },
    )
    for row in rows:
        ET.SubElement(
            root,
            "BCE:Ctas",
            {
                "NumCta": row.account_code,
                "SaldoIni": _fmt_dec(row.initial_balance),
                "Debe": _fmt_dec(row.debits),
                "Haber": _fmt_dec(row.credits),
                "SaldoFin": _fmt_dec(row.final_balance),
            },
        )
    return _serialize_xml(root)


def build_polizas_periodo_xml(
    rfc: str,
    year: int,
    month: int,
    policies: List[AccountingPolicy],
    tipo_solicitud: str = "AF",
) -> bytes:
    """Generate official SAT `PolizasPeriodo` v1.3 XML (`RFCAAAAMMPL.xml`) with PLZ:CompNal."""
    root = ET.Element(
        "PLZ:Polizas",
        {
            "xmlns:PLZ": NS_PLZ,
            "xmlns:xsi": NS_XSI,
            "xsi:schemaLocation": XSD_PLZ,
            "Version": "1.3",
            "RFC": rfc,
            "Mes": f"{month:02d}",
            "Anio": str(year),
            "TipoSolicitud": tipo_solicitud,
        },
    )
    for pol in policies:
        p_el = ET.SubElement(
            root,
            "PLZ:Poliza",
            {
                "NumUnIdenPol": pol.policy_id,
                "Fecha": pol.date_iso,
                "Concepto": _clean_text(pol.concept, 300),
            },
        )
        for ln in pol.lines:
            t_el = ET.SubElement(
                p_el,
                "PLZ:Transaccion",
                {
                    "NumCta": ln.account_code,
                    "DesCta": _clean_text(ln.account_name, 200),
                    "Concepto": _clean_text(ln.concept, 200),
                    "Debe": _fmt_dec(ln.debit),
                    "Haber": _fmt_dec(ln.credit),
                },
            )
            uid = (ln.uuid_cfdi or "").strip().upper()
            cp_rfc = (ln.counterparty_rfc or "").strip().upper()
            if UUID_STD_RE.match(uid) and cp_rfc:
                ET.SubElement(
                    t_el,
                    "PLZ:CompNal",
                    {
                        "UUID_CFDI": uid,
                        "RFC": cp_rfc,
                        "MontoTotal": _fmt_dec(ln.cfdi_total),
                        "Moneda": "MXN",
                    },
                )
            if ln.payment_method_code and ln.payment_method_code != "99" and cp_rfc:
                amt = ln.debit if ln.debit > 0 else ln.credit
                if amt > 0:
                    ET.SubElement(
                        t_el,
                        "PLZ:OtrMetodoPago",
                        {
                            "MetPagoPol": ln.payment_method_code[:2].zfill(2),
                            "Fecha": pol.date_iso,
                            "Benef": _clean_text(pol.counterparty_name or cp_rfc, 300),
                            "RFC": cp_rfc,
                            "Monto": _fmt_dec(amt),
                            "Moneda": "MXN",
                        },
                    )
    return _serialize_xml(root)


def export_anexo24_xml_zip(ledger: AccountingLedgerBundle) -> bytes:
    """
    Package all official SAT Anexo 24 v1.3 XML files into a ready-to-validate ZIP archive:
      - `{RFC}{YYYY}{MM}CT.xml` (Catalogo de Cuentas v1.3 — first active period)
      - `{RFC}{YYYY}{MM}BN.xml` (Balanza de Comprobacion v1.3 — per active month)
      - `{RFC}{YYYY}{MM}PL.xml` (Polizas del Periodo v1.3 — per active month)
    """
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        if not ledger.months:
            return buf.getvalue()

        first_y, first_m = ledger.months[0]
        cat_name = f"{ledger.rfc}{first_y}{first_m:02d}CT.xml"
        zf.writestr(cat_name, build_catalogo_cuentas_xml(ledger, first_y, first_m))

        for y, m in ledger.months:
            bn_name = f"{ledger.rfc}{y}{m:02d}BN.xml"
            pl_name = f"{ledger.rfc}{y}{m:02d}PL.xml"
            m_tb = ledger.monthly_trial_balances.get((y, m), [])
            m_pols = [p for p in ledger.policies if p.year == y and p.month == m]
            zf.writestr(bn_name, build_balanza_comprobacion_xml(ledger.rfc, y, m, m_tb))
            zf.writestr(pl_name, build_polizas_periodo_xml(ledger.rfc, y, m, m_pols))

    return buf.getvalue()


# ==============================================================================
# 2. CONTPAQi CONTABILIDAD IMPORT LAYOUT (.TXT) & UNIVERSAL CSV
# ==============================================================================
def _contpaqi_account_code(code: str) -> str:
    """Strip punctuation so account codes match CONTPAQi Contabilidad raw numeric format."""
    return re.sub(r"[^0-9A-Za-z]", "", str(code or ""))


def export_contpaqi_txt(ledger: AccountingLedgerBundle) -> bytes:
    """
    Export accounting policies in standard pipe-delimited CONTPAQi Contabilidad layout:
      P|YYYYMMDD|TipoPol(1=Ing,2=Egr,3=Dia)|Folio|Clase|Concepto
      M|CuentaSinGuiones|Referencia|TipoMov(0=Cargo,1=Abono)|Importe|Concepto|UUID
    """
    out_lines: List[str] = []
    for pol in ledger.policies:
        dt_compact = pol.date_iso.replace("-", "")
        concept_clean = _clean_text(pol.concept, 100).replace("|", "/")
        out_lines.append(f"P|{dt_compact}|{pol.policy_type_code}|{pol.policy_number}|0|{concept_clean}")
        ref = (pol.uuid_cfdi[:10] if pol.uuid_cfdi else pol.policy_id[:10]).replace("|", "")
        for ln in pol.lines:
            cta = _contpaqi_account_code(ln.account_code)
            mov_concept = _clean_text(ln.concept, 100).replace("|", "/")
            if ln.debit > 0:
                out_lines.append(f"M|{cta}|{ref}|0|{_fmt_dec(ln.debit)}|{mov_concept}|{ln.uuid_cfdi}")
            if ln.credit > 0:
                out_lines.append(f"M|{cta}|{ref}|1|{_fmt_dec(ln.credit)}|{mov_concept}|{ln.uuid_cfdi}")
    return ("\r\n".join(out_lines) + ("\r\n" if out_lines else "")).encode("utf-8")


def export_policies_csv(ledger: AccountingLedgerBundle) -> bytes:
    """Export complete double-entry journal lines to UTF-8-BOM CSV for any ERP or BI tool."""
    sio = io.StringIO()
    writer = csv.writer(sio)
    writer.writerow([
        "Folio Póliza", "Fecha", "Tipo Póliza", "Método Pago", "Efecto CFDI",
        "Cuenta Contable", "Código Agrupador SAT", "Nombre de Cuenta",
        "Concepto", "RFC Contraparte", "Contraparte", "Folio Fiscal (UUID)",
        "Cargo (Debe)", "Abono (Haber)",
    ])
    for pol in ledger.policies:
        for ln in pol.lines:
            writer.writerow([
                pol.policy_id,
                pol.date_iso,
                pol.policy_type_label,
                pol.payment_method,
                pol.cfdi_effect,
                ln.account_code,
                ln.sat_group_code,
                ln.account_name,
                ln.concept,
                ln.counterparty_rfc,
                pol.counterparty_name,
                ln.uuid_cfdi,
                _fmt_dec(ln.debit),
                _fmt_dec(ln.credit),
            ])
    return sio.getvalue().encode("utf-8-sig")


# ==============================================================================
# 3. EXECUTIVE FORMULA-DRIVEN EXCEL SHEETS (POLIZAS, BALANZA, EDO. RESULTADOS, CATALOGO)
# ==============================================================================
def _acct_fmt(decimals: int) -> str:
    return '$#,##0;($#,##0);"-"' if decimals == 0 else '$#,##0.00;($#,##0.00);"-"'


def _configure_landscape(ws) -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _style_headers(ws, row_idx: int, headers: List[str], height: int = 28) -> None:
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=row_idx, column=ci, value=h)
        c.font = _FONT_HDR
        c.fill = _HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER_CELL
    ws.row_dimensions[row_idx].height = height


def append_accounting_sheets(
    wb: Workbook,
    ledger: AccountingLedgerBundle,
    decimals: int = 2,
) -> None:
    """
    Append 4 executive formal accounting sheets to an openpyxl Workbook:
      1. `Pólizas Contables`
      2. `Balanza de Comprobación`
      3. `Estado de Resultados`
      4. `Catálogo Anexo 24`
    """
    if not ledger.policies:
        return

    fmt_money = _acct_fmt(decimals)
    audit = ledger.audit_summary

    # ------------------------------------------------------------------
    # SHEET A: POLIZAS CONTABLES (DIARIO COMPLETO DE PARTIDA DOBLE)
    # ------------------------------------------------------------------
    ws_p = wb.create_sheet("Pólizas Contables")
    ws_p["A1"] = f"Pólizas Contables (Partida Doble · SAT Anexo 24) — {ledger.taxpayer_name}"
    ws_p["A1"].font = _FONT_TITLE
    ws_p.row_dimensions[1].height = 24
    ws_p["A2"] = (
        f"RFC: {ledger.rfc}  |  Total Pólizas: {audit['total_policies']} "
        f"(Ingresos: {audit['counts_by_type']['Ingreso']} · Egresos: {audit['counts_by_type']['Egreso']} · "
        f"Diario: {audit['counts_by_type']['Diario']})  |  Cuadre: "
        f"{'CUADRADO ($0.00)' if audit['all_balanced'] else 'REVISAR DIFERENCIA'}"
    )
    ws_p["A2"].font = _FONT_OK if audit["all_balanced"] else _FONT_WARN
    ws_p.row_dimensions[2].height = 18

    p_headers = [
        "Folio Póliza", "Fecha", "Tipo", "Método", "Cuenta", "Código SAT",
        "Nombre de Cuenta", "Concepto", "RFC Contraparte", "Folio Fiscal (UUID)",
        "Cargo (Debe)", "Abono (Haber)",
    ]
    _style_headers(ws_p, 4, p_headers)

    r_idx = 5
    for p_num, pol in enumerate(ledger.policies):
        alt_pol = (p_num % 2 == 1)
        for ln in pol.lines:
            vals = [
                pol.policy_id,
                pol.date_iso,
                pol.policy_type_label,
                pol.payment_method,
                ln.account_code,
                ln.sat_group_code,
                ln.account_name,
                ln.concept,
                ln.counterparty_rfc,
                ln.uuid_cfdi,
                float(ln.debit),
                float(ln.credit),
            ]
            ws_p.row_dimensions[r_idx].height = 20
            for ci, val in enumerate(vals, start=1):
                c = ws_p.cell(row=r_idx, column=ci, value=val)
                c.font = _FONT_DATA
                c.border = _BORDER_CELL
                if alt_pol:
                    c.fill = _ZEBRA_FILL
                if ci in (1, 2, 3, 4, 5, 6, 9):
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif ci in (11, 12):
                    c.number_format = fmt_money
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")
            r_idx += 1

    last_p = r_idx - 1
    tot_p = r_idx
    ws_p.cell(row=tot_p, column=1, value="SUMAS IGUALES")
    ws_p.cell(row=tot_p, column=10, value="Verificación Debe - Haber:")
    for ci in range(1, 13):
        c = ws_p.cell(row=tot_p, column=ci)
        c.fill = _TOT_FILL
        c.border = _BORDER_TOTAL
        c.font = _FONT_BOLD
    c_deb = ws_p.cell(row=tot_p, column=11, value=f"=SUM(K5:K{last_p})")
    c_cre = ws_p.cell(row=tot_p, column=12, value=f"=SUM(L5:L{last_p})")
    c_deb.number_format = fmt_money
    c_cre.number_format = fmt_money
    c_deb.alignment = Alignment(horizontal="right", vertical="center")
    c_cre.alignment = Alignment(horizontal="right", vertical="center")
    ws_p.row_dimensions[tot_p].height = 24

    diff_r = tot_p + 1
    ws_p.cell(row=diff_r, column=10, value="Diferencia (Debe - Haber):").font = _FONT_BOLD
    c_diff = ws_p.cell(row=diff_r, column=11, value=f"=ROUND(K{tot_p}-L{tot_p},2)")
    c_diff.number_format = fmt_money
    c_diff.font = _FONT_OK
    c_diff.fill = _OK_FILL
    c_diff.border = _BORDER_CELL
    c_diff.alignment = Alignment(horizontal="right", vertical="center")
    ws_p.freeze_panes = "A5"
    for ci, w in {1: 18, 2: 12, 3: 10, 4: 10, 5: 13, 6: 11, 7: 34, 8: 40, 9: 16, 10: 38, 11: 16, 12: 16}.items():
        ws_p.column_dimensions[get_column_letter(ci)].width = w
    _configure_landscape(ws_p)

    # ------------------------------------------------------------------
    # SHEET B: BALANZA DE COMPROBACION
    # ------------------------------------------------------------------
    ws_b = wb.create_sheet("Balanza de Comprobación")
    ws_b["A1"] = f"Balanza de Comprobación (SAT Anexo 24) — {ledger.taxpayer_name}"
    ws_b["A1"].font = _FONT_TITLE
    ws_b.row_dimensions[1].height = 24
    ej_txt = ", ".join(str(y) for y in ledger.years) if ledger.years else "N/D"
    ws_b["A2"] = f"RFC: {ledger.rfc}  |  Ejercicios: {ej_txt}  |  Cuentas con movimiento: {len(ledger.trial_balance)}"
    ws_b["A2"].font = _FONT_SUB
    ws_b.row_dimensions[2].height = 18

    b_headers = [
        "Cuenta", "Código SAT", "Nombre de Cuenta", "Rubro", "Naturaleza",
        "Saldo Inicial", "Cargos (Debe)", "Abonos (Haber)", "Saldo Final",
    ]
    _style_headers(ws_b, 4, b_headers)

    for idx, row in enumerate(ledger.trial_balance, start=5):
        ws_b.row_dimensions[idx].height = 20
        zebra = (idx % 2 == 0)
        vals = [
            row.account_code,
            row.sat_group_code,
            row.name,
            row.group,
            "Deudora (D)" if row.nature == "D" else "Acreedora (A)",
            float(row.initial_balance),
            float(row.debits),
            float(row.credits),
            f"=IF(LEFT(E{idx},1)=\"D\",F{idx}+G{idx}-H{idx},F{idx}+H{idx}-G{idx})",
        ]
        for ci, val in enumerate(vals, start=1):
            c = ws_b.cell(row=idx, column=ci, value=val)
            c.font = _FONT_DATA
            c.border = _BORDER_CELL
            if zebra:
                c.fill = _ZEBRA_FILL
            if ci in (1, 2, 4, 5):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci in (6, 7, 8, 9):
                c.number_format = fmt_money
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    last_b = 4 + len(ledger.trial_balance)
    tot_b = last_b + 1
    ws_b.cell(row=tot_b, column=1, value="SUMAS IGUALES")
    for ci in range(1, 10):
        c = ws_b.cell(row=tot_b, column=ci)
        c.fill = _TOT_FILL
        c.border = _BORDER_TOTAL
        c.font = _FONT_BOLD
    for ci, col_l in ((6, "F"), (7, "G"), (8, "H")):
        c = ws_b.cell(row=tot_b, column=ci, value=f"=SUM({col_l}5:{col_l}{last_b})")
        c.number_format = fmt_money
        c.alignment = Alignment(horizontal="right", vertical="center")
    c_chk = ws_b.cell(row=tot_b, column=9, value=f"=ROUND(G{tot_b}-H{tot_b},2)")
    c_chk.number_format = fmt_money
    c_chk.fill = _OK_FILL
    c_chk.font = _FONT_OK
    c_chk.alignment = Alignment(horizontal="right", vertical="center")
    ws_b.row_dimensions[tot_b].height = 24
    ws_b.freeze_panes = "A5"
    for ci, w in {1: 15, 2: 12, 3: 42, 4: 13, 5: 15, 6: 16, 7: 16, 8: 16, 9: 16}.items():
        ws_b.column_dimensions[get_column_letter(ci)].width = w
    _configure_landscape(ws_b)

    # ------------------------------------------------------------------
    # SHEET C: ESTADO DE RESULTADOS PRELIMINAR
    # ------------------------------------------------------------------
    ws_e = wb.create_sheet("Estado de Resultados")
    ws_e["A1"] = f"Estado de Resultados Preliminar (Basado en CFDI) — {ledger.taxpayer_name}"
    ws_e["A1"].font = _FONT_TITLE
    ws_e.row_dimensions[1].height = 24
    ws_e["A2"] = f"RFC: {ledger.rfc}  |  Ejercicios: {ej_txt}  |  Cifras expresadas en MXN"
    ws_e["A2"].font = _FONT_SUB
    ws_e.row_dimensions[2].height = 18

    _style_headers(ws_e, 4, ["Rubro Contable", "Referencia SAT", "Importe (MXN)"])
    inc = ledger.income_statement
    er_rows = [
        ("Ingresos Brutos (Ventas / Servicios / Nómina)", "401.xx", float(inc.gross_revenue), False),
        ("(-) Devoluciones, Descuentos y Bonificaciones sobre Ventas", "402.xx", float(inc.sales_returns_discounts), False),
        ("(=) Ingresos Netos", "401 - 402", "=C5-C6", True),
        ("(-) Costo de Ventas y Compras Netas", "501 - 503", float(inc.cost_of_sales), False),
        ("(=) Utilidad Bruta", "Margen Bruto", "=C7-C8", True),
        ("(-) Gastos Generales de Operación (incluye Nómina)", "601.xx", float(inc.operating_expenses), False),
        ("     de los cuales: Nómina, Aguinaldo, Prima y PTU", "601.01–12", float(inc.payroll_expenses), False),
        ("(=) Utilidad (o Pérdida) de Operación", "EBIT", "=C9-C10", True),
        ("(+) Productos Financieros", "702.xx", float(inc.financing_income), False),
        ("(-) Gastos y Comisiones Financieras", "701.xx", float(inc.financing_expenses), False),
        ("(=) Resultado Antes de Impuestos", "Utilidad Preliminar", "=C12+C13-C14", True),
    ]
    for offset, (lbl, ref, val, is_tot) in enumerate(er_rows, start=5):
        ws_e.row_dimensions[offset].height = 22 if is_tot else 20
        for ci, v in enumerate((lbl, ref, val), start=1):
            c = ws_e.cell(row=offset, column=ci, value=v)
            c.font = _FONT_BOLD if is_tot else _FONT_DATA
            c.border = _BORDER_TOTAL if is_tot else _BORDER_CELL
            if is_tot:
                c.fill = _TOT_FILL
            if ci == 2:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 3:
                c.number_format = fmt_money
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
    for ci, w in {1: 52, 2: 20, 3: 22}.items():
        ws_e.column_dimensions[get_column_letter(ci)].width = w
    _configure_landscape(ws_e)

    # ------------------------------------------------------------------
    # SHEET D: CATALOGO DE CUENTAS (ANEXO 24 SAT)
    # ------------------------------------------------------------------
    ws_c = wb.create_sheet("Catálogo Anexo 24")
    ws_c["A1"] = f"Catálogo de Cuentas Activas (Código Agrupador SAT) — {ledger.taxpayer_name}"
    ws_c["A1"].font = _FONT_TITLE
    ws_c.row_dimensions[1].height = 24
    ws_c["A2"] = f"RFC: {ledger.rfc}  |  Cuentas registradas: {len(ledger.chart_of_accounts)}"
    ws_c["A2"].font = _FONT_SUB
    ws_c.row_dimensions[2].height = 18

    _style_headers(ws_c, 4, ["Cuenta Contable", "Código Agrupador SAT", "Descripción", "Cuenta Padre", "Nivel", "Naturaleza", "Rubro"])
    for idx, acct in enumerate(ledger.chart_of_accounts, start=5):
        ws_c.row_dimensions[idx].height = 20
        zebra = (idx % 2 == 0)
        vals = [
            acct.account_code,
            acct.sat_group_code,
            acct.name,
            acct.parent_code or "—",
            acct.level,
            "Deudora (D)" if acct.nature == "D" else "Acreedora (A)",
            acct.group,
        ]
        for ci, val in enumerate(vals, start=1):
            c = ws_c.cell(row=idx, column=ci, value=val)
            c.font = _FONT_BOLD if acct.level == 1 else _FONT_DATA
            c.border = _BORDER_CELL
            if acct.level == 1:
                c.fill = _SUBHDR_FILL
            elif zebra:
                c.fill = _ZEBRA_FILL
            if ci in (1, 2, 4, 5, 6, 7):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
    ws_c.freeze_panes = "A5"
    for ci, w in {1: 18, 2: 20, 3: 48, 4: 15, 5: 9, 6: 15, 7: 14}.items():
        ws_c.column_dimensions[get_column_letter(ci)].width = w
    _configure_landscape(ws_c)


def build_standalone_accounting_workbook(
    ledger: AccountingLedgerBundle,
    decimals: int = 2,
) -> bytes:
    """Build a standalone Excel file containing exclusively the 4 formal accounting sheets."""
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True
    default_ws = wb.active
    append_accounting_sheets(wb, ledger, decimals=decimals)
    if len(wb.sheetnames) > 1 and default_ws in wb.worksheets:
        wb.remove(default_ws)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
