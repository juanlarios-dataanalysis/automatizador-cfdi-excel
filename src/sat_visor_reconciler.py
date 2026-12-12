"""
Deterministic 1-to-1 Reconciler against Official SAT Visor de Nómina Excel Exports.

Reads the official SAT Visor de Nómina `.xlsx` file (sheets `DetalleMensual` and `UUIDs`)
and compares it cent-by-cent and UUID-by-UUID against the user's parsed SAT XML batch:
  1. Missing UUIDs (present in SAT Visor but missing from uploaded XMLs).
  2. Extra UUIDs (present in uploaded XMLs but absent from SAT Visor).
  3. Monthly matrix comparison (`Enero`..`Diciembre` + `Total`) across key Visor rows:
     Comprobantes, Ingresos Sueldos, Exentos, Aguinaldo Exento, Prima Vacacional Exenta,
     PTU Exenta, and Impuesto Retenido (ISR).
"""

from __future__ import annotations

import io
import re
import unicodedata
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook

from .sat_catalogs import MESES_ES

UUID_RE = re.compile(r"^[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}$")

VISOR_ROW_KEYS: List[Tuple[str, str]] = [
    ("comprobantes", "Comprobantes recibidos"),
    ("total_ingresos", "Total de ingresos por sueldos y salarios"),
    ("total_exentos", "Total de ingresos exentos por sueldos y salarios"),
    ("aguinaldo_exento", "Aguinaldo exento"),
    ("prima_vac_exenta", "Prima vacacional exenta"),
    ("ptu_exenta", "PTU exenta"),
    ("total_isr", "Total del impuesto retenido"),
]


def _norm(text: Any) -> str:
    if text is None:
        return ""
    s = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.lower()).strip()


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val).replace("$", "").replace(",", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _parse_date_cell(val: Any) -> Optional[date]:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if not val:
        return None
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def parse_sat_visor_excel(xlsx_bytes: bytes) -> Dict[str, Any]:
    """Parse an official SAT Visor de Nómina Excel export (`DetalleMensual` + `UUIDs`)."""
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    sheet_map = {_norm(name): wb[name] for name in wb.sheetnames}

    ws_det = sheet_map.get("detallemensual") or sheet_map.get("detalle mensual")
    ws_uuids = sheet_map.get("uuids") or sheet_map.get("uuid")

    if ws_det is None and ws_uuids is None:
        raise ValueError(
            "El archivo Excel no coincide con el formato del Visor de Nómina del SAT "
            "(se esperan las hojas 'DetalleMensual' y/o 'UUIDs')."
        )

    metadata: Dict[str, Any] = {
        "ejercicio": None,
        "contribuyente_nombre": "",
        "contribuyente_rfc": "",
        "retenedor_nombre": "",
        "retenedor_rfc": "",
    }
    monthly_visor: Dict[str, Dict[int, float]] = {}

    # 1. Parse DetalleMensual
    if ws_det is not None:
        month_cols: Dict[int, int] = {}
        total_col: Optional[int] = None

        for r in range(1, min(15, ws_det.max_row + 1)):
            row_vals = [ws_det.cell(r, c).value for c in range(1, ws_det.max_column + 1)]
            row_joined = " ".join(str(v) for v in row_vals if v is not None)

            m_ej = re.search(r"ejercicio\s*:\s*(\d{4})", row_joined, flags=re.IGNORECASE)
            if m_ej:
                metadata["ejercicio"] = int(m_ej.group(1))

            # Detect contribuyente / retenedor RFCs on row 8 style layout
            for c_idx, val in enumerate(row_vals, start=1):
                nv = _norm(val)
                if nv == "rfc:" and c_idx < len(row_vals):
                    rfc_val = str(ws_det.cell(r, c_idx + 1).value or "").strip().upper()
                    if rfc_val:
                        if not metadata["contribuyente_rfc"]:
                            metadata["contribuyente_rfc"] = rfc_val
                        elif not metadata["retenedor_rfc"] and rfc_val != metadata["contribuyente_rfc"]:
                            metadata["retenedor_rfc"] = rfc_val
                elif nv == "nombre:" and c_idx < len(row_vals):
                    # First non-empty cell to the right of Nombre:
                    for offset in range(1, 5):
                        if c_idx + offset <= ws_det.max_column:
                            cand = ws_det.cell(r, c_idx + offset).value
                            if cand and _norm(cand) not in ("", "rfc:"):
                                if not metadata["contribuyente_nombre"]:
                                    metadata["contribuyente_nombre"] = str(cand).strip()
                                elif not metadata["retenedor_nombre"]:
                                    metadata["retenedor_nombre"] = str(cand).strip()
                                break

            # Detect month header row (Total | Enero | ... | Diciembre)
            for c_idx, val in enumerate(row_vals, start=1):
                nv = _norm(val)
                if nv == "total":
                    total_col = c_idx
                for m_num, m_name in MESES_ES.items():
                    if nv == _norm(m_name):
                        month_cols[m_num] = c_idx

        # Extract the official summary rows (first match per concept key wins — matches SAT bold summary rows)
        if month_cols:
            target_norms = {k: _norm(lbl) for k, lbl in VISOR_ROW_KEYS}
            for r in range(1, ws_det.max_row + 1):
                # Concept label usually sits in col B or C
                label_cell = None
                sign_cell = _norm(ws_det.cell(r, 2).value)
                for col_try in (3, 2, 1):
                    v = ws_det.cell(r, col_try).value
                    if v and _norm(v) not in ("", "(-)", "(+)"):
                        label_cell = _norm(v)
                        break
                if not label_cell or sign_cell in ("(-)", "(+)"):
                    continue

                for key, tnorm in target_norms.items():
                    if key in monthly_visor:
                        continue
                    if label_cell == tnorm:
                        vals_by_month: Dict[int, float] = {}
                        for m_num, c_idx in month_cols.items():
                            vals_by_month[m_num] = round(_to_float(ws_det.cell(r, c_idx).value), 2)
                        vals_by_month[0] = (
                            round(_to_float(ws_det.cell(r, total_col).value), 2)
                            if total_col
                            else round(sum(vals_by_month.values()), 2)
                        )
                        monthly_visor[key] = vals_by_month

    # 2. Parse UUIDs sheet
    visor_uuids: Dict[str, Dict[str, Any]] = {}
    if ws_uuids is not None:
        # Detect header row dynamically
        hdr_row = None
        col_map: Dict[str, int] = {}
        for r in range(1, min(15, ws_uuids.max_row + 1)):
            for c in range(1, ws_uuids.max_column + 1):
                nv = _norm(ws_uuids.cell(r, c).value)
                if nv == "uuid":
                    hdr_row = r
                    break
            if hdr_row:
                for c in range(1, ws_uuids.max_column + 1):
                    nv = _norm(ws_uuids.cell(r, c).value)
                    if nv:
                        col_map[nv] = c
                break

        start_r = (hdr_row + 1) if hdr_row else 1
        for r in range(start_r, ws_uuids.max_row + 1):
            uuid_val = ""
            if "uuid" in col_map:
                uuid_val = str(ws_uuids.cell(r, col_map["uuid"]).value or "").strip().upper()
            else:
                for c in range(1, min(6, ws_uuids.max_column + 1)):
                    cand = str(ws_uuids.cell(r, c).value or "").strip().upper()
                    if UUID_RE.match(cand):
                        uuid_val = cand
                        break
            if not uuid_val or not UUID_RE.match(uuid_val):
                continue

            ej_val = ws_uuids.cell(r, col_map["ejercicio"]).value if "ejercicio" in col_map else None
            if ej_val and metadata["ejercicio"] is None:
                try:
                    metadata["ejercicio"] = int(ej_val)
                except (TypeError, ValueError):
                    pass

            visor_uuids[uuid_val] = {
                "UUID": uuid_val,
                "Versión Nómina": str(ws_uuids.cell(r, col_map["version nomina"]).value or "") if "version nomina" in col_map else "",
                "Fecha Emisión": _parse_date_cell(ws_uuids.cell(r, col_map["fecha emision"]).value) if "fecha emision" in col_map else None,
                "Fecha Pago": _parse_date_cell(ws_uuids.cell(r, col_map["fecha pago"]).value) if "fecha pago" in col_map else None,
                "Fecha Inicial Pago": _parse_date_cell(ws_uuids.cell(r, col_map["fecha inicial pago"]).value) if "fecha inicial pago" in col_map else None,
                "Fecha Final Pago": _parse_date_cell(ws_uuids.cell(r, col_map["fecha final pago"]).value) if "fecha final pago" in col_map else None,
                "Ejercicio": ej_val,
                "Periodo": str(ws_uuids.cell(r, col_map["periodo"]).value or "") if "periodo" in col_map else "",
                "Error de Timbrado": str(ws_uuids.cell(r, col_map["error de timbrado"]).value or "NO") if "error de timbrado" in col_map else "NO",
            }

    return {
        "metadata": metadata,
        "monthly_visor": monthly_visor,
        "visor_uuids": visor_uuids,
    }


def compute_xml_nomina_monthly(nomina_records: List[Dict[str, Any]]) -> Dict[str, Dict[int, float]]:
    """Compute the exact SAT Visor de Nómina 12-month matrix from parsed XML records."""
    res: Dict[str, Dict[int, float]] = {k: {m: 0.0 for m in range(0, 13)} for k, _ in VISOR_ROW_KEYS}

    for r in nomina_records:
        m = r.get("mes_num")
        if not m or m < 1 or m > 12:
            continue
        ing = round(r["perc_grav"] + r["perc_exen"] - r.get("nom_ajustes_sueldos", 0.0), 2)
        exen = round(r["perc_exen"] - r.get("nom_ajustes_exentos", 0.0), 2)
        agui = round(r.get("nom_aguinaldo_exento", 0.0) - r.get("nom_ajuste_aguinaldo_exento", 0.0), 2)
        pvac = round(r.get("nom_prima_vac_exenta", 0.0) - r.get("nom_ajuste_prima_vac_exenta", 0.0), 2)
        ptu = round(r.get("nom_ptu_exenta", 0.0) - r.get("nom_ajuste_ptu_exenta", 0.0), 2)
        isr = round(
            r["ded_isr"]
            - r.get("nom_ajuste_isr", 0.0)
            + r.get("nom_isr_ej_anterior", 0.0)
            - r.get("nom_comp_saldo_favor", 0.0)
            - r.get("nom_reintegro_isr_ant", 0.0),
            2,
        )

        res["comprobantes"][m] += 1
        res["total_ingresos"][m] = round(res["total_ingresos"][m] + ing, 2)
        res["total_exentos"][m] = round(res["total_exentos"][m] + exen, 2)
        res["aguinaldo_exento"][m] = round(res["aguinaldo_exento"][m] + agui, 2)
        res["prima_vac_exenta"][m] = round(res["prima_vac_exenta"][m] + pvac, 2)
        res["ptu_exenta"][m] = round(res["ptu_exenta"][m] + ptu, 2)
        res["total_isr"][m] = round(res["total_isr"][m] + isr, 2)

    for k in res:
        res[k][0] = round(sum(res[k][m] for m in range(1, 13)), 2)
    return res


def reconcile_against_sat_visor(
    bundle: Dict[str, Any],
    visor_data: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Reconcile a taxpayer bundle's payroll XMLs against a parsed official SAT Visor Excel.
    Automatically scopes XMLs to matching (Ejercicio, Retenedor RFC) when present in Visor.
    """
    meta = visor_data["metadata"]
    visor_uuids = visor_data["visor_uuids"]
    monthly_visor = visor_data["monthly_visor"]

    all_nom = [r for r in bundle["records"] if r["tipo"] == "N"]
    scoped_nom = list(all_nom)

    if meta.get("ejercicio"):
        scoped_nom = [r for r in scoped_nom if r.get("ejercicio") == meta["ejercicio"]]
    if meta.get("retenedor_rfc"):
        ret_rfc = meta["retenedor_rfc"]
        scoped_by_ret = [
            r for r in scoped_nom
            if r["emisor_rfc"] == ret_rfc or r["receptor_rfc"] == ret_rfc
        ]
        if scoped_by_ret:
            scoped_nom = scoped_by_ret

    xml_by_uuid = {r["uuid"]: r for r in scoped_nom}
    xml_set = set(xml_by_uuid.keys())
    visor_set = set(visor_uuids.keys())

    matched_uuids = sorted(xml_set & visor_set)
    missing_in_xml = [visor_uuids[u] for u in sorted(visor_set - xml_set)]
    extra_in_xml = [
        {
            "UUID": u,
            "Fecha Emisión": xml_by_uuid[u]["fecha_emision"],
            "Fecha Pago": xml_by_uuid[u]["fecha_pago"],
            "Ejercicio": xml_by_uuid[u]["ejercicio"],
            "Periodo": xml_by_uuid[u]["periodo_mes"],
            "Emisor": xml_by_uuid[u].get("emisor_canon", xml_by_uuid[u]["emisor_nombre"]),
            "Neto Pagado": xml_by_uuid[u]["total"],
            "Motivo Probable": "No figura en el Excel del Visor (posible cancelado, otro patrón o ejercicio)",
        }
        for u in sorted(xml_set - visor_set)
    ]

    xml_monthly = compute_xml_nomina_monthly(scoped_nom)
    monthly_diffs: List[Dict[str, Any]] = []
    has_numeric_diff = False

    for key, label in VISOR_ROW_KEYS:
        v_row = monthly_visor.get(key)
        x_row = xml_monthly[key]
        if v_row is None:
            continue
        diff_row: Dict[str, Any] = {
            "Concepto": label,
            "Tus XMLs (Total)": x_row[0],
            "Visor SAT (Total)": v_row[0],
            "Diferencia Total": round(x_row[0] - v_row[0], 2),
        }
        if abs(diff_row["Diferencia Total"]) > 0.02:
            has_numeric_diff = True
        for m in range(1, 13):
            d_m = round(x_row[m] - v_row.get(m, 0.0), 2)
            diff_row[MESES_ES[m]] = d_m
            if abs(d_m) > 0.02:
                has_numeric_diff = True
        monthly_diffs.append(diff_row)

    cuadrado = (len(missing_in_xml) == 0 and len(extra_in_xml) == 0 and not has_numeric_diff)

    return {
        "metadata": meta,
        "cuadrado": cuadrado,
        "scoped_xml_count": len(scoped_nom),
        "visor_uuid_count": len(visor_uuids),
        "matched_count": len(matched_uuids),
        "missing_in_xml": missing_in_xml,
        "extra_in_xml": extra_in_xml,
        "monthly_diffs": monthly_diffs,
        "xml_monthly": xml_monthly,
        "visor_monthly": monthly_visor,
    }
