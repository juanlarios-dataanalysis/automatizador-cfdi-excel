"""
SAT CFDI 3.3 & 4.0 XML Parser + Multi-Taxpayer Auto-Splitter.

Supports:
  - Single .xml, folder (recursive), .zip (nested ZIPs), and raw in-memory byte uploads.
  - All SAT CFDI types: Ingreso (I), Egreso (E), Nómina 1.2 (N), Pagos 1.0/2.0 REP (P), Traslado (T).
  - Automatic detection of single vs. multiple taxpayers (Personas Físicas & Personas Morales)
    using a deterministic weighted hitting-set algorithm over the Emisor/Receptor transaction graph.
"""

from __future__ import annotations

import hashlib
import io
import os
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

from .sat_catalogs import (
    EFECTO_SAT,
    FORMA_PAGO_SAT,
    GENERIC_RFCS,
    REGIMEN_FISCAL_SAT,
    REGIMEN_NOMINA_SAT,
    TIPO_NOMINA_SAT,
    USO_CFDI_SAT,
    classify_rfc_person_type,
)


def split_tag(tag: str) -> Tuple[str, str]:
    if "}" in tag:
        ns, local = tag[1:].split("}", 1)
        return ns, local
    return "", tag


def safe_float(val: Any) -> float:
    try:
        return float(val) if (val is not None and val != "") else 0.0
    except (TypeError, ValueError):
        return 0.0


def parse_iso_date(val: str) -> Optional[date]:
    if not val:
        return None
    try:
        return datetime.strptime(val[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def _extract_zip_bytes(zbytes: bytes, out: List[Tuple[str, bytes]]) -> None:
    with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            base = os.path.basename(info.filename)
            if base.startswith("._") or "__MACOSX" in info.filename:
                continue
            low = base.lower()
            if low.endswith(".xml"):
                out.append((base, zf.read(info)))
            elif low.endswith(".zip"):
                _extract_zip_bytes(zf.read(info), out)


def iter_xml_sources(input_path: Path) -> List[Tuple[str, bytes]]:
    """Read XML payloads from a single .xml, .zip (nested supported), or directory."""
    results: List[Tuple[str, bytes]] = []
    if input_path.is_file():
        low = input_path.name.lower()
        if low.endswith(".xml"):
            results.append((input_path.name, input_path.read_bytes()))
        elif low.endswith(".zip"):
            _extract_zip_bytes(input_path.read_bytes(), results)
        else:
            raise ValueError(f"Formato no soportado: {input_path.name}")
    elif input_path.is_dir():
        for p in sorted(input_path.rglob("*")):
            if not p.is_file() or p.name.startswith("._") or "__MACOSX" in str(p):
                continue
            low = p.name.lower()
            if low.endswith(".xml"):
                results.append((p.name, p.read_bytes()))
            elif low.endswith(".zip"):
                _extract_zip_bytes(p.read_bytes(), results)
    else:
        raise FileNotFoundError(f"Ruta no encontrada: {input_path}")
    return results


def iter_xml_from_uploads(files: Iterable[Tuple[str, bytes]]) -> List[Tuple[str, bytes]]:
    """Extract XML payloads from uploaded (filename, bytes) tuples (supports .xml and .zip)."""
    results: List[Tuple[str, bytes]] = []
    for fname, raw in files:
        base = os.path.basename(fname)
        if base.startswith("._") or "__MACOSX" in fname:
            continue
        low = base.lower()
        if low.endswith(".xml"):
            results.append((base, raw))
        elif low.endswith(".zip"):
            _extract_zip_bytes(raw, results)
    return results


def parse_cfdi(filename: str, xml_bytes: bytes) -> Dict[str, Any]:
    """Parse a single SAT CFDI 3.3 or 4.0 XML into a structured dictionary."""
    root = ET.fromstring(xml_bytes)
    _, root_local = split_tag(root.tag)
    if root_local != "Comprobante":
        raise ValueError(f"El archivo no es un CFDI válido (<{root_local}>)")

    a = root.attrib
    version = a.get("Version", a.get("version", "")).strip()
    tipo = a.get("TipoDeComprobante", "").strip().upper()
    if not tipo:
        raise ValueError("El XML no especifica TipoDeComprobante (posible plantilla vacía)")

    serie = a.get("Serie", "").strip()
    folio = a.get("Folio", "").strip()
    fecha_emision = parse_iso_date(a.get("Fecha", ""))
    subtotal = safe_float(a.get("SubTotal"))
    descuento = safe_float(a.get("Descuento"))
    total = safe_float(a.get("Total"))
    moneda = a.get("Moneda", "MXN").strip() or "MXN"
    tipo_cambio = safe_float(a.get("TipoCambio")) or 1.0
    forma_pago_cod = a.get("FormaPago", "").strip()
    metodo_pago = a.get("MetodoPago", "").strip().upper()

    emisor_rfc = emisor_nombre = emisor_regimen = ""
    receptor_rfc = receptor_nombre = receptor_regimen = uso_cfdi_cod = ""
    imp_trasladados = imp_retenidos = 0.0
    iva_trasladado = isr_retenido_fac = iva_retenido_fac = 0.0

    concepto_descs: List[str] = []
    claves_prod_serv: List[str] = []
    conceptos_detalle: List[Dict[str, Any]] = []

    for child in root:
        _, local = split_tag(child.tag)
        ca = child.attrib
        if local == "Emisor":
            emisor_rfc = ca.get("Rfc", "").strip().upper()
            emisor_nombre = ca.get("Nombre", "").strip()
            emisor_regimen = ca.get("RegimenFiscal", "").strip()
        elif local == "Receptor":
            receptor_rfc = ca.get("Rfc", "").strip().upper()
            receptor_nombre = ca.get("Nombre", "").strip()
            receptor_regimen = ca.get("RegimenFiscalReceptor", "").strip()
            uso_cfdi_cod = ca.get("UsoCFDI", "").strip().upper()
        elif local == "Impuestos":
            imp_trasladados = safe_float(ca.get("TotalImpuestosTrasladados"))
            imp_retenidos = safe_float(ca.get("TotalImpuestosRetenidos"))
            for sub in child.iter():
                _, sl = split_tag(sub.tag)
                sa = sub.attrib
                if sl == "Traslado" and sa.get("Impuesto") == "002":
                    iva_trasladado += safe_float(sa.get("Importe"))
                elif sl == "Retencion":
                    if sa.get("Impuesto") == "001":
                        isr_retenido_fac += safe_float(sa.get("Importe"))
                    elif sa.get("Impuesto") == "002":
                        iva_retenido_fac += safe_float(sa.get("Importe"))
        elif local == "Conceptos":
            for conc in child:
                _, cl = split_tag(conc.tag)
                if cl == "Concepto":
                    c_at = conc.attrib
                    cps = c_at.get("ClaveProdServ", "").strip()
                    desc = c_at.get("Descripcion", "").strip()
                    if cps:
                        claves_prod_serv.append(cps)
                    if desc:
                        concepto_descs.append(desc)
                    conceptos_detalle.append({
                        "clave_prod_serv": cps,
                        "cantidad": safe_float(c_at.get("Cantidad")),
                        "clave_unidad": c_at.get("ClaveUnidad", "").strip(),
                        "descripcion": desc,
                        "valor_unitario": round(safe_float(c_at.get("ValorUnitario")), 2),
                        "importe": round(safe_float(c_at.get("Importe")), 2),
                        "descuento": round(safe_float(c_at.get("Descuento")), 2),
                    })

    # Complementos: TimbreFiscalDigital, Nómina 1.2, Pagos 1.0 / 2.0 (REP)
    uuid = ""
    fecha_timbrado: Optional[date] = None
    nom_fecha_pago: Optional[date] = None
    nom_ini_dt: Optional[date] = None
    nom_fin_dt: Optional[date] = None
    nom_tipo = nom_regimen = ""
    nom_dias = 0.0
    perc_grav = perc_exen = otros_pagos = 0.0
    ded_isr = ded_imss = ded_otras = 0.0
    desglose_nomina: List[Dict[str, Any]] = []

    pagos_rep: List[Dict[str, Any]] = []
    monto_total_pagos_rep = 0.0

    for elem in root.iter():
        ns, local = split_tag(elem.tag)
        ns_low = ns.lower()
        ea = elem.attrib
        if local == "TimbreFiscalDigital":
            uuid = ea.get("UUID", "").strip().upper()
            fecha_timbrado = parse_iso_date(ea.get("FechaTimbrado", ""))
        elif local == "Nomina" and "nomina" in ns_low:
            nom_fecha_pago = parse_iso_date(ea.get("FechaPago", ""))
            nom_ini_dt = parse_iso_date(ea.get("FechaInicialPago", ""))
            nom_fin_dt = parse_iso_date(ea.get("FechaFinalPago", ""))
            nom_tipo = TIPO_NOMINA_SAT.get(ea.get("TipoNomina", ""), ea.get("TipoNomina", ""))
            nom_dias = safe_float(ea.get("NumDiasPagados"))
        elif local == "Receptor" and "nomina" in ns_low:
            cod_reg = ea.get("TipoRegimen", "").strip()
            nom_regimen = REGIMEN_NOMINA_SAT.get(cod_reg, cod_reg)
        elif local == "Percepcion" and "nomina" in ns_low:
            g = safe_float(ea.get("ImporteGravado"))
            e = safe_float(ea.get("ImporteExento"))
            perc_grav += g
            perc_exen += e
            desglose_nomina.append({
                "Sección": "Percepción",
                "Clave SAT": ea.get("TipoPercepcion", "").strip(),
                "Concepto": ea.get("Concepto", "").strip(),
                "Gravado": round(g, 2),
                "Exento": round(e, 2),
                "Importe": round(g + e, 2),
            })
        elif local == "Deduccion" and "nomina" in ns_low:
            imp = safe_float(ea.get("Importe"))
            tded = ea.get("TipoDeduccion", "").strip()
            if tded == "002":
                ded_isr += imp
            elif tded == "001":
                ded_imss += imp
            else:
                ded_otras += imp
            desglose_nomina.append({
                "Sección": "Deducción",
                "Clave SAT": tded,
                "Concepto": ea.get("Concepto", "").strip(),
                "Gravado": 0.0,
                "Exento": 0.0,
                "Importe": round(imp, 2),
            })
        elif local == "OtroPago" and "nomina" in ns_low:
            imp = safe_float(ea.get("Importe"))
            otros_pagos += imp
            if imp > 0 or ea.get("TipoOtroPago", "").strip() != "002":
                desglose_nomina.append({
                    "Sección": "Otro Pago",
                    "Clave SAT": ea.get("TipoOtroPago", "").strip(),
                    "Concepto": ea.get("Concepto", "").strip(),
                    "Gravado": 0.0,
                    "Exento": round(imp, 2),
                    "Importe": round(imp, 2),
                })
        elif local == "Pago" and "pago" in ns_low:
            p_fecha = parse_iso_date(ea.get("FechaPago", ""))
            p_forma = ea.get("FormaDePagoP", "").strip()
            p_moneda = ea.get("MonedaP", "MXN").strip()
            p_monto = safe_float(ea.get("Monto"))
            monto_total_pagos_rep += p_monto
            found_dr = False
            for dr in elem:
                _, drl = split_tag(dr.tag)
                if drl == "DoctoRelacionado":
                    found_dr = True
                    da = dr.attrib
                    pagos_rep.append({
                        "fecha_pago": p_fecha,
                        "forma_pago_cod": p_forma,
                        "forma_pago": FORMA_PAGO_SAT.get(p_forma, p_forma),
                        "moneda": da.get("MonedaDR", p_moneda),
                        "id_documento": da.get("IdDocumento", "").strip().upper(),
                        "parcialidad": int(safe_float(da.get("NumParcialidad")) or 1),
                        "saldo_anterior": round(safe_float(da.get("ImpSaldoAnt")), 2),
                        "imp_pagado": round(safe_float(da.get("ImpPagado")), 2),
                        "saldo_insoluto": round(safe_float(da.get("ImpSaldoInsoluto")), 2),
                    })
            if not found_dr:
                pagos_rep.append({
                    "fecha_pago": p_fecha,
                    "forma_pago_cod": p_forma,
                    "forma_pago": FORMA_PAGO_SAT.get(p_forma, p_forma),
                    "moneda": p_moneda,
                    "id_documento": "",
                    "parcialidad": 1,
                    "saldo_anterior": round(p_monto, 2),
                    "imp_pagado": round(p_monto, 2),
                    "saldo_insoluto": 0.0,
                })

    if not uuid:
        # Deterministic fallback ID for unsigned public PAC sample XMLs
        digest = hashlib.sha1(xml_bytes).hexdigest()[:16].upper()
        uuid = f"SIN-TIMBRE-{digest}"

    periodo_str = (
        f"{nom_ini_dt.strftime('%d/%m/%Y')} al {nom_fin_dt.strftime('%d/%m/%Y')}"
        if (nom_ini_dt and nom_fin_dt)
        else ""
    )

    total_mxn = round(total * tipo_cambio, 2) if moneda != "MXN" and tipo_cambio > 0 else round(total, 2)

    return {
        "archivo": filename,
        "version": version,
        "uuid": uuid,
        "tipo": tipo,
        "efecto": EFECTO_SAT.get(tipo, tipo),
        "serie": serie,
        "folio": folio,
        "fecha_emision": fecha_emision,
        "fecha_timbrado": fecha_timbrado,
        "fecha_pago": nom_fecha_pago,
        "periodo": periodo_str,
        "dias": nom_dias,
        "emisor_rfc": emisor_rfc,
        "emisor_nombre": emisor_nombre or emisor_rfc,
        "emisor_regimen": REGIMEN_FISCAL_SAT.get(emisor_regimen, emisor_regimen),
        "receptor_rfc": receptor_rfc,
        "receptor_nombre": receptor_nombre or receptor_rfc,
        "receptor_regimen": REGIMEN_FISCAL_SAT.get(receptor_regimen, receptor_regimen),
        "regimen_nomina": nom_regimen,
        "tipo_nomina": nom_tipo,
        "uso_cfdi_cod": uso_cfdi_cod,
        "uso_cfdi": USO_CFDI_SAT.get(uso_cfdi_cod, uso_cfdi_cod),
        "metodo_pago": metodo_pago,
        "forma_pago_cod": forma_pago_cod,
        "forma_pago": FORMA_PAGO_SAT.get(forma_pago_cod, forma_pago_cod),
        "moneda": moneda,
        "tipo_cambio": tipo_cambio,
        "claves_prod_serv": claves_prod_serv,
        "clave_prod_serv_principal": claves_prod_serv[0] if claves_prod_serv else "",
        "conceptos": " | ".join(concepto_descs),
        "conceptos_detalle": conceptos_detalle,
        "subtotal": round(subtotal, 2),
        "descuento": round(descuento, 2),
        "imp_trasladados": round(imp_trasladados, 2),
        "iva_trasladado": round(iva_trasladado, 2),
        "imp_retenidos": round(imp_retenidos, 2),
        "isr_retenido_fac": round(isr_retenido_fac, 2),
        "iva_retenido_fac": round(iva_retenido_fac, 2),
        "total": round(total, 2),
        "total_mxn": total_mxn,
        "perc_grav": round(perc_grav, 2),
        "perc_exen": round(perc_exen, 2),
        "otros_pagos": round(otros_pagos, 2),
        "ded_isr": round(ded_isr, 2),
        "ded_imss": round(ded_imss, 2),
        "ded_otras": round(ded_otras, 2),
        "desglose": desglose_nomina,
        "pagos_rep": pagos_rep,
        "monto_total_pagos_rep": round(monto_total_pagos_rep, 2),
    }


def parse_batch(sources: List[Tuple[str, bytes]]) -> Tuple[List[Dict[str, Any]], List[Tuple[str, str]], int]:
    """Parse all XML sources, deduplicate by UUID, and return (records, errors, duplicate_count)."""
    records: List[Dict[str, Any]] = []
    seen_uuids: Set[str] = set()
    errors: List[Tuple[str, str]] = []
    duplicates = 0

    for fname, raw in sources:
        try:
            rec = parse_cfdi(fname, raw)
            if rec["uuid"] in seen_uuids:
                duplicates += 1
                continue
            seen_uuids.add(rec["uuid"])
            records.append(rec)
        except Exception as exc:
            errors.append((fname, str(exc)))

    # Canonicalize company/person names by RFC (latest emission date wins)
    sorted_by_dt = sorted(records, key=lambda r: r["fecha_emision"] or date(1900, 1, 1))
    canon: Dict[str, str] = {}
    for r in sorted_by_dt:
        if r["emisor_rfc"] and r["emisor_nombre"]:
            canon[r["emisor_rfc"]] = r["emisor_nombre"]
        if r["receptor_rfc"] and r["receptor_nombre"]:
            canon[r["receptor_rfc"]] = r["receptor_nombre"]
    for r in records:
        r["emisor_canon"] = canon.get(r["emisor_rfc"], r["emisor_nombre"])
        r["receptor_canon"] = canon.get(r["receptor_rfc"], r["receptor_nombre"])

    return records, errors, duplicates


def detect_and_split_taxpayers(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Autonomously detect whether a SAT batch belongs to 1 contribuyente or N contribuyentes
    (Personas Físicas y Personas Morales) and split into clean per-taxpayer bundles.

    Algorithm (Deterministic Weighted Minimum Hitting Set):
      1. Every CFDI connects Emisor_RFC <-> Receptor_RFC.
      2. A true taxpayer owner (Contribuyente) in a SAT Descarga Masiva acts as a hub
         covering multiple counterparties (and often appears as both Emisor and Receptor).
      3. Iteratively select the highest-coverage non-generic RFC until all CFDIs are covered.
      4. For every discovered owner RFC, attach all CFDIs touching that RFC and tag each
         CFDI's direction (`Emitido` vs. `Recibido`). If two clients in the same batch
         invoiced each other, the invoice legitimately appears as Emitido for one and
         Recibido for the other!
    """
    if not records:
        return []

    canonical_names: Dict[str, str] = {}
    for r in records:
        if r["emisor_rfc"]:
            canonical_names[r["emisor_rfc"]] = r.get("emisor_canon", r["emisor_nombre"])
        if r["receptor_rfc"]:
            canonical_names[r["receptor_rfc"]] = r.get("receptor_canon", r["receptor_nombre"])

    # Global role statistics to break ties smartly
    global_emisor_cnt: Dict[str, int] = defaultdict(int)
    global_receptor_cnt: Dict[str, int] = defaultdict(int)
    for r in records:
        if r["emisor_rfc"] and r["emisor_rfc"] not in GENERIC_RFCS:
            global_emisor_cnt[r["emisor_rfc"]] += 1
        if r["receptor_rfc"] and r["receptor_rfc"] not in GENERIC_RFCS:
            global_receptor_cnt[r["receptor_rfc"]] += 1

    uncovered: Set[int] = set(range(len(records)))
    owners: List[str] = []

    while uncovered:
        rfc_cover: Dict[str, Set[int]] = defaultdict(set)
        rfc_counterparties: Dict[str, Set[str]] = defaultdict(set)
        rfc_rec_votes: Dict[str, int] = defaultdict(int)

        for idx in uncovered:
            r = records[idx]
            em, rc = r["emisor_rfc"], r["receptor_rfc"]
            if em and em not in GENERIC_RFCS:
                rfc_cover[em].add(idx)
                if rc:
                    rfc_counterparties[em].add(rc)
            if rc and rc not in GENERIC_RFCS:
                rfc_cover[rc].add(idx)
                rfc_rec_votes[rc] += 1
                if em:
                    rfc_counterparties[rc].add(em)

        if not rfc_cover:
            break

        def score_candidate(rfc: str) -> Tuple[int, int, int, int, str]:
            cov = len(rfc_cover[rfc])
            uniq_cp = len(rfc_counterparties[rfc])
            both_sides = 1 if (global_emisor_cnt[rfc] > 0 and global_receptor_cnt[rfc] > 0) else 0
            rec_pref = rfc_rec_votes[rfc]
            return (cov, uniq_cp, both_sides, rec_pref, rfc)

        best_rfc = max(rfc_cover.keys(), key=score_candidate)
        owners.append(best_rfc)
        uncovered -= rfc_cover[best_rfc]

    # Build clean per-taxpayer bundles
    bundles: List[Dict[str, Any]] = []
    for owner_rfc in owners:
        owner_records: List[Dict[str, Any]] = []
        emitidos_cnt = 0
        recibidos_cnt = 0
        nomina_rec_cnt = 0
        nomina_emi_cnt = 0

        for r in records:
            is_emi = r["emisor_rfc"] == owner_rfc
            is_rec = r["receptor_rfc"] == owner_rfc
            if not (is_emi or is_rec):
                continue

            item = dict(r)
            if is_rec and not is_emi:
                item["rol_contribuyente"] = "Recibido"
                recibidos_cnt += 1
                if item["tipo"] == "N":
                    nomina_rec_cnt += 1
            elif is_emi and not is_rec:
                item["rol_contribuyente"] = "Emitido"
                emitidos_cnt += 1
                if item["tipo"] == "N":
                    nomina_emi_cnt += 1
            else:
                # Self-invoiced edge case
                item["rol_contribuyente"] = "Emitido"
                emitidos_cnt += 1
            owner_records.append(item)

        dates = [
            (x["fecha_pago"] if x["tipo"] == "N" and x["fecha_pago"] else x["fecha_emision"])
            for x in owner_records
            if (x["fecha_pago"] or x["fecha_emision"])
        ]
        ejercicios = sorted({d.year for d in dates if d})
        regimen = ""
        for x in owner_records:
            if x["rol_contribuyente"] == "Emitido" and x["emisor_regimen"]:
                regimen = x["emisor_regimen"]
                break
            if x["rol_contribuyente"] == "Recibido" and x["receptor_regimen"]:
                regimen = x["receptor_regimen"]
                break

        bundles.append({
            "rfc": owner_rfc,
            "nombre": canonical_names.get(owner_rfc, owner_rfc),
            "tipo_persona": classify_rfc_person_type(owner_rfc),
            "regimen_fiscal": regimen,
            "ejercicios": ejercicios,
            "total_cfdis": len(owner_records),
            "emitidos_count": emitidos_cnt,
            "recibidos_count": recibidos_cnt,
            "nomina_recibida_count": nomina_rec_cnt,
            "nomina_emitida_count": nomina_emi_cnt,
            "records": owner_records,
        })

    # Sort largest taxpayers first
    bundles.sort(key=lambda b: (-b["total_cfdis"], b["rfc"]))
    return bundles
