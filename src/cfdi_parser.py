"""
SAT CFDI 3.3 & 4.0 XML Parser + Multi-Taxpayer Auto-Splitter.

Extracts complete SAT Anexo 20 and Nómina 1.2 attributes aligned with all 4
official SAT Visores:
  1. Visor de Comprobantes de Nómina (Trabajador y Patrón) — exact adjustment keys,
     Aguinaldo/Prima Vacacional/PTU exentos, Subsidio causado/entregado, and UUID metadata.
  2. Visor de Facturas Emitidas y Recibidas — exact tax bases & amounts by rate
     (IVA 16%, IVA 8%, IVA 0%, Exento, IEPS, ISR Retenido, IVA Retenido, IEPS Retenido)
     plus CfdiRelacionados and PUE/PPD metadata.
  3. Visor de Deducciones Personales (Art. 151 LISR — D01 a D10).
  4. Complementos de Pago (REP 1.0 y 2.0) including proportional tax paid.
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
    DED_AJUSTES_SUELDOS_EXENTOS,
    DED_AJUSTES_SUELDOS_TODOS,
    EFECTO_SAT,
    FORMA_PAGO_SAT,
    GENERIC_RFCS,
    MESES_ES,
    REGIMEN_FISCAL_SAT,
    REGIMEN_NOMINA_SAT,
    TIPO_NOMINA_SAT,
    TIPO_RELACION_SAT,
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


def _accumulate_traslado(
    tax_acc: Dict[str, float],
    impuesto: str,
    tipo_factor: str,
    tasa: float,
    base: float,
    importe: float,
) -> None:
    tf = (tipo_factor or "").strip().lower()
    if impuesto == "002":  # IVA
        if tf == "exento":
            tax_acc["base_exenta"] += base
        elif abs(tasa - 0.16) < 0.005:
            tax_acc["base_iva_16"] += base
            tax_acc["iva_16"] += importe
        elif abs(tasa - 0.08) < 0.005:
            tax_acc["base_iva_8"] += base
            tax_acc["iva_8"] += importe
        elif abs(tasa) < 0.0001 and tf == "tasa":
            tax_acc["base_iva_0"] += base
        else:
            # Other IVA rate fallback
            tax_acc["iva_16"] += importe
            tax_acc["base_iva_16"] += base
    elif impuesto == "003":  # IEPS
        tax_acc["ieps_trasladado"] += importe


def parse_cfdi(filename: str, xml_bytes: bytes) -> Dict[str, Any]:
    """Parse a single SAT CFDI 3.3 or 4.0 XML into a complete structured record."""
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
    tipo_relacion_cod = ""
    uuids_relacionados: List[str] = []

    imp_trasladados = imp_retenidos = 0.0
    isr_retenido_fac = iva_retenido_fac = ieps_retenido_fac = 0.0

    concepto_descs: List[str] = []
    claves_prod_serv: List[str] = []
    conceptos_detalle: List[Dict[str, Any]] = []

    concept_tax_acc: Dict[str, float] = {
        "base_iva_16": 0.0,
        "iva_16": 0.0,
        "base_iva_8": 0.0,
        "iva_8": 0.0,
        "base_iva_0": 0.0,
        "base_exenta": 0.0,
        "ieps_trasladado": 0.0,
    }
    header_tax_acc: Dict[str, float] = dict(concept_tax_acc)
    saw_concept_traslado = False
    saw_header_traslado = False

    for child in root:
        _, local = split_tag(child.tag)
        ca = child.attrib
        if local == "CfdiRelacionados":
            tipo_relacion_cod = ca.get("TipoRelacion", "").strip()
            for rel in child:
                _, rl = split_tag(rel.tag)
                if rl == "CfdiRelacionado":
                    ru = rel.attrib.get("UUID", "").strip().upper()
                    if ru:
                        uuids_relacionados.append(ru)
        elif local == "Emisor":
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
                if sl == "Traslado":
                    saw_header_traslado = True
                    _accumulate_traslado(
                        header_tax_acc,
                        impuesto=sa.get("Impuesto", "").strip(),
                        tipo_factor=sa.get("TipoFactor", "Tasa"),
                        tasa=safe_float(sa.get("TasaOCuota")),
                        base=safe_float(sa.get("Base")),
                        importe=safe_float(sa.get("Importe")),
                    )
                elif sl == "Retencion":
                    imp_cod = sa.get("Impuesto", "").strip()
                    val = safe_float(sa.get("Importe"))
                    if imp_cod == "001":
                        isr_retenido_fac += val
                    elif imp_cod == "002":
                        iva_retenido_fac += val
                    elif imp_cod == "003":
                        ieps_retenido_fac += val
        elif local == "Conceptos":
            for conc in child:
                _, cl = split_tag(conc.tag)
                if cl != "Concepto":
                    continue
                c_at = conc.attrib
                cps = c_at.get("ClaveProdServ", "").strip()
                desc = c_at.get("Descripcion", "").strip()
                c_imp = safe_float(c_at.get("Importe"))
                c_desc = safe_float(c_at.get("Descuento"))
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
                    "importe": round(c_imp, 2),
                    "descuento": round(c_desc, 2),
                })
                # Concept-level Traslados (gives exact Base per rate in both CFDI 3.3 & 4.0)
                conc_had_iva = False
                for sub in conc.iter():
                    _, sl = split_tag(sub.tag)
                    if sl == "Traslado":
                        sa = sub.attrib
                        imp_cod = sa.get("Impuesto", "").strip()
                        if imp_cod == "002":
                            conc_had_iva = True
                        saw_concept_traslado = True
                        base_val = safe_float(sa.get("Base")) or max(0.0, c_imp - c_desc)
                        _accumulate_traslado(
                            concept_tax_acc,
                            impuesto=imp_cod,
                            tipo_factor=sa.get("TipoFactor", "Tasa"),
                            tasa=safe_float(sa.get("TasaOCuota")),
                            base=base_val,
                            importe=safe_float(sa.get("Importe")),
                        )
                if tipo in ("I", "E") and not conc_had_iva and c_at.get("ObjetoImp", "") in ("", "01"):
                    concept_tax_acc["base_exenta"] += max(0.0, c_imp - c_desc)

    tax_final = concept_tax_acc if saw_concept_traslado else header_tax_acc
    if tipo in ("I", "E") and not saw_concept_traslado and not saw_header_traslado:
        tax_final["base_exenta"] = max(0.0, subtotal - descuento)
    elif tipo in ("I", "E") and not saw_concept_traslado and saw_header_traslado:
        # CFDI 3.3 header Traslado lacks Base attribute: derive cleanly from Importe / rate
        if tax_final["iva_16"] > 0 and tax_final["base_iva_16"] == 0:
            tax_final["base_iva_16"] = round(tax_final["iva_16"] / 0.16, 2)
        if tax_final["iva_8"] > 0 and tax_final["base_iva_8"] == 0:
            tax_final["base_iva_8"] = round(tax_final["iva_8"] / 0.08, 2)

    # Complementos: TimbreFiscalDigital, Nómina 1.2, Pagos 1.0 / 2.0 (REP)
    uuid = ""
    tiene_timbre = False
    rfc_pac = ""
    fecha_timbrado: Optional[date] = None

    version_nomina = ""
    nom_fecha_pago: Optional[date] = None
    nom_ini_dt: Optional[date] = None
    nom_fin_dt: Optional[date] = None
    nom_tipo = nom_regimen = ""
    nom_dias = 0.0

    perc_grav = perc_exen = otros_pagos = 0.0
    ded_isr = ded_imss = ded_otras = 0.0
    desglose_nomina: List[Dict[str, Any]] = []

    # Campos exactos del Visor de Nómina SAT (DetalleMensual)
    nom_aguinaldo_exento = 0.0
    nom_prima_vac_exenta = 0.0
    nom_ptu_exenta = 0.0
    nom_ajustes_sueldos = 0.0
    nom_ajustes_exentos = 0.0
    nom_ajuste_aguinaldo_exento = 0.0
    nom_ajuste_prima_vac_exenta = 0.0
    nom_ajuste_ptu_exenta = 0.0
    nom_ajuste_isr = 0.0
    nom_isr_ej_anterior = 0.0
    nom_comp_saldo_favor = 0.0
    nom_reintegro_isr_ant = 0.0
    nom_subsidio_entregado = 0.0
    nom_subsidio_causado = 0.0

    pagos_rep: List[Dict[str, Any]] = []
    monto_total_pagos_rep = 0.0
    iva_pagado_rep = 0.0

    for elem in root.iter():
        ns, local = split_tag(elem.tag)
        ns_low = ns.lower()
        ea = elem.attrib

        if local == "TimbreFiscalDigital":
            uuid = ea.get("UUID", "").strip().upper()
            tiene_timbre = bool(uuid)
            rfc_pac = ea.get("RfcProvCertif", "").strip().upper()
            fecha_timbrado = parse_iso_date(ea.get("FechaTimbrado", ""))
        elif local == "Nomina" and "nomina" in ns_low:
            version_nomina = ea.get("Version", "1.2").strip()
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
            tperc = ea.get("TipoPercepcion", "").strip()
            perc_grav += g
            perc_exen += e
            if tperc == "002":
                nom_aguinaldo_exento += e
            elif tperc == "021":
                nom_prima_vac_exenta += e
            elif tperc == "003":
                nom_ptu_exenta += e
            desglose_nomina.append({
                "Sección": "Percepción",
                "Clave SAT": tperc,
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

            if tded in DED_AJUSTES_SUELDOS_TODOS:
                nom_ajustes_sueldos += imp
            if tded in DED_AJUSTES_SUELDOS_EXENTOS:
                nom_ajustes_exentos += imp
            if tded == "024":
                nom_ajuste_aguinaldo_exento += imp
            elif tded == "042":
                nom_ajuste_prima_vac_exenta += imp
            elif tded == "026":
                nom_ajuste_ptu_exenta += imp
            elif tded == "101":
                nom_isr_ej_anterior += imp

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
            top = ea.get("TipoOtroPago", "").strip()
            otros_pagos += imp
            if top == "001" or top == "007":
                nom_ajuste_isr += imp
            elif top == "002":
                nom_subsidio_entregado += imp
            elif top == "004":
                nom_comp_saldo_favor += imp
            elif top == "005":
                nom_reintegro_isr_ant += imp

            for sub_op in elem:
                _, sub_l = split_tag(sub_op.tag)
                if sub_l == "SubsidioAlEmpleo":
                    nom_subsidio_causado += safe_float(sub_op.attrib.get("SubsidioCausado"))

            if imp > 0 or top != "002":
                desglose_nomina.append({
                    "Sección": "Otro Pago",
                    "Clave SAT": top,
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
                if drl != "DoctoRelacionado":
                    continue
                found_dr = True
                da = dr.attrib
                dr_iva = 0.0
                for sub_dr in dr.iter():
                    _, sl_dr = split_tag(sub_dr.tag)
                    if sl_dr == "TrasladoDR" and sub_dr.attrib.get("ImpuestoDR") == "002":
                        dr_iva += safe_float(sub_dr.attrib.get("ImporteDR"))
                iva_pagado_rep += dr_iva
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
                    "iva_pagado": round(dr_iva, 2),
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
                    "iva_pagado": 0.0,
                })

    if not uuid:
        digest = hashlib.sha1(xml_bytes).hexdigest()[:16].upper()
        uuid = f"SIN-TIMBRE-{digest}"

    periodo_str = (
        f"{nom_ini_dt.strftime('%d/%m/%Y')} al {nom_fin_dt.strftime('%d/%m/%Y')}"
        if (nom_ini_dt and nom_fin_dt)
        else ""
    )

    ref_date = nom_fecha_pago if (tipo == "N" and nom_fecha_pago) else fecha_emision
    ejercicio = ref_date.year if ref_date else None
    mes_num = ref_date.month if ref_date else None
    periodo_mes = MESES_ES.get(mes_num, "") if mes_num else ""

    # Error de Timbrado (alineado con Visor de Nómina SAT: solo errores estructurales/matemáticos reales)
    errores_timbrado: List[str] = []
    if not tiene_timbre:
        errores_timbrado.append("Sin TimbreFiscalDigital (UUID)")
    if tipo == "N":
        if nom_ini_dt and nom_fin_dt and nom_ini_dt > nom_fin_dt:
            errores_timbrado.append("Fecha inicial mayor a fecha final")
        neto_calc = round(perc_grav + perc_exen + otros_pagos - (ded_isr + ded_imss + ded_otras), 2)
        if abs(neto_calc - total) > 0.02:
            errores_timbrado.append("Descuadre aritmético en nómina")
    elif tipo in ("I", "E"):
        tot_calc = round(subtotal - descuento + imp_trasladados - imp_retenidos, 2)
        if abs(tot_calc - total) > 0.02:
            errores_timbrado.append("Descuadre aritmético en CFDI")

    total_mxn = round(total * tipo_cambio, 2) if moneda != "MXN" and tipo_cambio > 0 else round(total, 2)

    return {
        "archivo": filename,
        "version": version,
        "version_nomina": version_nomina,
        "uuid": uuid,
        "tiene_timbre": tiene_timbre,
        "rfc_pac": rfc_pac,
        "tipo": tipo,
        "efecto": EFECTO_SAT.get(tipo, tipo),
        "serie": serie,
        "folio": folio,
        "fecha_emision": fecha_emision,
        "fecha_timbrado": fecha_timbrado,
        "fecha_pago": nom_fecha_pago,
        "fecha_inicial_pago": nom_ini_dt,
        "fecha_final_pago": nom_fin_dt,
        "ejercicio": ejercicio,
        "mes_num": mes_num,
        "periodo_mes": periodo_mes,
        "periodo": periodo_str,
        "dias": nom_dias,
        "emisor_rfc": emisor_rfc,
        "emisor_nombre": emisor_nombre or emisor_rfc,
        "emisor_canon": emisor_nombre or emisor_rfc,
        "emisor_regimen": REGIMEN_FISCAL_SAT.get(emisor_regimen, emisor_regimen),
        "receptor_rfc": receptor_rfc,
        "receptor_nombre": receptor_nombre or receptor_rfc,
        "receptor_canon": receptor_nombre or receptor_rfc,
        "receptor_regimen": REGIMEN_FISCAL_SAT.get(receptor_regimen, receptor_regimen),
        "regimen_nomina": nom_regimen,
        "tipo_nomina": nom_tipo,
        "uso_cfdi_cod": uso_cfdi_cod,
        "uso_cfdi": USO_CFDI_SAT.get(uso_cfdi_cod, uso_cfdi_cod),
        "metodo_pago": metodo_pago,
        "forma_pago_cod": forma_pago_cod,
        "forma_pago": FORMA_PAGO_SAT.get(forma_pago_cod, forma_pago_cod),
        "tipo_relacion_cod": tipo_relacion_cod,
        "tipo_relacion": TIPO_RELACION_SAT.get(tipo_relacion_cod, tipo_relacion_cod),
        "uuids_relacionados": uuids_relacionados,
        "uuid_relacionado_str": ", ".join(uuids_relacionados),
        "moneda": moneda,
        "tipo_cambio": tipo_cambio,
        "claves_prod_serv": claves_prod_serv,
        "clave_prod_serv_principal": claves_prod_serv[0] if claves_prod_serv else "",
        "conceptos": " | ".join(concepto_descs),
        "conceptos_detalle": conceptos_detalle,
        "subtotal": round(subtotal, 2),
        "descuento": round(descuento, 2),
        "base_iva_16": round(tax_final["base_iva_16"], 2),
        "iva_16": round(tax_final["iva_16"], 2),
        "base_iva_8": round(tax_final["base_iva_8"], 2),
        "iva_8": round(tax_final["iva_8"], 2),
        "base_iva_0": round(tax_final["base_iva_0"], 2),
        "base_exenta": round(tax_final["base_exenta"], 2),
        "ieps_trasladado": round(tax_final["ieps_trasladado"], 2),
        "imp_trasladados": round(imp_trasladados, 2),
        "iva_trasladado": round(tax_final["iva_16"] + tax_final["iva_8"], 2),
        "imp_retenidos": round(imp_retenidos, 2),
        "isr_retenido_fac": round(isr_retenido_fac, 2),
        "iva_retenido_fac": round(iva_retenido_fac, 2),
        "ieps_retenido_fac": round(ieps_retenido_fac, 2),
        "total": round(total, 2),
        "total_mxn": total_mxn,
        # Nómina 1.2 & Visor SAT exact fields
        "perc_grav": round(perc_grav, 2),
        "perc_exen": round(perc_exen, 2),
        "otros_pagos": round(otros_pagos, 2),
        "ded_isr": round(ded_isr, 2),
        "ded_imss": round(ded_imss, 2),
        "ded_otras": round(ded_otras, 2),
        "nom_aguinaldo_exento": round(nom_aguinaldo_exento, 2),
        "nom_prima_vac_exenta": round(nom_prima_vac_exenta, 2),
        "nom_ptu_exenta": round(nom_ptu_exenta, 2),
        "nom_ajustes_sueldos": round(nom_ajustes_sueldos, 2),
        "nom_ajustes_exentos": round(nom_ajustes_exentos, 2),
        "nom_ajuste_aguinaldo_exento": round(nom_ajuste_aguinaldo_exento, 2),
        "nom_ajuste_prima_vac_exenta": round(nom_ajuste_prima_vac_exenta, 2),
        "nom_ajuste_ptu_exenta": round(nom_ajuste_ptu_exenta, 2),
        "nom_ajuste_isr": round(nom_ajuste_isr, 2),
        "nom_isr_ej_anterior": round(nom_isr_ej_anterior, 2),
        "nom_comp_saldo_favor": round(nom_comp_saldo_favor, 2),
        "nom_reintegro_isr_ant": round(nom_reintegro_isr_ant, 2),
        "nom_subsidio_entregado": round(nom_subsidio_entregado, 2),
        "nom_subsidio_causado": round(nom_subsidio_causado, 2),
        "error_timbrado": "SI" if errores_timbrado else "NO",
        "error_timbrado_detalle": "; ".join(errores_timbrado),
        "desglose": desglose_nomina,
        "pagos_rep": pagos_rep,
        "monto_total_pagos_rep": round(monto_total_pagos_rep, 2),
        "iva_pagado_rep": round(iva_pagado_rep, 2),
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
    Autonomously detect 1 or N taxpayers (Personas Físicas / Personas Morales)
    via deterministic weighted hitting-set coverage and split Emitidos vs. Recibidos.
    """
    if not records:
        return []

    canonical_names: Dict[str, str] = {}
    for r in records:
        if r["emisor_rfc"]:
            canonical_names[r["emisor_rfc"]] = r.get("emisor_canon", r["emisor_nombre"])
        if r["receptor_rfc"]:
            canonical_names[r["receptor_rfc"]] = r.get("receptor_canon", r["receptor_nombre"])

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

    bundles.sort(key=lambda b: (-b["total_cfdis"], b["rfc"]))
    return bundles
