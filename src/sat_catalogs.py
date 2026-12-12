"""
Official SAT Anexo 20 & Nómina 1.2 Catalogs and Mexican Accounting Taxonomy.

Loads official SAT JSON catalogs from `data/official_sat/` with complete
built-in fallbacks so standalone cloud execution works reliably anywhere.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Dict, List, Optional, Set

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OFFICIAL_SAT_DIR = PROJECT_ROOT / "data" / "official_sat"

GENERIC_RFCS: Set[str] = {"XAXX010101000", "XEXX010101000"}

MESES_ES: Dict[int, str] = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre",
}

EFECTO_SAT: Dict[str, str] = {
    "I": "Ingreso",
    "E": "Egreso",
    "N": "Nómina",
    "P": "Pago",
    "T": "Traslado",
}

TIPO_NOMINA_SAT: Dict[str, str] = {
    "O": "Ordinaria",
    "E": "Extraordinaria",
}

_FALLBACK_REGIMEN_NOMINA: Dict[str, str] = {
    "02": "02 - Sueldos (Incluye ingresos señalados en la fracción I del artículo 94 de LISR)",
    "03": "03 - Jubilados",
    "04": "04 - Pensionados",
    "05": "05 - Asimilados Miembros Sociedades Cooperativas Producción",
    "06": "06 - Asimilados Integrantes Sociedades Asociaciones Civiles",
    "07": "07 - Asimilados Miembros consejos",
    "08": "08 - Asimilados comisionistas",
    "09": "09 - Asimilados Honorarios",
    "10": "10 - Asimilados acciones",
    "11": "11 - Asimilados otros",
    "12": "12 - Jubilados o Pensionados",
    "13": "13 - Indemnización o Separación",
    "99": "99 - Otro Regimen",
}

_FALLBACK_FORMA_PAGO: Dict[str, str] = {
    "01": "01 - Efectivo",
    "02": "02 - Cheque nominativo",
    "03": "03 - Transferencia electrónica de fondos",
    "04": "04 - Tarjeta de crédito",
    "05": "05 - Monedero electrónico",
    "06": "06 - Dinero electrónico",
    "08": "08 - Vales de despensa",
    "12": "12 - Dación en pago",
    "15": "15 - Condonación",
    "17": "17 - Compensación",
    "28": "28 - Tarjeta de débito",
    "29": "29 - Tarjeta de servicios",
    "30": "30 - Aplicación de anticipos",
    "31": "31 - Intermediario pagos",
    "99": "99 - Por definir",
}

_FALLBACK_USO_CFDI: Dict[str, str] = {
    "G01": "G01 - Adquisición de mercancías",
    "G02": "G02 - Devoluciones, descuentos o bonificaciones",
    "G03": "G03 - Gastos en general",
    "I01": "I01 - Construcciones",
    "I02": "I02 - Mobilario y equipo de oficina por inversiones",
    "I03": "I03 - Equipo de transporte",
    "I04": "I04 - Equipo de cómputo y accesorios",
    "I05": "I05 - Dados, troqueles, moldes, matrices y herramental",
    "I06": "I06 - Comunicaciones telefónicas",
    "I07": "I07 - Comunicaciones satelitales",
    "I08": "I08 - Otra maquinaria y equipo",
    "D01": "D01 - Honorarios médicos, dentales y gastos hospitalarios",
    "D02": "D02 - Gastos médicos por incapacidad o discapacidad",
    "D03": "D03 - Gastos funerales",
    "D04": "D04 - Donativos",
    "D05": "D05 - Intereses reales efectivamente pagados por créditos hipotecarios",
    "D06": "D06 - Aportaciones voluntarias al SAR",
    "D07": "D07 - Primas por seguros de gastos médicos",
    "D08": "D08 - Gastos de transportación escolar obligatoria",
    "D09": "D09 - Depósitos en cuentas para el ahorro, primas de pensiones",
    "D10": "D10 - Pagos por servicios educativos (colegiaturas)",
    "S01": "S01 - Sin efectos fiscales",
    "CP01": "CP01 - Pagos",
    "CN01": "CN01 - Nómina",
    "P01": "P01 - Por definir",
}

_FALLBACK_REGIMEN_FISCAL: Dict[str, str] = {
    "601": "601 - General de Ley Personas Morales",
    "603": "603 - Personas Morales con Fines no Lucrativos",
    "605": "605 - Sueldos y Salarios e Ingresos Asimilados a Salarios",
    "606": "606 - Arrendamiento",
    "607": "607 - Régimen de Enajenación o Adquisición de Bienes",
    "608": "608 - Demás ingresos",
    "610": "610 - Residentes en el Extranjero sin Establecimiento Permanente",
    "611": "611 - Ingresos por Dividendos",
    "612": "612 - Personas Físicas con Actividades Empresariales y Profesionales",
    "614": "614 - Ingresos por intereses",
    "615": "615 - Régimen de los ingresos por obtención de premios",
    "616": "616 - Sin obligaciones fiscales",
    "620": "620 - Sociedades Cooperativas de Producción",
    "621": "621 - Incorporación Fiscal",
    "625": "625 - Actividades Empresariales a través de Plataformas Tecnológicas",
    "626": "626 - Régimen Simplificado de Confianza (RESICO)",
}

_FALLBACK_TIPO_RELACION: Dict[str, str] = {
    "01": "01 - Nota de crédito de los documentos relacionados",
    "02": "02 - Nota de débito de los documentos relacionados",
    "03": "03 - Devolución de mercancía sobre facturas o traslados previos",
    "04": "04 - Sustitución de los CFDI previos",
    "05": "05 - Traslados de mercancías facturados previamente",
    "06": "06 - Factura generada por los traslados previos",
    "07": "07 - CFDI por aplicación de anticipo",
    "08": "08 - Factura generada por pagos en parcialidades",
    "09": "09 - Factura generada por pagos diferidos",
}

# Formas de pago bancarizadas válidas para Deducciones Personales (Art. 151 LISR)
FORMAS_PAGO_BANCARIZADAS_ART151: Set[str] = {"02", "03", "04", "28", "29"}
DEDUCCION_PERSONAL_USOS: Set[str] = {f"D{i:02d}" for i in range(1, 11)}

# Claves oficiales SAT Nómina 1.2 de ajustes de Sueldos y Salarios (Visor de Nómina)
DED_AJUSTES_SUELDOS_EXENTOS: Set[str] = {
    "024", "026", "028", "029", "030", "031", "033", "034", "036", "037",
    "038", "040", "042", "048", "051", "052", "054", "055", "056", "057",
    "058", "059", "060", "061", "062", "063", "072", "074", "076", "100",
    "109", "111", "113", "115",
}
DED_AJUSTES_SUELDOS_GRAVADOS: Set[str] = {
    "025", "027", "032", "035", "039", "041", "043", "053", "064", "073",
    "075", "077", "078", "080", "082", "083", "084", "085", "086", "087",
    "088", "089", "090", "091", "092", "093", "094", "095", "096", "097",
    "098", "099", "108", "110", "112", "114",
}
DED_AJUSTES_SUELDOS_TODOS: Set[str] = DED_AJUSTES_SUELDOS_EXENTOS | DED_AJUSTES_SUELDOS_GRAVADOS

# Claves de percepciones de separación / jubilación (distintas a sueldos ordinarios)
PERC_SEPARACION_INDEMNIZACION: Set[str] = {"022", "023", "025"}
PERC_JUBILACION_PENSION: Set[str] = {"039", "044", "051", "052", "053"}


def _load_json_catalog(filename: str, fallback: Dict[str, str]) -> Dict[str, str]:
    merged = dict(fallback)
    path = OFFICIAL_SAT_DIR / filename
    if path.exists():
        try:
            rows = json.loads(path.read_text(encoding="utf-8"))
            for row in rows:
                cid = str(row.get("id", "")).strip()
                desc = str(row.get("descripcion", "")).strip()
                if cid and desc:
                    merged[cid] = f"{cid} - {desc}"
        except Exception:
            pass
    return merged


FORMA_PAGO_SAT: Dict[str, str] = _load_json_catalog("c_FormaPago.json", _FALLBACK_FORMA_PAGO)
USO_CFDI_SAT: Dict[str, str] = _load_json_catalog("c_UsoCFDI.json", _FALLBACK_USO_CFDI)
REGIMEN_FISCAL_SAT: Dict[str, str] = _load_json_catalog("c_RegimenFiscal.json", _FALLBACK_REGIMEN_FISCAL)
TIPO_RELACION_SAT: Dict[str, str] = _load_json_catalog("c_TipoRelacion.json", _FALLBACK_TIPO_RELACION)
REGIMEN_NOMINA_SAT: Dict[str, str] = _load_json_catalog("nomina_tipos_regimenes.json", _FALLBACK_REGIMEN_NOMINA)
TIPO_PERCEPCION_SAT: Dict[str, str] = _load_json_catalog("nomina_tipos_percepciones.json", {})
TIPO_DEDUCCION_SAT: Dict[str, str] = _load_json_catalog("nomina_tipos_deducciones.json", {})
TIPO_OTRO_PAGO_SAT: Dict[str, str] = _load_json_catalog("nomina_tipos_otros_pagos.json", {})

# ==============================================================================
# MEXICAN ACCOUNTING LEDGER CATEGORIES (CUENTAS CONTABLES ESTÁNDAR)
# ==============================================================================
ACCOUNTING_CATEGORIES: List[str] = [
    "Salud y Honorarios Médicos",
    "Combustibles y Lubricantes",
    "Tecnología, Software y Telecomunicaciones",
    "Servicios Profesionales y Consultoría",
    "Papelería y Gastos de Oficina",
    "Viáticos, Hospedaje y Restaurantes",
    "Transporte, Fletes y Logística",
    "Mantenimiento, Construcción e Inmuebles",
    "Servicios Financieros y Seguros",
    "Servicios Públicos (Luz, Agua, Gas)",
    "Educación y Capacitación",
    "Alimentos y Bebidas",
    "Mercancías, Insumos y Equipo",
    "Publicidad y Mercadotecnia",
]

_FAMILY_MAP: Dict[str, str] = {
    "8013": "Mantenimiento, Construcción e Inmuebles",
    "8014": "Publicidad y Mercadotecnia",
    "8413": "Servicios Financieros y Seguros",
    "9010": "Viáticos, Hospedaje y Restaurantes",
    "9011": "Viáticos, Hospedaje y Restaurantes",
    "9012": "Viáticos, Hospedaje y Restaurantes",
    "8111": "Tecnología, Software y Telecomunicaciones",
    "8116": "Tecnología, Software y Telecomunicaciones",
    "7810": "Transporte, Fletes y Logística",
    "7811": "Viáticos, Hospedaje y Restaurantes",
    "7812": "Transporte, Fletes y Logística",
    "7813": "Transporte, Fletes y Logística",
    "7814": "Transporte, Fletes y Logística",
    "7818": "Mantenimiento, Construcción e Inmuebles",
}

_SEGMENT_MAP: Dict[str, str] = {
    "10": "Mercancías, Insumos y Equipo",
    "11": "Mercancías, Insumos y Equipo",
    "12": "Mercancías, Insumos y Equipo",
    "13": "Mercancías, Insumos y Equipo",
    "14": "Papelería y Gastos de Oficina",
    "15": "Combustibles y Lubricantes",
    "20": "Mercancías, Insumos y Equipo",
    "21": "Mercancías, Insumos y Equipo",
    "22": "Mantenimiento, Construcción e Inmuebles",
    "23": "Mercancías, Insumos y Equipo",
    "24": "Transporte, Fletes y Logística",
    "25": "Transporte, Fletes y Logística",
    "26": "Mantenimiento, Construcción e Inmuebles",
    "27": "Mantenimiento, Construcción e Inmuebles",
    "30": "Mantenimiento, Construcción e Inmuebles",
    "31": "Mercancías, Insumos y Equipo",
    "32": "Tecnología, Software y Telecomunicaciones",
    "39": "Mantenimiento, Construcción e Inmuebles",
    "40": "Mantenimiento, Construcción e Inmuebles",
    "41": "Mercancías, Insumos y Equipo",
    "42": "Salud y Honorarios Médicos",
    "43": "Tecnología, Software y Telecomunicaciones",
    "44": "Papelería y Gastos de Oficina",
    "45": "Mercancías, Insumos y Equipo",
    "46": "Mantenimiento, Construcción e Inmuebles",
    "47": "Papelería y Gastos de Oficina",
    "48": "Mercancías, Insumos y Equipo",
    "49": "Mercancías, Insumos y Equipo",
    "50": "Alimentos y Bebidas",
    "51": "Salud y Honorarios Médicos",
    "52": "Mercancías, Insumos y Equipo",
    "53": "Mercancías, Insumos y Equipo",
    "54": "Mercancías, Insumos y Equipo",
    "55": "Papelería y Gastos de Oficina",
    "56": "Papelería y Gastos de Oficina",
    "60": "Papelería y Gastos de Oficina",
    "70": "Mercancías, Insumos y Equipo",
    "71": "Combustibles y Lubricantes",
    "72": "Mantenimiento, Construcción e Inmuebles",
    "73": "Mercancías, Insumos y Equipo",
    "76": "Mantenimiento, Construcción e Inmuebles",
    "77": "Mantenimiento, Construcción e Inmuebles",
    "78": "Transporte, Fletes y Logística",
    "80": "Servicios Profesionales y Consultoría",
    "81": "Tecnología, Software y Telecomunicaciones",
    "82": "Publicidad y Mercadotecnia",
    "83": "Servicios Públicos (Luz, Agua, Gas)",
    "84": "Servicios Financieros y Seguros",
    "85": "Salud y Honorarios Médicos",
    "86": "Educación y Capacitación",
    "90": "Viáticos, Hospedaje y Restaurantes",
    "91": "Servicios Profesionales y Consultoría",
    "92": "Servicios Profesionales y Consultoría",
    "93": "Servicios Públicos (Luz, Agua, Gas)",
    "94": "Servicios Profesionales y Consultoría",
    "95": "Mantenimiento, Construcción e Inmuebles",
}


def map_sat_code_to_account(clave_prod_serv: str, uso_cfdi_code: str = "") -> Optional[str]:
    """Map an official 8-digit SAT ClaveProdServ (and optional UsoCFDI) to an accounting category."""
    uso = (uso_cfdi_code or "").split(" - ")[0].strip().upper()
    if uso in ("D01", "D02"):
        return "Salud y Honorarios Médicos"
    if uso in ("D05", "D06", "D07", "D09"):
        return "Servicios Financieros y Seguros"
    if uso in ("D08", "D10"):
        return "Educación y Capacitación"

    code = re.sub(r"\D", "", str(clave_prod_serv or ""))
    if len(code) < 2 or code == "01010101":
        return None
    if len(code) >= 4 and code[:4] in _FAMILY_MAP:
        return _FAMILY_MAP[code[:4]]
    return _SEGMENT_MAP.get(code[:2])


def classify_rfc_person_type(rfc: str) -> str:
    """Classify a Mexican RFC as Persona Física (13 chars), Persona Moral (12 chars), or Genérico."""
    clean = (rfc or "").strip().upper()
    if clean == "XAXX010101000":
        return "Público en General"
    if clean == "XEXX010101000":
        return "Residente Extranjero"
    if len(clean) == 13:
        return "Persona Física"
    if len(clean) == 12:
        return "Persona Moral"
    return "No clasificado"


def load_clave_prod_serv_catalog() -> List[Dict[str, str]]:
    """Load the official SAT c_ClaveProdServ.json catalog if downloaded."""
    path = OFFICIAL_SAT_DIR / "c_ClaveProdServ.json"
    if not path.exists():
        return []
    return json.loads(path.read_text(encoding="utf-8"))
