"""
Official Mexican SAT Anexo 24 Chart of Accounts ("Codigo Agrupador") Catalog
and Smart Account Resolver.

Pure-Python module with zero UI framework dependencies so it can be shared
identically across the web workbench and future standalone desktop releases.

All SAT group codes follow Annex 24 (RMF, Electronic Accounting v1.3):
  - 1xx: Assets (Activo) — Debit nature ("D")
  - 2xx: Liabilities (Pasivo) — Credit nature ("A")
  - 4xx: Revenue (Ingresos) — Credit nature ("A") (402 Returns/Discounts = "D")
  - 5xx: Cost of Goods Sold (Costos) — Debit nature ("D") (503 Returns = "A")
  - 6xx: Operating Expenses (Gastos) — Debit nature ("D")
  - 7xx: Financing Result (RIF) — Debit ("D") / Credit ("A")
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple


@dataclass(frozen=True)
class Anexo24Account:
    """Single official SAT Anexo 24 grouping account definition."""

    code: str
    name: str
    group: str
    nature: str  # "D" (Deudora) or "A" (Acreedora)
    level: int = 2

    @property
    def parent_code(self) -> str:
        return self.code.split(".")[0] if "." in self.code else ""


# Verified official SAT Anexo 24 grouping accounts (Level 1 + Level 2)
SAT_ANEXO24_ACCOUNTS: Dict[str, Anexo24Account] = {
    # --- Level 1 Major Accounts ---
    "101": Anexo24Account("101", "Caja", "Activo", "D", 1),
    "102": Anexo24Account("102", "Bancos", "Activo", "D", 1),
    "105": Anexo24Account("105", "Clientes", "Activo", "D", 1),
    "110": Anexo24Account("110", "Subsidio al empleo por aplicar", "Activo", "D", 1),
    "113": Anexo24Account("113", "Impuestos a favor", "Activo", "D", 1),
    "118": Anexo24Account("118", "Impuestos acreditables pagados", "Activo", "D", 1),
    "119": Anexo24Account("119", "Impuestos acreditables por pagar", "Activo", "D", 1),
    "152": Anexo24Account("152", "Edificios", "Activo", "D", 1),
    "153": Anexo24Account("153", "Maquinaria y equipo", "Activo", "D", 1),
    "154": Anexo24Account("154", "Automóviles, autobuses, camiones de carga, tractocamiones", "Activo", "D", 1),
    "155": Anexo24Account("155", "Mobiliario y equipo de oficina", "Activo", "D", 1),
    "156": Anexo24Account("156", "Equipo de cómputo", "Activo", "D", 1),
    "201": Anexo24Account("201", "Proveedores", "Pasivo", "A", 1),
    "205": Anexo24Account("205", "Acreedores diversos a corto plazo", "Pasivo", "A", 1),
    "208": Anexo24Account("208", "Impuestos trasladados cobrados", "Pasivo", "A", 1),
    "209": Anexo24Account("209", "Impuestos trasladados no cobrados", "Pasivo", "A", 1),
    "210": Anexo24Account("210", "Provisión de sueldos y salarios por pagar", "Pasivo", "A", 1),
    "216": Anexo24Account("216", "Impuestos retenidos", "Pasivo", "A", 1),
    "401": Anexo24Account("401", "Ingresos", "Ingresos", "A", 1),
    "402": Anexo24Account("402", "Devoluciones, descuentos o bonificaciones sobre ingresos", "Ingresos", "D", 1),
    "501": Anexo24Account("501", "Costo de venta y/o servicio", "Costos", "D", 1),
    "503": Anexo24Account("503", "Devoluciones, descuentos o bonificaciones sobre compras", "Costos", "A", 1),
    "601": Anexo24Account("601", "Gastos generales", "Gastos", "D", 1),
    "701": Anexo24Account("701", "Gastos financieros", "RIF", "D", 1),
    "702": Anexo24Account("702", "Productos financieros", "RIF", "A", 1),

    # --- Level 2 Subaccounts (Official SAT Anexo 24) ---
    "101.01": Anexo24Account("101.01", "Caja y efectivo", "Activo", "D"),
    "102.01": Anexo24Account("102.01", "Bancos nacionales", "Activo", "D"),
    "102.02": Anexo24Account("102.02", "Bancos extranjeros", "Activo", "D"),
    "105.01": Anexo24Account("105.01", "Clientes nacionales", "Activo", "D"),
    "105.02": Anexo24Account("105.02", "Clientes extranjeros", "Activo", "D"),
    "110.01": Anexo24Account("110.01", "Subsidio al empleo por aplicar", "Activo", "D"),
    "113.06": Anexo24Account("113.06", "Subsidio al empleo / ISR retenido acreditable", "Activo", "D"),
    "113.07": Anexo24Account("113.07", "IVA retenido por clientes acreditable", "Activo", "D"),
    "118.01": Anexo24Account("118.01", "IVA acreditable pagado", "Activo", "D"),
    "118.03": Anexo24Account("118.03", "IEPS acreditable pagado", "Activo", "D"),
    "119.01": Anexo24Account("119.01", "IVA pendiente de pago", "Activo", "D"),
    "119.03": Anexo24Account("119.03", "IEPS pendiente de pago", "Activo", "D"),
    "152.01": Anexo24Account("152.01", "Edificios y construcciones", "Activo", "D"),
    "153.01": Anexo24Account("153.01", "Maquinaria y equipo", "Activo", "D"),
    "154.01": Anexo24Account("154.01", "Equipo de transporte", "Activo", "D"),
    "155.01": Anexo24Account("155.01", "Mobiliario y equipo de oficina", "Activo", "D"),
    "156.01": Anexo24Account("156.01", "Equipo de cómputo y comunicaciones", "Activo", "D"),
    "201.01": Anexo24Account("201.01", "Proveedores nacionales", "Pasivo", "A"),
    "201.02": Anexo24Account("201.02", "Proveedores extranjeros", "Pasivo", "A"),
    "205.01": Anexo24Account("205.01", "Acreedores diversos (Tarjeta de crédito / Otros)", "Pasivo", "A"),
    "208.01": Anexo24Account("208.01", "IVA trasladado cobrado", "Pasivo", "A"),
    "208.02": Anexo24Account("208.02", "IEPS trasladado cobrado", "Pasivo", "A"),
    "209.01": Anexo24Account("209.01", "IVA trasladado no cobrado", "Pasivo", "A"),
    "209.02": Anexo24Account("209.02", "IEPS trasladado no cobrado", "Pasivo", "A"),
    "210.01": Anexo24Account("210.01", "Provisión de sueldos y deducciones por pagar", "Pasivo", "A"),
    "216.01": Anexo24Account("216.01", "Impuestos retenidos de ISR por sueldos y salarios", "Pasivo", "A"),
    "216.03": Anexo24Account("216.03", "Impuestos retenidos de ISR por arrendamiento", "Pasivo", "A"),
    "216.04": Anexo24Account("216.04", "Impuestos retenidos de ISR por servicios profesionales", "Pasivo", "A"),
    "216.10": Anexo24Account("216.10", "Impuestos retenidos de IVA", "Pasivo", "A"),
    "216.11": Anexo24Account("216.11", "Retenciones de IMSS a los trabajadores", "Pasivo", "A"),
    "401.01": Anexo24Account("401.01", "Ventas y/o servicios gravados a la tasa general", "Ingresos", "A"),
    "401.04": Anexo24Account("401.04", "Ventas y/o servicios gravados al 0%", "Ingresos", "A"),
    "401.07": Anexo24Account("401.07", "Ventas y/o servicios exentos", "Ingresos", "A"),
    "401.38": Anexo24Account("401.38", "Ingresos por sueldos y salarios", "Ingresos", "A"),
    "402.01": Anexo24Account("402.01", "Devoluciones, descuentos o bonificaciones sobre ventas tasa general", "Ingresos", "D"),
    "501.01": Anexo24Account("501.01", "Costo de venta y adquisición de mercancías", "Costos", "D"),
    "503.01": Anexo24Account("503.01", "Devoluciones, descuentos o bonificaciones sobre compras", "Costos", "A"),
    "601.01": Anexo24Account("601.01", "Sueldos y salarios", "Gastos", "D"),
    "601.06": Anexo24Account("601.06", "Aguinaldo", "Gastos", "D"),
    "601.07": Anexo24Account("601.07", "Prima vacacional", "Gastos", "D"),
    "601.12": Anexo24Account("601.12", "PTU (Participación de los trabajadores en las utilidades)", "Gastos", "D"),
    "601.32": Anexo24Account("601.32", "Servicios administrativos y consultoría PM", "Gastos", "D"),
    "601.34": Anexo24Account("601.34", "Honorarios a personas físicas residentes nacionales", "Gastos", "D"),
    "601.45": Anexo24Account("601.45", "Arrendamiento a personas físicas residentes nacionales", "Gastos", "D"),
    "601.46": Anexo24Account("601.46", "Arrendamiento a personas morales residentes nacionales", "Gastos", "D"),
    "601.48": Anexo24Account("601.48", "Combustibles y lubricantes", "Gastos", "D"),
    "601.49": Anexo24Account("601.49", "Viáticos y gastos de viaje", "Gastos", "D"),
    "601.50": Anexo24Account("601.50", "Teléfono, internet y telecomunicaciones", "Gastos", "D"),
    "601.51": Anexo24Account("601.51", "Agua", "Gastos", "D"),
    "601.52": Anexo24Account("601.52", "Energía eléctrica", "Gastos", "D"),
    "601.54": Anexo24Account("601.54", "Limpieza", "Gastos", "D"),
    "601.55": Anexo24Account("601.55", "Papelería y artículos de oficina", "Gastos", "D"),
    "601.56": Anexo24Account("601.56", "Mantenimiento y conservación", "Gastos", "D"),
    "601.57": Anexo24Account("601.57", "Seguros y fianzas", "Gastos", "D"),
    "601.60": Anexo24Account("601.60", "Cuotas, licencias y suscripciones", "Gastos", "D"),
    "601.61": Anexo24Account("601.61", "Propaganda y publicidad", "Gastos", "D"),
    "601.72": Anexo24Account("601.72", "Fletes y acarreos", "Gastos", "D"),
    "601.84": Anexo24Account("601.84", "Otros gastos generales y deducciones personales", "Gastos", "D"),
    "701.10": Anexo24Account("701.10", "Comisiones bancarias y ajustes financieros", "RIF", "D"),
    "702.01": Anexo24Account("702.01", "Otros productos financieros y ajustes por redondeo", "RIF", "A"),
}

# Fixed Asset SAT UsoCFDI -> Official SAT Anexo 24 Asset Account
USO_CFDI_FIXED_ASSET_MAP: Dict[str, str] = {
    "I01": "152.01",
    "I02": "155.01",
    "I03": "154.01",
    "I04": "156.01",
    "I05": "153.01",
    "I06": "156.01",
    "I07": "156.01",
    "I08": "153.01",
}

# Default bridge from ML Accounting Category -> Official SAT Anexo 24 Group Code
DEFAULT_CATEGORY_TO_ANEXO24: Dict[str, str] = {
    "Salud y Honorarios Médicos": "601.84",
    "Combustibles y Lubricantes": "601.48",
    "Tecnología, Software y Telecomunicaciones": "601.60",
    "Servicios Profesionales y Consultoría": "601.34",
    "Papelería y Gastos de Oficina": "601.55",
    "Viáticos, Hospedaje y Restaurantes": "601.49",
    "Transporte, Fletes y Logística": "601.72",
    "Mantenimiento, Construcción e Inmuebles": "601.56",
    "Servicios Públicos (Luz, Agua, Gas)": "601.52",
    "Servicios Financieros y Seguros": "601.57",
    "Educación y Capacitación": "601.84",
    "Alimentos y Bebidas": "601.84",
    "Mercancías, Insumos y Equipo": "501.01",
    "Publicidad y Mercadotecnia": "601.61",
    "Gastos Generales": "601.84",
    "Nómina (Sueldos y Salarios)": "601.01",
    "Complemento de Pago (REP)": "102.01",
    "Ingresos / Ventas": "401.01",
    "Nota de Crédito / Devolución": "402.01",
}


def get_account_spec(code: str, fallback_name: str = "") -> Anexo24Account:
    """Return official SAT Anexo 24 metadata for an account code (supports level-3 subaccounts)."""
    clean = str(code or "").strip()
    if clean in SAT_ANEXO24_ACCOUNTS:
        return SAT_ANEXO24_ACCOUNTS[clean]
    parts = clean.split(".")
    if len(parts) >= 2:
        parent2 = f"{parts[0]}.{parts[1]}"
        if parent2 in SAT_ANEXO24_ACCOUNTS:
            base = SAT_ANEXO24_ACCOUNTS[parent2]
            return Anexo24Account(
                code=clean,
                name=fallback_name or base.name,
                group=base.group,
                nature=base.nature,
                level=3,
            )
    if parts and parts[0] in SAT_ANEXO24_ACCOUNTS:
        base = SAT_ANEXO24_ACCOUNTS[parts[0]]
        return Anexo24Account(
            code=clean,
            name=fallback_name or base.name,
            group=base.group,
            nature=base.nature,
            level=2,
        )
    # Conservative fallback for custom user-entered account codes
    first = clean[:1]
    if first == "1":
        grp, nat = "Activo", "D"
    elif first == "2":
        grp, nat = "Pasivo", "A"
    elif first == "4":
        grp, nat = "Ingresos", "A"
    elif first == "5":
        grp, nat = "Costos", "D"
    elif first == "7":
        grp, nat = "RIF", "D"
    else:
        grp, nat = "Gastos", "D"
    return Anexo24Account(code=clean or "601.84", name=fallback_name or "Cuenta personalizada", group=grp, nature=nat, level=2)


def get_sat_group_code(account_code: str) -> str:
    """Extract the official 2-level SAT Anexo 24 grouping code (e.g. '201.01.003' -> '201.01')."""
    parts = str(account_code or "").strip().split(".")
    if len(parts) >= 2:
        cand = f"{parts[0]}.{parts[1]}"
        if cand in SAT_ANEXO24_ACCOUNTS:
            return cand
    if parts and parts[0] in SAT_ANEXO24_ACCOUNTS:
        return parts[0]
    return "601.84"


def resolve_expense_account(
    record: Dict[str, Any],
    custom_category_map: Optional[Dict[str, Tuple[str, str]]] = None,
) -> Tuple[str, str, str]:
    """
    Resolve (account_code, sat_group_code, account_name) for a received expense,
    purchase, fixed asset, or personal deduction CFDI.

    Priority order:
      1. Interactive user override per ML category (when provided).
      2. Statutory SAT UsoCFDI fixed-asset codes (I01-I08) or merchandise (G01).
      3. ML accounting category + domain refinement (PF vs. PM, rent vs. maintenance,
         bank fees vs. insurance, water vs. electricity, telecom vs. software).
    """
    category = str(record.get("cuenta_contable") or "Gastos Generales").strip()
    uso = str(record.get("uso_cfdi_cod") or "").strip().upper()
    text_low = f"{record.get('conceptos', '')} {record.get('emisor_nombre', '')}".lower()
    emisor_rfc = str(record.get("emisor_rfc") or "").strip().upper()
    is_pf_supplier = len(emisor_rfc) == 13

    # 1. Explicit user customization from Chart of Accounts editor
    if custom_category_map and category in custom_category_map:
        c_code, c_name = custom_category_map[category]
        c_code = str(c_code).strip()
        if c_code:
            spec = get_account_spec(c_code, c_name)
            return spec.code, get_sat_group_code(spec.code), (c_name.strip() or spec.name)

    # 2. Statutory Fixed Assets (I01-I08) and Inventory/Merchandise (G01)
    if uso in USO_CFDI_FIXED_ASSET_MAP:
        spec = SAT_ANEXO24_ACCOUNTS[USO_CFDI_FIXED_ASSET_MAP[uso]]
        return spec.code, spec.code, spec.name
    if uso == "G01":
        spec = SAT_ANEXO24_ACCOUNTS["501.01"]
        return spec.code, spec.code, spec.name

    # 3. Art. 151 Personal Deductions (D01-D10)
    if uso == "D07":
        spec = SAT_ANEXO24_ACCOUNTS["601.57"]
        return spec.code, spec.code, "Primas de seguros de gastos médicos (Art. 151 · D07)"
    if uso.startswith("D") and len(uso) == 3 and uso[1:].isdigit():
        uso_label = str(record.get("uso_cfdi") or uso)
        return "601.84", "601.84", f"Deducción Personal Art. 151 · {uso_label}"

    # 4. ML category + fine-grained official SAT Anexo 24 subaccount selection
    code = DEFAULT_CATEGORY_TO_ANEXO24.get(category, "601.84")

    if category == "Servicios Profesionales y Consultoría":
        code = "601.34" if is_pf_supplier else "601.32"
    elif category == "Mantenimiento, Construcción e Inmuebles":
        if any(k in text_low for k in ("renta", "arrendamiento", "inmueble", "local comercial")):
            code = "601.45" if is_pf_supplier else "601.46"
        elif any(k in text_low for k in ("limpieza", "sanitiz")):
            code = "601.54"
        else:
            code = "601.56"
    elif category == "Tecnología, Software y Telecomunicaciones":
        if any(k in text_low for k in ("internet", "telmex", "telcel", "telefon", "totalplay", "izzi", "at&t")):
            code = "601.50"
        else:
            code = "601.60"
    elif category == "Servicios Financieros y Seguros":
        if any(k in text_low for k in ("comision", "comisión", "bancari", "spei", "terminal", "stripe", "clip", "interes", "interés")):
            code = "701.10"
        else:
            code = "601.57"
    elif category == "Servicios Públicos (Luz, Agua, Gas)":
        if any(k in text_low for k in ("agua", "sacmex", "siapa", "cespt", "drenaje")):
            code = "601.51"
        else:
            code = "601.52"

    spec = SAT_ANEXO24_ACCOUNTS[code]
    return spec.code, spec.code, spec.name


def resolve_withheld_isr_account(record: Dict[str, Any], expense_code: str) -> Anexo24Account:
    """Select the exact SAT Anexo 24 liability code for withheld ISR (rent vs. services)."""
    text_low = str(record.get("conceptos") or "").lower()
    if expense_code in ("601.45", "601.46") or "arrendamiento" in text_low or "renta" in text_low:
        return SAT_ANEXO24_ACCOUNTS["216.03"]
    return SAT_ANEXO24_ACCOUNTS["216.04"]


def list_editable_category_defaults() -> List[Dict[str, str]]:
    """Return a clean table of default ML category -> SAT Anexo 24 mappings for UI editing."""
    rows: List[Dict[str, str]] = []
    for cat, code in DEFAULT_CATEGORY_TO_ANEXO24.items():
        if cat in ("Nómina (Sueldos y Salarios)", "Complemento de Pago (REP)", "Ingresos / Ventas", "Nota de Crédito / Devolución"):
            continue
        spec = SAT_ANEXO24_ACCOUNTS[code]
        rows.append({
            "Categoría Contable (ML)": cat,
            "Código SAT (Anexo 24)": spec.code,
            "Nombre de Cuenta Contable": spec.name,
        })
    return rows
