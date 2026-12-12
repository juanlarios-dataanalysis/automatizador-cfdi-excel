"""End-to-end automated verification & repository hygiene suite."""

from __future__ import annotations

import io
import re
import sys
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.cfdi_parser import detect_and_split_taxpayers, iter_xml_sources, parse_batch, parse_cfdi
from src.excel_builder import DEFAULT_EXCEL_OPTIONS, build_multi_client_zip, build_taxpayer_workbook
from src.ml_engine import MODELS_DIR, SATCFDIMLEngine
from src.privacy_anonymizer import (
    anonymize_feedback_record,
    extract_quality_gated_patterns,
    scrub_pii_text,
)
from src.sat_training_data import _xml_invoice
from src.sat_visor_reconciler import parse_sat_visor_excel, reconcile_against_sat_visor


def test_repo_code_hygiene() -> None:
    """Guarantee zero emojis and zero stray internal references across source & docs."""
    emoji_re = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]")
    forbidden = ("antigravity", "gemini", "juanpablolariosluna", "/scratch/")
    for p in PROJECT_ROOT.rglob("*"):
        if not p.is_file() or ".git" in p.parts or "__pycache__" in p.parts:
            continue
        if p.suffix not in (".py", ".md", ".yml", ".yaml", ".toml"):
            continue
        if p.resolve() == Path(__file__).resolve():
            continue
        txt = p.read_text(encoding="utf-8")
        assert not emoji_re.findall(txt), f"Emoji found in {p}"
        low = txt.lower()
        for kw in forbidden:
            assert kw not in low, f"Forbidden internal token '{kw}' found in {p}"


def test_ml_models_loaded_and_accurate() -> None:
    engine = SATCFDIMLEngine(MODELS_DIR)
    assert engine.is_ready, "Portable NPZ/JSON ML models must exist under models/"
    assert not list(MODELS_DIR.glob("*.joblib")), "No fragile pickle .joblib files should remain"
    assert engine.metrics["expense_classifier"]["accuracy"] >= 0.95
    assert engine.metrics["expense_classifier"]["macro_f1"] >= 0.93


def test_code_blind_mexican_invoices() -> None:
    engine = SATCFDIMLEngine(MODELS_DIR)
    cases = [
        ("HONORARIOS MEDICOS CIRUGIA DE CATARATA", "D01", "Salud y Honorarios Médicos"),
        ("GASOLINA MAGNA 45 LITROS ESTACION PEMEX", "G03", "Combustibles y Lubricantes"),
        ("SERVIDORES CLOUD AWS EC2 HOSTING MENSUAL", "G03", "Tecnología, Software y Telecomunicaciones"),
        ("ENVIO PAQUETERIA NACIONAL ESTAFETA DHL", "G03", "Transporte, Fletes y Logística"),
        ("SUMINISTRO ENERGIA ELECTRICA CFE LUZ", "G03", "Servicios Públicos (Luz, Agua, Gas)"),
    ]
    for desc, uso, expected in cases:
        cat, conf = engine.classify_record({
            "tipo": "I",
            "clave_prod_serv_principal": "01010101",
            "uso_cfdi_cod": uso,
            "conceptos": desc,
            "emisor_nombre": "",
        })
        assert cat == expected, f"Expected '{expected}' for '{desc}', got '{cat}' ({conf:.2f})"
        assert conf >= 0.50


def test_pii_scrubber_and_anonymizer() -> None:
    dirty = (
        "DR. CARLOS PEREZ GOMEZ RFC LASL5510319D3 CURP ROCA850412HDFRRS01 "
        "UUID 6AF514D6-FA99-4B50-B159-137B3152DBF8 correo test@demo.mx factura 984512 "
        "HONORARIOS MEDICOS CIRUGIA CATARATA 12/02/2025"
    )
    cleaned = scrub_pii_text(dirty)
    assert "lasl5510319d3" not in cleaned
    assert "roca850412hdfrrs01" not in cleaned
    assert "6af514d6" not in cleaned
    assert "test@demo.mx" not in cleaned
    assert "984512" not in cleaned
    assert "honorarios medicos cirugia catarata" in cleaned

    anon = anonymize_feedback_record(
        {
            "clave_prod_serv_principal": "85121600",
            "uso_cfdi_cod": "D01",
            "efecto": "Ingreso",
            "iva_16": 0.0,
            "imp_retenidos": 0.0,
            "total_mxn": 5700.00,
            "conceptos": dirty,
        },
        "Salud y Honorarios Médicos",
    )
    assert anon["rango_monto"] == "2k-10k"
    assert "5700" not in str(anon)
    assert "lasl5510319d3" not in str(anon).lower()

    # Verify automatic quality-gated extraction filters out low-confidence or stamping errors
    patterns = extract_quality_gated_patterns([
        {
            "records": [
                {"tipo": "I", "error_timbrado": "NO", "confianza_ml": 0.94, "cuenta_contable": "Salud y Honorarios Médicos", "clave_prod_serv_principal": "85121600", "uso_cfdi_cod": "D01", "efecto": "Ingreso", "total_mxn": 3200.0, "conceptos": dirty},
                {"tipo": "I", "error_timbrado": "SI", "confianza_ml": 0.99, "cuenta_contable": "Salud y Honorarios Médicos", "clave_prod_serv_principal": "85121600", "uso_cfdi_cod": "D01", "efecto": "Ingreso", "total_mxn": 3200.0, "conceptos": "BAD STAMP"},
                {"tipo": "I", "error_timbrado": "NO", "confianza_ml": 0.42, "cuenta_contable": "Papelería y Gastos de Oficina", "clave_prod_serv_principal": "01010101", "uso_cfdi_cod": "G03", "efecto": "Ingreso", "total_mxn": 500.0, "conceptos": "LOW CONF"},
            ]
        }
    ])
    assert len(patterns) == 1
    assert patterns[0]["origen"] == "auto_validado"
    assert "lasl5510319d3" not in str(patterns[0]).lower()


def test_art151_personal_deduction_cash_rule() -> None:
    """Even a $650 MXN medical D01 paid in cash (01) MUST be flagged No procede under Art. 151 LISR."""
    xml_cash_d01 = _xml_invoice(
        uid="11111111-2222-3333-4444-555555555555",
        fecha="2025-03-10",
        tipo="I",
        emisor_rfc="DOCM800101AA1",
        emisor_nom="DR EJEMPLO MEDICO",
        emisor_reg="612",
        receptor_rfc="ROCA850412H89",
        receptor_nom="CARLOS ROBERTO RODRIGUEZ CASTRO",
        receptor_reg="605",
        uso_cfdi="D01",
        metodo="PUE",
        forma="01",
        clave_ps="85121600",
        concepto="CONSULTA MEDICA GENERAL",
        subtotal=650.00,
        iva_rate=0.0,
    ).encode("utf-8")
    rec = parse_cfdi("cash_d01.xml", xml_cash_d01)
    assert rec["base_exenta"] == 650.00
    bundles = detect_and_split_taxpayers([rec])
    engine = SATCFDIMLEngine(MODELS_DIR)
    b0 = engine.enrich_taxpayer_bundle(bundles[0])
    r0 = b0["records"][0]
    assert r0["deduccion_personal_estatus"] == "No procede"
    assert "art. 151" in r0["observacion_fiscal"].lower()


def test_multi_client_sat_excel_and_visor_reconciliation() -> None:
    demo_zip = PROJECT_ROOT / "sample_data" / "Demo_Descarga_Masiva_SAT_MultiCliente.zip"
    assert demo_zip.exists(), "Demo ZIP must exist"

    sources = iter_xml_sources(demo_zip)
    records, errors, dups = parse_batch(sources)
    assert len(errors) == 0 and dups == 0 and len(records) == 27

    bundles = detect_and_split_taxpayers(records)
    assert len(bundles) == 3
    engine = SATCFDIMLEngine(MODELS_DIR)
    bundles = [engine.enrich_taxpayer_bundle(b) for b in bundles]
    by_rfc = {b["rfc"]: b for b in bundles}

    # Build a synthetic official SAT Visor Excel for Client 1 (Ejercicio 2025) with 1 extra missing UUID
    c1 = by_rfc["ROCA850412H89"]
    c1_2025_nom = [r for r in c1["records"] if r["tipo"] == "N" and r["ejercicio"] == 2025]
    assert len(c1_2025_nom) == 4

    wb_v = Workbook()
    ws_d = wb_v.active
    ws_d.title = "DetalleMensual"
    ws_d["E2"] = "Información de ingresos y retenciones por sueldos y salarios\nDetalle Mensual - Ejercicio: 2025"
    ws_d["B8"] = "Nombre:"
    ws_d["D8"] = c1["nombre"]
    ws_d["I8"] = "RFC:"
    ws_d["J8"] = c1["rfc"]
    ws_d["K8"] = "Nombre:"
    ws_d["L8"] = "GRUPO INDUSTRIAL DEL CENTRO S.A. DE C.V."
    ws_d["R8"] = "RFC:"
    ws_d["S8"] = "GIC140210MN5"
    ws_d["B10"] = "Concepto"
    ws_d["G10"] = "Total"
    for m_i, m_name in enumerate(["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"], start=8):
        ws_d.cell(10, m_i, value=m_name)
    ws_d["C12"] = "Comprobantes recibidos"
    ws_d["G12"] = 5  # 4 real + 1 missing in March
    ws_d["H12"] = 2
    ws_d["I12"] = 2
    ws_d["J12"] = 1
    ws_d["C14"] = "Total de ingresos por sueldos y salarios"
    ws_d["G14"] = 92500.00
    ws_d["H14"] = 37000.00
    ws_d["I14"] = 37000.00
    ws_d["J14"] = 18500.00

    ws_u = wb_v.create_sheet("UUIDs")
    u_hdrs = ["UUID", "Versión Nómina", "Fecha Emisión", "Fecha Pago", "Fecha Inicial Pago", "Fecha Final Pago", "Ejercicio", "Periodo", "Error de Timbrado"]
    for ci, h in enumerate(u_hdrs, start=2):
        ws_u.cell(10, ci, value=h)
    for idx, r in enumerate(c1_2025_nom, start=11):
        ws_u.cell(idx, 2, value=r["uuid"].lower())
        ws_u.cell(idx, 3, value="1.2")
        ws_u.cell(idx, 4, value=r["fecha_emision"])
        ws_u.cell(idx, 5, value=r["fecha_pago"])
        ws_u.cell(idx, 6, value=r["fecha_inicial_pago"])
        ws_u.cell(idx, 7, value=r["fecha_final_pago"])
        ws_u.cell(idx, 8, value=2025)
        ws_u.cell(idx, 9, value=r["periodo_mes"])
        ws_u.cell(idx, 10, value="NO")
    # Add 1 missing UUID in March
    ws_u.cell(15, 2, value="aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee")
    ws_u.cell(15, 3, value="1.2")
    ws_u.cell(15, 8, value=2025)
    ws_u.cell(15, 9, value="Marzo")
    ws_u.cell(15, 10, value="NO")

    v_buf = io.BytesIO()
    wb_v.save(v_buf)

    visor_parsed = parse_sat_visor_excel(v_buf.getvalue())
    recon = reconcile_against_sat_visor(c1, visor_parsed)
    assert not recon["cuadrado"]
    assert recon["matched_count"] == 4
    assert len(recon["missing_in_xml"]) == 1
    assert recon["missing_in_xml"][0]["UUID"] == "AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE"

    # Build full SAT Excel with Visor Reconciliation + verify all sheets & live formulas
    c1_xlsx = build_taxpayer_workbook(c1, options=DEFAULT_EXCEL_OPTIONS, visor_reconciliation=recon)
    wb_out = load_workbook(io.BytesIO(c1_xlsx), data_only=False)
    for expected_sheet in [
        "Resumen", "Nómina", "Desglose Nómina", "Detalle Mensual Nómina",
        "UUIDs Nómina", "Facturas", "Detalle Mensual Facturas",
        "Deducciones Personales", "Observaciones", "Conciliación Visor SAT",
    ]:
        assert expected_sheet in wb_out.sheetnames, f"Missing sheet '{expected_sheet}' in {wb_out.sheetnames}"

    # Verify UUID sits up front (Column C) on Nómina and Facturas
    assert wb_out["Nómina"]["C1"].value == "Folio Fiscal (UUID)"
    assert wb_out["Facturas"]["C1"].value == "Folio Fiscal (UUID)"

    # Verify Compact Tax Mode removes all-zero tax columns (e.g. Base IVA 8%, IEPS)
    compact_opts = dict(DEFAULT_EXCEL_OPTIONS, vista_compacta_impuestos=True)
    c1_compact = load_workbook(io.BytesIO(build_taxpayer_workbook(c1, options=compact_opts)), data_only=False)
    fac_hdrs_full = [wb_out["Facturas"].cell(1, c).value for c in range(1, wb_out["Facturas"].max_column + 1)]
    fac_hdrs_compact = [c1_compact["Facturas"].cell(1, c).value for c in range(1, c1_compact["Facturas"].max_column + 1)]
    assert "IVA 8%" in fac_hdrs_full
    assert "IVA 8%" not in fac_hdrs_compact

    # Multi-client ZIP build check
    zip_bytes, per_client = build_multi_client_zip(bundles, reconciliations_by_rfc={c1["rfc"]: recon})
    assert len(per_client) == 3
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        assert "00_Indice_General_Despacho.xlsx" in zf.namelist()
        assert len(zf.namelist()) == 4


def test_public_official_pac_cfdi40_samples() -> None:
    pub_dir = PROJECT_ROOT / "data" / "public_xml_samples"
    sources = iter_xml_sources(pub_dir)
    records, errors, _ = parse_batch(sources)
    assert len(records) >= 8
    tipos = {r["tipo"] for r in records}
    assert {"I", "N", "P"}.issubset(tipos)


if __name__ == "__main__":
    test_repo_code_hygiene()
    test_ml_models_loaded_and_accurate()
    test_code_blind_mexican_invoices()
    test_pii_scrubber_and_anonymizer()
    test_art151_personal_deduction_cash_rule()
    test_multi_client_sat_excel_and_visor_reconciliation()
    test_public_official_pac_cfdi40_samples()
    print("ALL v2.0 SAT ALIGNMENT, ML, PRIVACY & HYGIENE TESTS PASSED 100%!")
