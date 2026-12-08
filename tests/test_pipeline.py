"""End-to-end automated tests for SAT CFDI AI Workbench."""

from __future__ import annotations

import io
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.cfdi_parser import detect_and_split_taxpayers, iter_xml_sources, parse_batch
from src.excel_builder import build_multi_client_zip, build_taxpayer_workbook
from src.ml_engine import MODELS_DIR, SATCFDIMLEngine


def test_ml_models_loaded() -> None:
    engine = SATCFDIMLEngine(MODELS_DIR)
    assert engine.is_ready, "ML models should exist under models/*.joblib"
    assert engine.metrics["expense_classifier"]["accuracy"] >= 0.90
    assert engine.metrics["expense_classifier"]["macro_f1"] >= 0.85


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


def test_multi_client_descarga_masiva_end_to_end() -> None:
    demo_zip = PROJECT_ROOT / "sample_data" / "Demo_Descarga_Masiva_SAT_MultiCliente.zip"
    assert demo_zip.exists(), "Demo ZIP must be generated first"

    sources = iter_xml_sources(demo_zip)
    records, errors, dups = parse_batch(sources)
    assert len(errors) == 0
    assert dups == 0
    assert len(records) == 27

    bundles = detect_and_split_taxpayers(records)
    assert len(bundles) == 3, f"Expected 3 taxpayers, got {len(bundles)}"

    rfcs = {b["rfc"]: b for b in bundles}
    assert rfcs["ROCA850412H89"]["tipo_persona"] == "Persona Física"
    assert rfcs["TSI180615KQ4"]["tipo_persona"] == "Persona Moral"
    assert rfcs["MEGL9109204A7"]["tipo_persona"] == "Persona Física"

    # Cross-client invoice between Laura (MEGL9109204A7) -> Tecnología (TSI180615KQ4)
    # must appear as Emitido for Laura AND Recibido for Tecnología!
    assert rfcs["MEGL9109204A7"]["emitidos_count"] == 3
    assert rfcs["TSI180615KQ4"]["recibidos_count"] == 7  # 6 suppliers + 1 from Laura

    engine = SATCFDIMLEngine(MODELS_DIR)
    bundles = [engine.enrich_taxpayer_bundle(b) for b in bundles]

    # Verify key fiscal alerts were caught automatically
    c1_obs = " ".join(a["Observación"] for a in rfcs["ROCA850412H89"]["alerts"])
    assert "efectivo mayor a $2,000" in c1_obs.lower()
    assert "fecha de pago (2024)" in c1_obs.lower()

    c2_obs = " ".join(a["Observación"] for a in rfcs["TSI180615KQ4"]["alerts"])
    assert "ppd sin complemento de pago" in c2_obs.lower()
    assert "duplicado" in c2_obs.lower()

    # Verify multi-client ZIP + live Excel formulas inside each workbook
    zip_bytes, per_client = build_multi_client_zip(bundles)
    assert len(per_client) == 3
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        names = zf.namelist()
        assert "00_Indice_General_Despacho.xlsx" in names
        assert len(names) == 4  # 1 index + 3 client workbooks
        for fname, xbytes in per_client:
            wb = load_workbook(io.BytesIO(xbytes), data_only=False)
            assert "Resumen" in wb.sheetnames
            ws_res = wb["Resumen"]
            formulas = [
                ws_res.cell(r, c).value
                for r in range(1, ws_res.max_row + 1)
                for c in range(1, ws_res.max_column + 1)
                if isinstance(ws_res.cell(r, c).value, str) and ws_res.cell(r, c).value.startswith("=")
            ]
            assert any("SUMIFS(" in f for f in formulas), f"Missing live SUMIFS in {fname}"
            assert any("COUNTIFS(" in f for f in formulas), f"Missing live COUNTIFS in {fname}"


def test_public_official_pac_cfdi40_samples() -> None:
    pub_dir = PROJECT_ROOT / "data" / "public_xml_samples"
    sources = iter_xml_sources(pub_dir)
    records, errors, _ = parse_batch(sources)
    assert len(records) >= 8, f"Expected >= 8 valid public CFDI 4.0 XMLs, got {len(records)}"
    tipos = {r["tipo"] for r in records}
    assert {"I", "N", "P"}.issubset(tipos)


if __name__ == "__main__":
    test_ml_models_loaded()
    test_code_blind_mexican_invoices()
    test_multi_client_descarga_masiva_end_to_end()
    test_public_official_pac_cfdi40_samples()
    print("ALL TESTS PASSED 100%!")
