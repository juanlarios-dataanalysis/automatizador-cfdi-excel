"""Comprehensive unit and integration tests for Formal Accounting Policies (SAT Anexo 24)."""

from __future__ import annotations

import io
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.accounting_exporters import (
    NS_BCE,
    NS_CAT,
    NS_PLZ,
    build_standalone_accounting_workbook,
    export_anexo24_xml_zip,
    export_contpaqi_txt,
    export_policies_csv,
)
from src.accounting_policies import AccountingConfig, generate_accounting_ledger
from src.excel_builder import build_taxpayer_workbook


def _make_record(**overrides):
    base = {
        "archivo": "test.xml",
        "version": "4.0",
        "uuid": "11111111-2222-4333-8444-555555555555",
        "tiene_timbre": True,
        "tipo": "I",
        "efecto": "Ingreso",
        "rol_contribuyente": "Emitido",
        "fecha_emision": date(2025, 3, 15),
        "fecha_timbrado": date(2025, 3, 15),
        "fecha_pago": None,
        "ejercicio": 2025,
        "mes_num": 3,
        "periodo_mes": "Marzo",
        "periodo": "",
        "emisor_rfc": "EMP100101AA1",
        "emisor_nombre": "EMPRESA PRUEBA SA DE CV",
        "emisor_canon": "EMPRESA PRUEBA SA DE CV",
        "receptor_rfc": "CLI200202BB2",
        "receptor_nombre": "CLIENTE EJEMPLO SA DE CV",
        "receptor_canon": "CLIENTE EJEMPLO SA DE CV",
        "uso_cfdi_cod": "G03",
        "uso_cfdi": "G03 - Gastos en general",
        "metodo_pago": "PUE",
        "forma_pago_cod": "03",
        "forma_pago": "03 - Transferencia",
        "moneda": "MXN",
        "tipo_cambio": 1.0,
        "conceptos": "Servicios de consultoria",
        "subtotal": 10000.0,
        "descuento": 0.0,
        "base_iva_16": 10000.0,
        "iva_16": 1600.0,
        "base_iva_8": 0.0,
        "iva_8": 0.0,
        "base_iva_0": 0.0,
        "base_exenta": 0.0,
        "ieps_trasladado": 0.0,
        "imp_trasladados": 1600.0,
        "iva_trasladado": 1600.0,
        "imp_retenidos": 0.0,
        "isr_retenido_fac": 0.0,
        "iva_retenido_fac": 0.0,
        "ieps_retenido_fac": 0.0,
        "total": 11600.0,
        "total_mxn": 11600.0,
        "cuenta_contable": "Servicios Profesionales y Consultoría",
        "perc_grav": 0.0,
        "perc_exen": 0.0,
        "otros_pagos": 0.0,
        "ded_isr": 0.0,
        "ded_imss": 0.0,
        "ded_otras": 0.0,
        "desglose_nomina": [],
        "pagos_rep": [],
        "estatus": "Vigente",
    }
    base.update(overrides)
    return base


def _bundle(records, rfc="EMP100101AA1", name="EMPRESA PRUEBA SA DE CV"):
    return {
        "rfc": rfc,
        "nombre": name,
        "tipo_persona": "Persona Moral" if len(rfc) == 12 else "Persona Física",
        "ejercicios": sorted({r["ejercicio"] for r in records if r.get("ejercicio")}),
        "total_cfdis": len(records),
        "records": records,
        "alerts": [],
    }


def test_pue_income_and_resico_withholding_expense_exact_balance() -> None:
    """Verify PUE cash sale + received RESICO 1.25% ISR & 2/3 VAT withholding expense."""
    sale_pue = _make_record(
        uuid="AAAAAAAA-1111-4111-8111-111111111111",
        rol_contribuyente="Emitido",
        metodo_pago="PUE",
        forma_pago_cod="03",
        subtotal=10000.0,
        iva_trasladado=1600.0,
        total=11600.0,
        total_mxn=11600.0,
    )
    resico_exp = _make_record(
        uuid="BBBBBBBB-2222-4222-8222-222222222222",
        rol_contribuyente="Recibido",
        emisor_rfc="PEGA8505128K4",  # 13 chars -> PF -> 601.34 Honorarios PF
        emisor_nombre="CONSULTOR RESICO PF",
        emisor_canon="CONSULTOR RESICO PF",
        receptor_rfc="EMP100101AA1",
        metodo_pago="PUE",
        forma_pago_cod="03",
        conceptos="Honorarios profesionales asesoria fiscal RESICO",
        cuenta_contable="Servicios Profesionales y Consultoría",
        subtotal=10000.0,
        iva_trasladado=1600.0,
        isr_retenido_fac=125.00,
        iva_retenido_fac=1066.67,
        imp_retenidos=1191.67,
        total=10408.33,
        total_mxn=10408.33,
    )

    ledger = generate_accounting_ledger(_bundle([sale_pue, resico_exp]))
    assert ledger.audit_summary["all_balanced"] is True
    assert ledger.audit_summary["variance"] == 0.0
    assert ledger.audit_summary["counts_by_type"] == {"Ingreso": 1, "Egreso": 1, "Diario": 0}

    pol_sale = next(p for p in ledger.policies if p.policy_type_code == 1)
    assert pol_sale.total_debit == Decimal("11600.00")
    assert pol_sale.total_credit == Decimal("11600.00")
    assert any(l.account_code == "208.01" and l.credit == Decimal("1600.00") for l in pol_sale.lines)

    pol_exp = next(p for p in ledger.policies if p.policy_type_code == 2)
    assert pol_exp.total_debit == Decimal("11600.00")
    assert pol_exp.total_credit == Decimal("11600.00")
    assert any(l.account_code == "601.34" and l.debit == Decimal("10000.00") for l in pol_exp.lines)
    assert any(l.account_code == "118.01" and l.debit == Decimal("1600.00") for l in pol_exp.lines)
    assert any(l.account_code == "216.04" and l.credit == Decimal("125.00") for l in pol_exp.lines)
    assert any(l.account_code == "216.10" and l.credit == Decimal("1066.67") for l in pol_exp.lines)
    assert any(l.account_code == "102.01" and l.credit == Decimal("10408.33") for l in pol_exp.lines)


def test_ppd_accrual_and_rep_proportional_vat_reclassification() -> None:
    """Verify PPD Diario accrual + REP 2.0 cash-flow VAT reclassification (209->208 & 119->118)."""
    sale_ppd_uuid = "CCCCCCCC-3333-4333-8333-333333333333"
    sale_ppd = _make_record(
        uuid=sale_ppd_uuid,
        rol_contribuyente="Emitido",
        metodo_pago="PPD",
        forma_pago_cod="99",
        subtotal=20000.0,
        base_iva_16=20000.0,
        iva_16=3200.0,
        iva_trasladado=3200.0,
        total=23200.0,
        total_mxn=23200.0,
        fecha_emision=date(2025, 3, 5),
    )
    rep_in = _make_record(
        uuid="DDDDDDDD-4444-4444-8444-444444444444",
        tipo="P",
        efecto="Pago",
        rol_contribuyente="Emitido",
        metodo_pago="",
        forma_pago_cod="",
        subtotal=0.0,
        iva_trasladado=0.0,
        total=0.0,
        total_mxn=0.0,
        fecha_emision=date(2025, 4, 10),
        mes_num=4,
        pagos_rep=[{
            "fecha_pago": date(2025, 4, 10),
            "forma_pago_cod": "03",
            "id_documento": sale_ppd_uuid,
            "parcialidad": 1,
            "imp_pagado": 11600.0,
            "iva_pagado": 1600.0,
            "saldo_anterior": 23200.0,
            "saldo_insoluto": 11600.0,
        }],
    )
    exp_ppd_uuid = "EEEEEEEE-5555-4555-8555-555555555555"
    exp_ppd = _make_record(
        uuid=exp_ppd_uuid,
        rol_contribuyente="Recibido",
        emisor_rfc="PROV900101CC3",
        emisor_nombre="PROVEEDOR NUBE SA",
        emisor_canon="PROVEEDOR NUBE SA",
        receptor_rfc="EMP100101AA1",
        metodo_pago="PPD",
        forma_pago_cod="99",
        cuenta_contable="Tecnología, Software y Telecomunicaciones",
        conceptos="Suscripcion anual servidor nube",
        subtotal=10000.0,
        base_iva_16=10000.0,
        iva_16=1600.0,
        iva_trasladado=1600.0,
        total=11600.0,
        total_mxn=11600.0,
        fecha_emision=date(2025, 3, 12),
    )
    rep_out = _make_record(
        uuid="FFFFFFFF-6666-4666-8666-666666666666",
        tipo="P",
        efecto="Pago",
        rol_contribuyente="Recibido",
        emisor_rfc="PROV900101CC3",
        emisor_nombre="PROVEEDOR NUBE SA",
        emisor_canon="PROVEEDOR NUBE SA",
        receptor_rfc="EMP100101AA1",
        metodo_pago="",
        forma_pago_cod="",
        subtotal=0.0,
        iva_trasladado=0.0,
        total=0.0,
        total_mxn=0.0,
        fecha_emision=date(2025, 4, 15),
        mes_num=4,
        pagos_rep=[{
            "fecha_pago": date(2025, 4, 15),
            "forma_pago_cod": "03",
            "id_documento": exp_ppd_uuid,
            "parcialidad": 1,
            "imp_pagado": 11600.0,
            "iva_pagado": 1600.0,
            "saldo_anterior": 11600.0,
            "saldo_insoluto": 0.0,
        }],
    )

    ledger = generate_accounting_ledger(_bundle([sale_ppd, rep_in, exp_ppd, rep_out]))
    assert ledger.audit_summary["all_balanced"] is True
    assert ledger.audit_summary["rep_iva_collected"] == 1600.0
    assert ledger.audit_summary["rep_iva_paid"] == 1600.0

    tb = {r.account_code: r for r in ledger.trial_balance}
    assert tb["105.01"].final_balance == Decimal("11600.00")  # Half still unpaid
    assert tb["209.01"].final_balance == Decimal("1600.00")   # Pending VAT reduced by half
    assert tb["208.01"].final_balance == Decimal("1600.00")   # Collected VAT recognized
    assert tb["201.01"].final_balance == Decimal("0.00")      # Supplier fully paid
    assert tb["119.01"].final_balance == Decimal("0.00")      # Pending input VAT cleared
    assert tb["118.01"].final_balance == Decimal("1600.00")   # Paid input VAT recognized

    # Monthly rolling trial balance carries March ending balance into April initial balance
    tb_mar = {r.account_code: r for r in ledger.monthly_trial_balances[(2025, 3)]}
    tb_apr = {r.account_code: r for r in ledger.monthly_trial_balances[(2025, 4)]}
    assert tb_mar["105.01"].final_balance == Decimal("23200.00")
    assert tb_apr["105.01"].initial_balance == Decimal("23200.00")
    assert tb_apr["105.01"].final_balance == Decimal("11600.00")


def test_payroll_employer_and_employee_balanced() -> None:
    """Verify Employer (Emitido) & Employee (Recibido) Nomina 1.2 entries balance to $0.00."""
    nom_emp = _make_record(
        uuid="12345678-1111-4111-8111-1234567890AB",
        tipo="N",
        efecto="Nómina",
        rol_contribuyente="Emitido",
        fecha_emision=date(2025, 12, 20),
        fecha_pago=date(2025, 12, 20),
        mes_num=12,
        periodo="01/12/2025 al 15/12/2025",
        perc_grav=46000.0,
        perc_exen=4000.0,
        otros_pagos=0.0,
        ded_isr=4500.0,
        ded_imss=1500.0,
        ded_otras=0.0,
        total=44000.0,
        total_mxn=44000.0,
        desglose_nomina=[
            {"Sección": "Percepción", "Clave SAT": "001", "Concepto": "Sueldo", "Importe": 40000.0},
            {"Sección": "Percepción", "Clave SAT": "002", "Concepto": "Aguinaldo", "Importe": 10000.0},
        ],
    )
    ledger_emp = generate_accounting_ledger(_bundle([nom_emp]))
    assert ledger_emp.audit_summary["all_balanced"] is True
    pol = ledger_emp.policies[0]
    assert pol.policy_type_code == 2  # Egreso
    assert any(l.account_code == "601.01" and l.debit == Decimal("40000.00") for l in pol.lines)
    assert any(l.account_code == "601.06" and l.debit == Decimal("10000.00") for l in pol.lines)
    assert any(l.account_code == "216.01" and l.credit == Decimal("4500.00") for l in pol.lines)
    assert any(l.account_code == "216.11" and l.credit == Decimal("1500.00") for l in pol.lines)
    assert any(l.account_code == "102.01" and l.credit == Decimal("44000.00") for l in pol.lines)

    # Employee side
    nom_worker = dict(nom_emp, rol_contribuyente="Recibido")
    ledger_w = generate_accounting_ledger(_bundle([nom_worker], rfc="MECA8405128K4", name="TRABAJADOR DEMO"))
    assert ledger_w.audit_summary["all_balanced"] is True
    pol_w = ledger_w.policies[0]
    assert pol_w.policy_type_code == 1  # Ingreso
    assert any(l.account_code == "401.38" and l.credit == Decimal("50000.00") for l in pol_w.lines)
    assert any(l.account_code == "113.06" and l.debit == Decimal("4500.00") for l in pol_w.lines)


def test_credit_note_fixed_asset_detailed_subaccounts_cancelled_and_exporters() -> None:
    """Verify Credit Note, Fixed Asset I04, Detailed RFC subaccounts, Cancelled filter, XML/TXT/Excel."""
    laptop_i04 = _make_record(
        uuid="99999999-1111-4111-8111-111111111111",
        rol_contribuyente="Recibido",
        emisor_rfc="TECH010101AA1",
        emisor_nombre="TECNOLOGIA NACIONAL SA",
        emisor_canon="TECNOLOGIA NACIONAL SA",
        receptor_rfc="EMP100101AA1",
        uso_cfdi_cod="I04",
        metodo_pago="PPD",
        forma_pago_cod="99",
        cuenta_contable="Tecnología, Software y Telecomunicaciones",
        conceptos="Laptop estacion de trabajo",
        subtotal=25000.0,
        iva_trasladado=4000.0,
        total=29000.0,
        total_mxn=29000.0,
    )
    credit_note = _make_record(
        uuid="88888888-2222-4222-8222-222222222222",
        tipo="E",
        efecto="Egreso",
        rol_contribuyente="Emitido",
        metodo_pago="PUE",
        forma_pago_cod="03",
        conceptos="Devolucion parcial servicio",
        subtotal=1000.0,
        iva_trasladado=160.0,
        total=1160.0,
        total_mxn=1160.0,
    )
    cancelled = _make_record(
        uuid="77777777-3333-4333-8333-333333333333",
        estatus="Cancelado",
        total=99999.0,
    )

    cfg = AccountingConfig(
        mode="cfdi_cashflow",
        counterparty_mode="detailed",
        bank_account_code="102.01",
        bank_account_name="BBVA Cuenta Operativa",
    )
    b = _bundle([laptop_i04, credit_note, cancelled])
    ledger = generate_accounting_ledger(b, config=cfg)

    assert ledger.audit_summary["all_balanced"] is True
    assert ledger.audit_summary["total_policies"] == 2
    assert len(ledger.excluded_records) == 1
    assert ledger.excluded_records[0]["uuid"] == "77777777-3333-4333-8333-333333333333"

    # Fixed asset I04 mapped to 156.01 + detailed supplier subaccount 201.01.001
    pol_laptop = next(p for p in ledger.policies if p.uuid_cfdi == "99999999-1111-4111-8111-111111111111")
    assert any(l.account_code == "156.01" and l.debit == Decimal("25000.00") for l in pol_laptop.lines)
    assert any(l.account_code == "201.01.001" and l.credit == Decimal("29000.00") for l in pol_laptop.lines)

    # 1. Verify official SAT Anexo 24 v1.3 XML ZIP
    xml_zip_bytes = export_anexo24_xml_zip(ledger)
    with zipfile.ZipFile(io.BytesIO(xml_zip_bytes)) as zf:
        names = set(zf.namelist())
        assert "EMP100101AA1202503CT.xml" in names
        assert "EMP100101AA1202503BN.xml" in names
        assert "EMP100101AA1202503PL.xml" in names

        cat_root = ET.fromstring(zf.read("EMP100101AA1202503CT.xml"))
        assert cat_root.tag == f"{{{NS_CAT}}}Catalogo"
        assert cat_root.attrib["Version"] == "1.3"
        assert any(el.attrib.get("NumCta") == "201.01.001" and el.attrib.get("CodAgrup") == "201.01" for el in cat_root)

        bn_root = ET.fromstring(zf.read("EMP100101AA1202503BN.xml"))
        assert bn_root.tag == f"{{{NS_BCE}}}Balanza"
        assert bn_root.attrib["TipoEnvio"] == "N"

        pl_root = ET.fromstring(zf.read("EMP100101AA1202503PL.xml"))
        assert pl_root.tag == f"{{{NS_PLZ}}}Polizas"
        comp_nals = [el for el in pl_root.iter() if el.tag == f"{{{NS_PLZ}}}CompNal"]
        assert any(el.attrib.get("UUID_CFDI") == "99999999-1111-4111-8111-111111111111" for el in comp_nals)

    # 2. Verify CONTPAQi TXT layout
    txt = export_contpaqi_txt(ledger).decode("utf-8")
    assert "P|20250315|3|1|0|" in txt
    assert "M|15601|" in txt
    assert "M|20101001|" in txt

    # 3. Verify CSV export
    csv_txt = export_policies_csv(ledger).decode("utf-8-sig")
    assert "Folio Póliza" in csv_txt
    assert "99999999-1111-4111-8111-111111111111" in csv_txt

    # 4. Verify Standalone & Integrated Excel Workbooks
    wb_standalone = load_workbook(io.BytesIO(build_standalone_accounting_workbook(ledger)))
    assert set(wb_standalone.sheetnames) == {
        "Pólizas Contables", "Balanza de Comprobación", "Estado de Resultados", "Catálogo Anexo 24"
    }

    wb_full = load_workbook(io.BytesIO(build_taxpayer_workbook(b, accounting_ledger=ledger)))
    for expected_sheet in ("Pólizas Contables", "Balanza de Comprobación", "Estado de Resultados", "Catálogo Anexo 24"):
        assert expected_sheet in wb_full.sheetnames
