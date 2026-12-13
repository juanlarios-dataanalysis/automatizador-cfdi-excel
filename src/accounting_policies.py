"""
Pure-Python Double-Entry Formal Accounting Engine (Mexican SAT Anexo 24 Standard).

Generates mathematically balanced accounting policies ("Polizas de Ingreso,
Egreso y Diario"), Chart of Accounts ("Catalogo de Cuentas"), Trial Balance
("Balanza de Comprobacion"), and Preliminary Income Statement ("Estado de
Resultados") directly from parsed SAT CFDI 3.3 / 4.0, Nomina 1.2, and
Payment Complement (REP 1.0 / 2.0) records.

Design invariants:
  - Zero Streamlit or web-framework dependencies (100% portable to desktop apps).
  - Exact fixed-point Decimal arithmetic (`ROUND_HALF_UP`, 0.01 MXN) guaranteeing
    `sum(debits) == sum(credits)` on every single policy and on the Trial Balance.
  - Full Mexican VAT cash-basis vs. accrual separation:
      * PUE -> immediate cash/bank + paid/collected VAT (118.01 / 208.01)
      * PPD -> accrual Diario entry (105.01 / 201.01 + pending VAT 119.01 / 209.01)
      * REP 2.0 -> cash-flow Ingreso/Egreso clearing receivables/payables and
        automatically reclassifying proportional paid VAT (119.01->118.01 or 209.01->208.01).
  - Supports RESICO 1.25% / Honorarios 10% ISR withholdings, 2/3 VAT withholdings,
    Credit Notes (Type E), Employer & Employee Payroll (Type N by FechaPago),
    Global vs. Per-RFC Counterparty subaccounts, and cancelled CFDI exclusion.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Tuple

from .anexo24_catalog import (
    SAT_ANEXO24_ACCOUNTS,
    get_account_spec,
    get_sat_group_code,
    resolve_expense_account,
    resolve_withheld_isr_account,
)

ZERO = Decimal("0.00")
CENT = Decimal("0.01")
ROUNDING_GUARD_LIMIT = Decimal("0.05")

POLICY_TYPE_LABELS: Dict[int, str] = {
    1: "Ingreso",
    2: "Egreso",
    3: "Diario",
}

POLICY_TYPE_PREFIX: Dict[int, str] = {
    1: "ING",
    2: "EGR",
    3: "DIA",
}


def _d(val: Any) -> Decimal:
    """Convert numeric input to exact 2-decimal MXN Decimal."""
    if val is None or val == "":
        return ZERO
    if isinstance(val, Decimal):
        return val.quantize(CENT, rounding=ROUND_HALF_UP)
    try:
        return Decimal(str(float(val))).quantize(CENT, rounding=ROUND_HALF_UP)
    except (ValueError, TypeError):
        return ZERO


def _scale_mxn(val: Any, fx: Decimal) -> Decimal:
    """Convert an amount in invoice currency to MXN rounded to exact cents."""
    amt = _d(val)
    if fx == Decimal("1.00") or fx <= ZERO:
        return amt
    return (amt * fx).quantize(CENT, rounding=ROUND_HALF_UP)


@dataclass
class AccountingConfig:
    """Configurable accounting engine preferences (mirrors industry best practices)."""

    mode: str = "cfdi_cashflow"          # "cfdi_cashflow" (PUE cash + PPD accrual + REP) | "accrual_only"
    counterparty_mode: str = "global"    # "global" (105.01 / 201.01) | "detailed" (per-RFC subaccounts)
    bank_account_code: str = "102.01"
    bank_account_name: str = "Bancos nacionales"
    separate_credit_card: bool = True    # FormaPago "04" -> 205.01 Acreedores diversos
    custom_category_accounts: Dict[str, Tuple[str, str]] = field(default_factory=dict)
    exclude_cancelled: bool = True


@dataclass
class JournalLine:
    """Single Debit or Credit entry line inside an Accounting Policy."""

    account_code: str
    sat_group_code: str
    account_name: str
    concept: str
    debit: Decimal = ZERO
    credit: Decimal = ZERO
    uuid_cfdi: str = ""
    counterparty_rfc: str = ""
    cfdi_total: Decimal = ZERO
    payment_method_code: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "account_code": self.account_code,
            "sat_group_code": self.sat_group_code,
            "account_name": self.account_name,
            "concept": self.concept,
            "debit": float(self.debit),
            "credit": float(self.credit),
            "uuid_cfdi": self.uuid_cfdi,
            "counterparty_rfc": self.counterparty_rfc,
            "cfdi_total": float(self.cfdi_total),
            "payment_method_code": self.payment_method_code,
        }


@dataclass
class AccountingPolicy:
    """Complete double-entry accounting policy ("Poliza Contable")."""

    policy_id: str
    policy_type_code: int      # 1 = Ingreso, 2 = Egreso, 3 = Diario
    policy_type_label: str
    policy_number: int
    date_iso: str
    year: int
    month: int
    concept: str
    uuid_cfdi: str
    counterparty_rfc: str
    counterparty_name: str
    cfdi_effect: str
    payment_method: str        # PUE, PPD, REP, Nomina
    payment_form_code: str
    lines: List[JournalLine]
    total_debit: Decimal
    total_credit: Decimal
    is_balanced: bool
    notes: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "policy_id": self.policy_id,
            "policy_type_code": self.policy_type_code,
            "policy_type_label": self.policy_type_label,
            "policy_number": self.policy_number,
            "date_iso": self.date_iso,
            "year": self.year,
            "month": self.month,
            "concept": self.concept,
            "uuid_cfdi": self.uuid_cfdi,
            "counterparty_rfc": self.counterparty_rfc,
            "counterparty_name": self.counterparty_name,
            "cfdi_effect": self.cfdi_effect,
            "payment_method": self.payment_method,
            "payment_form_code": self.payment_form_code,
            "total_debit": float(self.total_debit),
            "total_credit": float(self.total_credit),
            "is_balanced": self.is_balanced,
            "notes": self.notes,
            "lines": [ln.to_dict() for ln in self.lines],
        }


@dataclass
class ChartAccount:
    """Active Chart of Accounts entry compliant with SAT Anexo 24 CatalogoCuentas."""

    account_code: str
    sat_group_code: str
    name: str
    parent_code: str
    level: int
    nature: str   # "D" or "A"
    group: str


@dataclass
class TrialBalanceRow:
    """Single row of the Trial Balance ("Balanza de Comprobacion")."""

    account_code: str
    sat_group_code: str
    name: str
    nature: str
    group: str
    initial_balance: Decimal
    debits: Decimal
    credits: Decimal
    final_balance: Decimal


@dataclass
class IncomeStatementSummary:
    """Preliminary Income Statement ("Estado de Resultados Preliminar")."""

    gross_revenue: Decimal
    sales_returns_discounts: Decimal
    net_revenue: Decimal
    cost_of_sales: Decimal
    gross_profit: Decimal
    operating_expenses: Decimal
    payroll_expenses: Decimal
    financing_expenses: Decimal
    financing_income: Decimal
    operating_profit: Decimal
    pretax_profit: Decimal


@dataclass
class AccountingLedgerBundle:
    """Complete generated formal accounting ledger for a single taxpayer."""

    rfc: str
    taxpayer_name: str
    person_type: str
    years: List[int]
    months: List[Tuple[int, int]]
    config: AccountingConfig
    policies: List[AccountingPolicy]
    chart_of_accounts: List[ChartAccount]
    trial_balance: List[TrialBalanceRow]
    monthly_trial_balances: Dict[Tuple[int, int], List[TrialBalanceRow]]
    income_statement: IncomeStatementSummary
    excluded_records: List[Dict[str, Any]]
    audit_summary: Dict[str, Any]


class _ChartRegistry:
    """Tracks every account used during generation and assigns deterministic subaccounts."""

    def __init__(self, config: AccountingConfig) -> None:
        self.config = config
        self.accounts: Dict[str, ChartAccount] = {}
        self._sub_map: Dict[Tuple[str, str], Tuple[str, str]] = {}
        self._sub_seq: Dict[str, int] = defaultdict(int)

    def register(self, account_code: str, name: str = "", sat_group_code: str = "") -> ChartAccount:
        clean = str(account_code or "").strip()
        if clean in self.accounts:
            return self.accounts[clean]
        spec = get_account_spec(clean, name)
        sat_grp = sat_group_code or get_sat_group_code(clean)
        parts = clean.split(".")
        if len(parts) == 3:
            parent_code = f"{parts[0]}.{parts[1]}"
            level = 3
            self.register(parent_code)
        elif len(parts) == 2:
            parent_code = parts[0]
            level = 2
            self.register(parent_code)
        else:
            parent_code = ""
            level = 1

        acct = ChartAccount(
            account_code=clean,
            sat_group_code=sat_grp,
            name=(name.strip() or spec.name),
            parent_code=parent_code,
            level=level,
            nature=spec.nature,
            group=spec.group,
        )
        self.accounts[clean] = acct
        return acct

    def counterparty_account(self, role: str, cp_rfc: str, cp_name: str) -> Tuple[str, str, str]:
        """
        Return (account_code, sat_group_code, account_name) for Clients (105.01/02)
        or Suppliers (201.01/02) in either global or detailed per-RFC mode.
        """
        rfc_u = (cp_rfc or "").strip().upper()
        is_foreign = rfc_u == "XEXX010101000"
        if role == "client":
            base_code = "105.02" if is_foreign else "105.01"
        else:
            base_code = "201.02" if is_foreign else "201.01"
        base_spec = SAT_ANEXO24_ACCOUNTS[base_code]

        if self.config.counterparty_mode != "detailed" or not rfc_u:
            self.register(base_code, base_spec.name, base_code)
            return base_code, base_code, base_spec.name

        key = (base_code, rfc_u)
        if key not in self._sub_map:
            self._sub_seq[base_code] += 1
            sub_code = f"{base_code}.{self._sub_seq[base_code]:03d}"
            clean_name = (cp_name or rfc_u).strip()[:64]
            full_name = f"{clean_name} ({rfc_u})"
            self._sub_map[key] = (sub_code, full_name)
            self.register(sub_code, full_name, base_code)
        sub_code, full_name = self._sub_map[key]
        return sub_code, base_code, full_name

    def settlement_account(self, forma_pago_cod: str, is_expense: bool) -> Tuple[str, str, str]:
        """Resolve Cash (101.01), Credit Card Liability (205.01), or Bank Account (102.01)."""
        fp = (forma_pago_cod or "").strip()
        if fp == "01":
            spec = SAT_ANEXO24_ACCOUNTS["101.01"]
            self.register(spec.code, spec.name, spec.code)
            return spec.code, spec.code, spec.name
        if is_expense and fp == "04" and self.config.separate_credit_card:
            spec = SAT_ANEXO24_ACCOUNTS["205.01"]
            self.register(spec.code, spec.name, spec.code)
            return spec.code, spec.code, spec.name
        b_code = self.config.bank_account_code.strip() or "102.01"
        b_sat = get_sat_group_code(b_code)
        b_name = self.config.bank_account_name.strip() or "Bancos nacionales"
        self.register(b_code, b_name, b_sat)
        return b_code, b_sat, b_name

    def sorted_accounts(self) -> List[ChartAccount]:
        return sorted(self.accounts.values(), key=lambda a: a.account_code)


def _record_date(rec: Dict[str, Any]) -> date:
    """Choose the authoritative accounting date (FechaPago for payroll/REP, FechaEmision otherwise)."""
    if rec.get("tipo") == "N" and isinstance(rec.get("fecha_pago"), date):
        return rec["fecha_pago"]
    if rec.get("tipo") == "P":
        pagos = rec.get("pagos_rep") or []
        if pagos and isinstance(pagos[0].get("fecha_pago"), date):
            return pagos[0]["fecha_pago"]
    if isinstance(rec.get("fecha_emision"), date):
        return rec["fecha_emision"]
    if isinstance(rec.get("fecha_timbrado"), date):
        return rec["fecha_timbrado"]
    return date.today()


def _finalize_policy(
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    policy_type_code: int,
    dt: date,
    concept: str,
    uuid_cfdi: str,
    counterparty_rfc: str,
    counterparty_name: str,
    cfdi_effect: str,
    payment_method: str,
    payment_form_code: str,
    raw_lines: List[JournalLine],
    notes: str = "",
) -> Optional[AccountingPolicy]:
    """Consolidate non-zero lines, apply <=0.05 MXN rounding guard, and enforce strict balance."""
    lines = [ln for ln in raw_lines if ln.debit > ZERO or ln.credit > ZERO]
    if not lines:
        return None

    for ln in lines:
        registry.register(ln.account_code, ln.account_name, ln.sat_group_code)

    tot_d = sum((ln.debit for ln in lines), ZERO)
    tot_c = sum((ln.credit for ln in lines), ZERO)
    diff = (tot_d - tot_c).quantize(CENT, rounding=ROUND_HALF_UP)

    extra_note = notes
    if diff != ZERO and abs(diff) <= ROUNDING_GUARD_LIMIT:
        if diff > ZERO:
            spec = SAT_ANEXO24_ACCOUNTS["702.01"]
            registry.register(spec.code, spec.name, spec.code)
            lines.append(
                JournalLine(
                    account_code=spec.code,
                    sat_group_code=spec.code,
                    account_name=spec.name,
                    concept="Ajuste por redondeo de centavos en CFDI",
                    credit=diff,
                    uuid_cfdi=uuid_cfdi,
                    counterparty_rfc=counterparty_rfc,
                    cfdi_total=ZERO,
                )
            )
            tot_c += diff
        else:
            adj = abs(diff)
            spec = SAT_ANEXO24_ACCOUNTS["701.10"]
            registry.register(spec.code, spec.name, spec.code)
            lines.append(
                JournalLine(
                    account_code=spec.code,
                    sat_group_code=spec.code,
                    account_name=spec.name,
                    concept="Ajuste por redondeo de centavos en CFDI",
                    debit=adj,
                    uuid_cfdi=uuid_cfdi,
                    counterparty_rfc=counterparty_rfc,
                    cfdi_total=ZERO,
                )
            )
            tot_d += adj
        extra_note = (f"{extra_note} | " if extra_note else "") + f"Ajuste automático por redondeo CFDI (${abs(diff):.2f})"

    key = (dt.year, dt.month, policy_type_code)
    counters[key] = counters.get(key, 0) + 1
    num = counters[key]
    pol_id = f"{POLICY_TYPE_PREFIX[policy_type_code]}-{dt.year}{dt.month:02d}-{num:04d}"

    return AccountingPolicy(
        policy_id=pol_id,
        policy_type_code=policy_type_code,
        policy_type_label=POLICY_TYPE_LABELS[policy_type_code],
        policy_number=num,
        date_iso=dt.strftime("%Y-%m-%d"),
        year=dt.year,
        month=dt.month,
        concept=concept[:240],
        uuid_cfdi=uuid_cfdi,
        counterparty_rfc=counterparty_rfc,
        counterparty_name=counterparty_name,
        cfdi_effect=cfdi_effect,
        payment_method=payment_method,
        payment_form_code=payment_form_code,
        lines=lines,
        total_debit=tot_d.quantize(CENT, rounding=ROUND_HALF_UP),
        total_credit=tot_c.quantize(CENT, rounding=ROUND_HALF_UP),
        is_balanced=(tot_d == tot_c),
        notes=extra_note,
    )


def _fx_rate(rec: Dict[str, Any]) -> Tuple[Decimal, str]:
    moneda = str(rec.get("moneda") or "MXN").strip().upper()
    if moneda == "MXN":
        return Decimal("1.00"), ""
    tc = _d(rec.get("tipo_cambio") or 1.0)
    if tc <= ZERO:
        tc = Decimal("1.00")
    return tc, f" ({moneda} TC {tc})"


def _build_emitted_income_policy(
    rec: Dict[str, Any],
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    config: AccountingConfig,
) -> Optional[AccountingPolicy]:
    """Generate Ingreso (PUE) or Diario accrual (PPD) policy for an emitted Type I CFDI."""
    dt = _record_date(rec)
    fx, fx_tag = _fx_rate(rec)
    uuid = rec["uuid"]
    cp_rfc = rec.get("receptor_rfc", "")
    cp_nom = rec.get("receptor_canon", rec.get("receptor_nombre", cp_rfc))
    metodo = (rec.get("metodo_pago") or "PUE").upper()
    forma = (rec.get("forma_pago_cod") or "").strip()
    is_cash = (config.mode == "cfdi_cashflow") and (metodo == "PUE") and (forma != "99")

    subtotal = _scale_mxn(rec.get("subtotal", 0.0), fx)
    descuento = _scale_mxn(rec.get("descuento", 0.0), fx)
    iva = _scale_mxn(rec.get("iva_trasladado", 0.0), fx)
    ieps = _scale_mxn(rec.get("ieps_trasladado", 0.0), fx)
    isr_ret = _scale_mxn(rec.get("isr_retenido_fac", 0.0), fx)
    iva_ret = _scale_mxn(rec.get("iva_retenido_fac", 0.0), fx)
    ieps_ret = _scale_mxn(rec.get("ieps_retenido_fac", 0.0), fx)
    total = _scale_mxn(rec.get("total", 0.0), fx)

    # Reconcile total_mxn fallback if header Total was missing or rounded
    if total <= ZERO and subtotal > ZERO:
        total = max(ZERO, subtotal - descuento + iva + ieps - isr_ret - iva_ret - ieps_ret)

    lines: List[JournalLine] = []
    short_desc = (rec.get("conceptos") or "Venta o prestación de servicios")[:95]

    # 1. Debit Bank/Cash (PUE) or Client Receivable (PPD)
    if is_cash:
        c_code, c_sat, c_name = registry.settlement_account(forma, is_expense=False)
        pol_type = 1  # Ingreso
        pol_concept = f"Cobro factura PUE a {cp_nom} · {short_desc}{fx_tag}"
        iva_code = "208.01"
        ieps_code = "208.02"
    else:
        c_code, c_sat, c_name = registry.counterparty_account("client", cp_rfc, cp_nom)
        pol_type = 3  # Diario (Provision)
        pol_concept = f"Provisión venta PPD a {cp_nom} · {short_desc}{fx_tag}"
        iva_code = "209.01"
        ieps_code = "209.02"

    lines.append(
        JournalLine(
            account_code=c_code,
            sat_group_code=c_sat,
            account_name=c_name,
            concept=f"{'Cobro' if is_cash else 'Cuenta por cobrar'} · {cp_nom}",
            debit=total,
            uuid_cfdi=uuid,
            counterparty_rfc=cp_rfc,
            cfdi_total=total,
            payment_method_code=forma,
        )
    )

    # 2. Debit Discounts on Sales (if any) & Customer Tax Withholdings (Assets in our favor)
    if descuento > ZERO:
        spec_d = SAT_ANEXO24_ACCOUNTS["402.01"]
        lines.append(
            JournalLine(
                account_code=spec_d.code,
                sat_group_code=spec_d.code,
                account_name=spec_d.name,
                concept=f"Descuento otorgado · {cp_nom}",
                debit=descuento,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )
    if isr_ret > ZERO:
        spec_r = SAT_ANEXO24_ACCOUNTS["113.06"]
        lines.append(
            JournalLine(
                account_code=spec_r.code,
                sat_group_code=spec_r.code,
                account_name="ISR retenido por clientes acreditable",
                concept=f"Retención ISR efectuada por {cp_nom}",
                debit=isr_ret,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )
    if (iva_ret + ieps_ret) > ZERO:
        spec_ir = SAT_ANEXO24_ACCOUNTS["113.07"]
        lines.append(
            JournalLine(
                account_code=spec_ir.code,
                sat_group_code=spec_ir.code,
                account_name=spec_ir.name,
                concept=f"Retención IVA efectuada por {cp_nom}",
                debit=(iva_ret + ieps_ret),
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )

    # 3. Credit Revenue split cleanly by SAT VAT rate (general 16%/8%, 0%, exempt)
    base_gen = _scale_mxn(rec.get("base_iva_16", 0.0) + rec.get("base_iva_8", 0.0), fx)
    base_0 = _scale_mxn(rec.get("base_iva_0", 0.0), fx)
    base_ex = _scale_mxn(rec.get("base_exenta", 0.0), fx)

    # Re-align gross revenue bases with header subtotal (handles pre-discount bases)
    sum_bases = base_gen + base_0 + base_ex
    if sum_bases == subtotal and (base_0 > ZERO or base_ex > ZERO):
        if base_gen > ZERO:
            s1 = SAT_ANEXO24_ACCOUNTS["401.01"]
            lines.append(JournalLine(s1.code, s1.code, s1.name, short_desc, credit=base_gen, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if base_0 > ZERO:
            s0 = SAT_ANEXO24_ACCOUNTS["401.04"]
            lines.append(JournalLine(s0.code, s0.code, s0.name, short_desc, credit=base_0, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if base_ex > ZERO:
            sx = SAT_ANEXO24_ACCOUNTS["401.07"]
            lines.append(JournalLine(sx.code, sx.code, sx.name, short_desc, credit=base_ex, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
    else:
        if iva > ZERO:
            rev_spec = SAT_ANEXO24_ACCOUNTS["401.01"]
        elif base_0 > ZERO and base_ex == ZERO:
            rev_spec = SAT_ANEXO24_ACCOUNTS["401.04"]
        elif base_ex > ZERO and base_gen == ZERO:
            rev_spec = SAT_ANEXO24_ACCOUNTS["401.07"]
        else:
            rev_spec = SAT_ANEXO24_ACCOUNTS["401.01"]
        lines.append(
            JournalLine(
                account_code=rev_spec.code,
                sat_group_code=rev_spec.code,
                account_name=rev_spec.name,
                concept=short_desc,
                credit=subtotal,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )

    # 4. Credit Output VAT / IEPS (Collected 208.xx for PUE vs. Pending 209.xx for PPD)
    if iva > ZERO:
        iv_spec = SAT_ANEXO24_ACCOUNTS[iva_code]
        lines.append(
            JournalLine(
                account_code=iv_spec.code,
                sat_group_code=iv_spec.code,
                account_name=iv_spec.name,
                concept=f"IVA trasladado {'cobrado' if is_cash else 'pendiente de cobro'}",
                credit=iva,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )
    if ieps > ZERO:
        ie_spec = SAT_ANEXO24_ACCOUNTS[ieps_code]
        lines.append(
            JournalLine(
                account_code=ie_spec.code,
                sat_group_code=ie_spec.code,
                account_name=ie_spec.name,
                concept="IEPS trasladado",
                credit=ieps,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )

    return _finalize_policy(
        registry=registry,
        counters=counters,
        policy_type_code=pol_type,
        dt=dt,
        concept=pol_concept,
        uuid_cfdi=uuid,
        counterparty_rfc=cp_rfc,
        counterparty_name=cp_nom,
        cfdi_effect="Ingreso (Emitido)",
        payment_method=metodo,
        payment_form_code=forma,
        raw_lines=lines,
    )


def _build_received_expense_policy(
    rec: Dict[str, Any],
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    config: AccountingConfig,
) -> Optional[AccountingPolicy]:
    """Generate Egreso (PUE) or Diario accrual (PPD) policy for a received Type I CFDI."""
    dt = _record_date(rec)
    fx, fx_tag = _fx_rate(rec)
    uuid = rec["uuid"]
    cp_rfc = rec.get("emisor_rfc", "")
    cp_nom = rec.get("emisor_canon", rec.get("emisor_nombre", cp_rfc))
    metodo = (rec.get("metodo_pago") or "PUE").upper()
    forma = (rec.get("forma_pago_cod") or "").strip()
    is_cash = (config.mode == "cfdi_cashflow") and (metodo == "PUE") and (forma != "99")

    subtotal = _scale_mxn(rec.get("subtotal", 0.0), fx)
    descuento = _scale_mxn(rec.get("descuento", 0.0), fx)
    net_expense = max(ZERO, subtotal - descuento)
    iva = _scale_mxn(rec.get("iva_trasladado", 0.0), fx)
    ieps = _scale_mxn(rec.get("ieps_trasladado", 0.0), fx)
    isr_ret = _scale_mxn(rec.get("isr_retenido_fac", 0.0), fx)
    iva_ret = _scale_mxn(rec.get("iva_retenido_fac", 0.0), fx)
    ieps_ret = _scale_mxn(rec.get("ieps_retenido_fac", 0.0), fx)
    total = _scale_mxn(rec.get("total", 0.0), fx)

    if total <= ZERO and net_expense > ZERO:
        total = max(ZERO, net_expense + iva + ieps - isr_ret - iva_ret - ieps_ret)

    exp_code, exp_sat, exp_name = resolve_expense_account(rec, config.custom_category_accounts)
    short_desc = (rec.get("conceptos") or exp_name)[:95]

    lines: List[JournalLine] = []

    # 1. Debit Expense / Cost / Fixed Asset Account
    lines.append(
        JournalLine(
            account_code=exp_code,
            sat_group_code=exp_sat,
            account_name=exp_name,
            concept=f"{cp_nom} · {short_desc}",
            debit=net_expense,
            uuid_cfdi=uuid,
            counterparty_rfc=cp_rfc,
            cfdi_total=total,
        )
    )

    # 2. Debit Input VAT / IEPS (Paid 118.xx for PUE vs. Pending 119.xx for PPD)
    iva_code = "118.01" if is_cash else "119.01"
    ieps_code = "118.03" if is_cash else "119.03"
    if iva > ZERO:
        iv_spec = SAT_ANEXO24_ACCOUNTS[iva_code]
        lines.append(
            JournalLine(
                account_code=iv_spec.code,
                sat_group_code=iv_spec.code,
                account_name=iv_spec.name,
                concept=f"IVA acreditable {'pagado' if is_cash else 'pendiente de pago'}",
                debit=iva,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )
    if ieps > ZERO:
        ie_spec = SAT_ANEXO24_ACCOUNTS[ieps_code]
        lines.append(
            JournalLine(
                account_code=ie_spec.code,
                sat_group_code=ie_spec.code,
                account_name=ie_spec.name,
                concept="IEPS acreditable",
                debit=ieps,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )

    # 3. Credit Tax Withholding Liabilities (RESICO 1.25%, Honorarios/Rent 10%, 2/3 VAT)
    if isr_ret > ZERO:
        w_isr = resolve_withheld_isr_account(rec, exp_code)
        lines.append(
            JournalLine(
                account_code=w_isr.code,
                sat_group_code=w_isr.code,
                account_name=w_isr.name,
                concept=f"ISR retenido a {cp_nom} por enterar al SAT",
                credit=isr_ret,
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )
    if (iva_ret + ieps_ret) > ZERO:
        w_iva = SAT_ANEXO24_ACCOUNTS["216.10"]
        lines.append(
            JournalLine(
                account_code=w_iva.code,
                sat_group_code=w_iva.code,
                account_name=w_iva.name,
                concept=f"IVA retenido a {cp_nom} por enterar al SAT",
                credit=(iva_ret + ieps_ret),
                uuid_cfdi=uuid,
                counterparty_rfc=cp_rfc,
                cfdi_total=total,
            )
        )

    # 4. Credit Bank/Cash/Card (PUE) or Supplier Payable (PPD)
    if is_cash:
        s_code, s_sat, s_name = registry.settlement_account(forma, is_expense=True)
        pol_type = 2  # Egreso
        pol_concept = f"Pago PUE a {cp_nom} · {short_desc}{fx_tag}"
    else:
        s_code, s_sat, s_name = registry.counterparty_account("supplier", cp_rfc, cp_nom)
        pol_type = 3  # Diario (Provision)
        pol_concept = f"Provisión gasto PPD de {cp_nom} · {short_desc}{fx_tag}"

    lines.append(
        JournalLine(
            account_code=s_code,
            sat_group_code=s_sat,
            account_name=s_name,
            concept=f"{'Pago' if is_cash else 'Cuenta por pagar'} · {cp_nom}",
            credit=total,
            uuid_cfdi=uuid,
            counterparty_rfc=cp_rfc,
            cfdi_total=total,
            payment_method_code=forma,
        )
    )

    return _finalize_policy(
        registry=registry,
        counters=counters,
        policy_type_code=pol_type,
        dt=dt,
        concept=pol_concept,
        uuid_cfdi=uuid,
        counterparty_rfc=cp_rfc,
        counterparty_name=cp_nom,
        cfdi_effect="Gasto / Compra (Recibido)",
        payment_method=metodo,
        payment_form_code=forma,
        raw_lines=lines,
    )


def _build_credit_note_policy(
    rec: Dict[str, Any],
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    config: AccountingConfig,
) -> Optional[AccountingPolicy]:
    """Generate symmetrical reversal Diario policy for Credit Notes (TipoDeComprobante = 'E')."""
    dt = _record_date(rec)
    fx, fx_tag = _fx_rate(rec)
    uuid = rec["uuid"]
    is_emitted = rec.get("rol_contribuyente") == "Emitido"
    cp_rfc = rec.get("receptor_rfc", "") if is_emitted else rec.get("emisor_rfc", "")
    cp_nom = (
        rec.get("receptor_canon", rec.get("receptor_nombre", cp_rfc))
        if is_emitted
        else rec.get("emisor_canon", rec.get("emisor_nombre", cp_rfc))
    )
    metodo = (rec.get("metodo_pago") or "PUE").upper()
    forma = (rec.get("forma_pago_cod") or "").strip()
    is_cash = (config.mode == "cfdi_cashflow") and (metodo == "PUE") and (forma != "99")

    net_base = max(ZERO, _scale_mxn(rec.get("subtotal", 0.0), fx) - _scale_mxn(rec.get("descuento", 0.0), fx))
    iva = _scale_mxn(rec.get("iva_trasladado", 0.0), fx)
    ieps = _scale_mxn(rec.get("ieps_trasladado", 0.0), fx)
    isr_ret = _scale_mxn(rec.get("isr_retenido_fac", 0.0), fx)
    iva_ret = _scale_mxn(rec.get("iva_retenido_fac", 0.0), fx)
    total = _scale_mxn(rec.get("total", 0.0), fx)
    if total <= ZERO and net_base > ZERO:
        total = max(ZERO, net_base + iva + ieps - isr_ret - iva_ret)

    lines: List[JournalLine] = []
    short_desc = (rec.get("conceptos") or "Nota de crédito / devolución")[:90]

    if is_emitted:
        # Reverse emitted sale: Debit 402.01 + Debit 208.01/209.01, Credit 105.01 Clients + reverse retentions
        s402 = SAT_ANEXO24_ACCOUNTS["402.01"]
        lines.append(JournalLine(s402.code, s402.code, s402.name, short_desc, debit=net_base, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if iva > ZERO:
            iv = SAT_ANEXO24_ACCOUNTS["208.01" if is_cash else "209.01"]
            lines.append(JournalLine(iv.code, iv.code, iv.name, "Reversión IVA nota de crédito emitida", debit=iva, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if ieps > ZERO:
            ie = SAT_ANEXO24_ACCOUNTS["208.02" if is_cash else "209.02"]
            lines.append(JournalLine(ie.code, ie.code, ie.name, "Reversión IEPS nota de crédito", debit=ieps, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        c_code, c_sat, c_name = registry.counterparty_account("client", cp_rfc, cp_nom)
        lines.append(JournalLine(c_code, c_sat, c_name, f"Aplicación nota de crédito a {cp_nom}", credit=total, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total, payment_method_code=forma))
        if isr_ret > ZERO:
            sr = SAT_ANEXO24_ACCOUNTS["113.06"]
            lines.append(JournalLine(sr.code, sr.code, sr.name, "Reversión retención ISR", credit=isr_ret, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if iva_ret > ZERO:
            si = SAT_ANEXO24_ACCOUNTS["113.07"]
            lines.append(JournalLine(si.code, si.code, si.name, "Reversión retención IVA", credit=iva_ret, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        pol_concept = f"Nota de crédito emitida a {cp_nom} · {short_desc}{fx_tag}"
        eff = "Nota de Crédito (Emitida)"
    else:
        # Reverse received purchase: Debit 201.01 Suppliers + reverse retentions, Credit 503.01 + Credit 118.01/119.01
        s_code, s_sat, s_name = registry.counterparty_account("supplier", cp_rfc, cp_nom)
        lines.append(JournalLine(s_code, s_sat, s_name, f"Aplicación nota de crédito de {cp_nom}", debit=total, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total, payment_method_code=forma))
        if isr_ret > ZERO:
            w_isr = SAT_ANEXO24_ACCOUNTS["216.04"]
            lines.append(JournalLine(w_isr.code, w_isr.code, w_isr.name, "Reversión ISR retenido", debit=isr_ret, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if iva_ret > ZERO:
            w_iva = SAT_ANEXO24_ACCOUNTS["216.10"]
            lines.append(JournalLine(w_iva.code, w_iva.code, w_iva.name, "Reversión IVA retenido", debit=iva_ret, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        s503 = SAT_ANEXO24_ACCOUNTS["503.01"]
        lines.append(JournalLine(s503.code, s503.code, s503.name, short_desc, credit=net_base, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if iva > ZERO:
            iv = SAT_ANEXO24_ACCOUNTS["118.01" if is_cash else "119.01"]
            lines.append(JournalLine(iv.code, iv.code, iv.name, "Reversión IVA acreditable nota de crédito", credit=iva, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        if ieps > ZERO:
            ie = SAT_ANEXO24_ACCOUNTS["118.03" if is_cash else "119.03"]
            lines.append(JournalLine(ie.code, ie.code, ie.name, "Reversión IEPS acreditable", credit=ieps, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=total))
        pol_concept = f"Nota de crédito recibida de {cp_nom} · {short_desc}{fx_tag}"
        eff = "Nota de Crédito (Recibida)"

    return _finalize_policy(
        registry=registry,
        counters=counters,
        policy_type_code=3,  # Diario
        dt=dt,
        concept=pol_concept,
        uuid_cfdi=uuid,
        counterparty_rfc=cp_rfc,
        counterparty_name=cp_nom,
        cfdi_effect=eff,
        payment_method=metodo,
        payment_form_code=forma,
        raw_lines=lines,
    )


def _build_rep_payment_policies(
    rec: Dict[str, Any],
    ppd_lookup: Dict[str, Dict[str, Any]],
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    config: AccountingConfig,
    rep_stats: Dict[str, Decimal],
) -> List[AccountingPolicy]:
    """
    Generate Ingreso (emitted REP) or Egreso (received REP) cash-flow policies
    clearing Clients/Suppliers and reclassifying proportional paid VAT.
    """
    is_emitted = rec.get("rol_contribuyente") == "Emitido"
    uuid_rep = rec["uuid"]
    cp_rfc = rec.get("receptor_rfc", "") if is_emitted else rec.get("emisor_rfc", "")
    cp_nom = (
        rec.get("receptor_canon", rec.get("receptor_nombre", cp_rfc))
        if is_emitted
        else rec.get("emisor_canon", rec.get("emisor_nombre", cp_rfc))
    )

    out: List[AccountingPolicy] = []
    for p in rec.get("pagos_rep") or []:
        dt = p.get("fecha_pago") if isinstance(p.get("fecha_pago"), date) else _record_date(rec)
        forma = str(p.get("forma_pago_cod") or "03").strip()
        imp_pagado = _d(p.get("imp_pagado", 0.0))
        if imp_pagado <= ZERO:
            continue
        doc_uuid = str(p.get("id_documento") or "").strip().upper()
        parcialidad = int(p.get("parcialidad") or 1)
        iva_pagado = _d(p.get("iva_pagado", 0.0))

        # REP 1.0 fallback: derive proportional VAT from linked PPD invoice if present in batch
        if iva_pagado <= ZERO and doc_uuid and doc_uuid in ppd_lookup:
            orig = ppd_lookup[doc_uuid]
            orig_tot = _d(orig.get("total_mxn") or orig.get("total", 0.0))
            orig_iva = _d(orig.get("iva_trasladado", 0.0))
            if orig_tot > ZERO and orig_iva > ZERO:
                ratio = min(Decimal("1.0"), imp_pagado / orig_tot)
                iva_pagado = (orig_iva * ratio).quantize(CENT, rounding=ROUND_HALF_UP)

        lines: List[JournalLine] = []
        ref_tag = f"Parcialidad {parcialidad} · Doc {doc_uuid[:8]}" if doc_uuid else f"Parcialidad {parcialidad}"

        if is_emitted:
            b_code, b_sat, b_name = registry.settlement_account(forma, is_expense=False)
            c_code, c_sat, c_name = registry.counterparty_account("client", cp_rfc, cp_nom)
            lines.append(JournalLine(b_code, b_sat, b_name, f"Cobro REP de {cp_nom} ({ref_tag})", debit=imp_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado, payment_method_code=forma))
            lines.append(JournalLine(c_code, c_sat, c_name, f"Aplicación cobro a cliente ({ref_tag})", credit=imp_pagado, uuid_cfdi=doc_uuid or uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
            if iva_pagado > ZERO:
                s209 = SAT_ANEXO24_ACCOUNTS["209.01"]
                s208 = SAT_ANEXO24_ACCOUNTS["208.01"]
                lines.append(JournalLine(s209.code, s209.code, s209.name, f"Reclasificación IVA cobrado ({ref_tag})", debit=iva_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
                lines.append(JournalLine(s208.code, s208.code, s208.name, f"IVA trasladado efectivamente cobrado ({ref_tag})", credit=iva_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
                rep_stats["iva_collected"] += iva_pagado
            pol = _finalize_policy(
                registry=registry,
                counters=counters,
                policy_type_code=1,  # Ingreso
                dt=dt,
                concept=f"Cobro Complemento de Pago (REP) de {cp_nom} · {ref_tag}",
                uuid_cfdi=uuid_rep,
                counterparty_rfc=cp_rfc,
                counterparty_name=cp_nom,
                cfdi_effect="Complemento de Pago (Cobro)",
                payment_method="REP",
                payment_form_code=forma,
                raw_lines=lines,
                notes=f"UUID factura liquidada: {doc_uuid}" if doc_uuid else "",
            )
        else:
            p_code, p_sat, p_name = registry.counterparty_account("supplier", cp_rfc, cp_nom)
            b_code, b_sat, b_name = registry.settlement_account(forma, is_expense=True)
            lines.append(JournalLine(p_code, p_sat, p_name, f"Liquidación proveedor {cp_nom} ({ref_tag})", debit=imp_pagado, uuid_cfdi=doc_uuid or uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
            lines.append(JournalLine(b_code, b_sat, b_name, f"Pago REP a {cp_nom} ({ref_tag})", credit=imp_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado, payment_method_code=forma))
            if iva_pagado > ZERO:
                s118 = SAT_ANEXO24_ACCOUNTS["118.01"]
                s119 = SAT_ANEXO24_ACCOUNTS["119.01"]
                lines.append(JournalLine(s118.code, s118.code, s118.name, f"IVA acreditable efectivamente pagado ({ref_tag})", debit=iva_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
                lines.append(JournalLine(s119.code, s119.code, s119.name, f"Reclasificación IVA pendiente ({ref_tag})", credit=iva_pagado, uuid_cfdi=uuid_rep, counterparty_rfc=cp_rfc, cfdi_total=imp_pagado))
                rep_stats["iva_paid"] += iva_pagado
            pol = _finalize_policy(
                registry=registry,
                counters=counters,
                policy_type_code=2,  # Egreso
                dt=dt,
                concept=f"Pago Complemento de Pago (REP) a {cp_nom} · {ref_tag}",
                uuid_cfdi=uuid_rep,
                counterparty_rfc=cp_rfc,
                counterparty_name=cp_nom,
                cfdi_effect="Complemento de Pago (Pago)",
                payment_method="REP",
                payment_form_code=forma,
                raw_lines=lines,
                notes=f"UUID factura pagada: {doc_uuid}" if doc_uuid else "",
            )
        if pol is not None:
            out.append(pol)
    return out


def _build_payroll_policy(
    rec: Dict[str, Any],
    registry: _ChartRegistry,
    counters: Dict[Tuple[int, int, int], int],
    config: AccountingConfig,
) -> Optional[AccountingPolicy]:
    """
    Generate official Payroll policy (CFDI Nomina 1.2) indexed by FechaPago:
      - Employer (Emitido): Debit 601.01/06/07/12 + 110.01 Subsidio, Credit 216.01 ISR,
        216.11 IMSS, 210.01 Other deductions, and 102.01 Banks (or 210.01 in accrual_only).
      - Employee (Recibido): Debit 102.01 Banks (Net) + 113.06 ISR withheld + other deductions,
        Credit 401.38 Salary Income (Gross).
    """
    dt = _record_date(rec)
    uuid = rec["uuid"]
    is_employer = rec.get("rol_contribuyente") == "Emitido"
    cp_rfc = rec.get("receptor_rfc", "") if is_employer else rec.get("emisor_rfc", "")
    cp_nom = (
        rec.get("receptor_canon", rec.get("receptor_nombre", cp_rfc))
        if is_employer
        else rec.get("emisor_canon", rec.get("emisor_nombre", cp_rfc))
    )

    perc_total = _d(rec.get("perc_grav", 0.0)) + _d(rec.get("perc_exen", 0.0))
    otros_pagos = _d(rec.get("otros_pagos", 0.0))
    gross = perc_total + otros_pagos
    ded_isr = _d(rec.get("ded_isr", 0.0))
    ded_imss = _d(rec.get("ded_imss", 0.0))
    ded_otras = _d(rec.get("ded_otras", 0.0))
    neto = _d(rec.get("total", 0.0))
    subsidio_ent = _d(rec.get("nom_subsidio_entregado", 0.0))

    if gross <= ZERO and neto > ZERO:
        gross = neto + ded_isr + ded_imss + ded_otras

    periodo = rec.get("periodo") or dt.strftime("%Y-%m-%d")
    lines: List[JournalLine] = []

    if is_employer:
        # Split gross payroll perceptions cleanly into SAT Anexo 24 payroll subaccounts
        aguinaldo_tot = ZERO
        prima_vac_tot = ZERO
        ptu_tot = ZERO
        for item in rec.get("desglose_nomina") or []:
            if item.get("Sección") != "Percepción":
                continue
            clave = str(item.get("Clave SAT") or "").strip()
            imp = _d(item.get("Importe", 0.0))
            if clave == "002":
                aguinaldo_tot += imp
            elif clave == "021":
                prima_vac_tot += imp
            elif clave == "003":
                ptu_tot += imp

        subsidio_debit = min(subsidio_ent, otros_pagos) if subsidio_ent > ZERO else ZERO
        sueldos_base = gross - aguinaldo_tot - prima_vac_tot - ptu_tot - subsidio_debit
        if sueldos_base < ZERO:
            sueldos_base = gross
            aguinaldo_tot = prima_vac_tot = ptu_tot = subsidio_debit = ZERO

        if sueldos_base > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["601.01"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Nómina {cp_nom} ({periodo})", debit=sueldos_base, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if aguinaldo_tot > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["601.06"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Aguinaldo {cp_nom}", debit=aguinaldo_tot, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if prima_vac_tot > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["601.07"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Prima vacacional {cp_nom}", debit=prima_vac_tot, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if ptu_tot > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["601.12"]
            lines.append(JournalLine(s.code, s.code, s.name, f"PTU {cp_nom}", debit=ptu_tot, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if subsidio_debit > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["110.01"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Subsidio al empleo entregado {cp_nom}", debit=subsidio_debit, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))

        if ded_isr > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["216.01"]
            lines.append(JournalLine(s.code, s.code, s.name, f"ISR retenido por salarios · {cp_nom}", credit=ded_isr, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if ded_imss > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["216.11"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Retención IMSS obrero · {cp_nom}", credit=ded_imss, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
        if ded_otras > ZERO:
            s = SAT_ANEXO24_ACCOUNTS["210.01"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Otras deducciones nómina · {cp_nom}", credit=ded_otras, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))

        if config.mode == "cfdi_cashflow":
            b_code, b_sat, b_name = registry.settlement_account("03", is_expense=True)
            lines.append(JournalLine(b_code, b_sat, b_name, f"Pago neto nómina a {cp_nom}", credit=neto, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto, payment_method_code="03"))
            pol_type = 2  # Egreso
            pol_concept = f"Pago de nómina a {cp_nom} · Periodo {periodo}"
        else:
            s = SAT_ANEXO24_ACCOUNTS["210.01"]
            lines.append(JournalLine(s.code, s.code, s.name, f"Sueldos netos por pagar a {cp_nom}", credit=neto, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
            pol_type = 3  # Diario
            pol_concept = f"Provisión de nómina de {cp_nom} · Periodo {periodo}"

        return _finalize_policy(
            registry=registry,
            counters=counters,
            policy_type_code=pol_type,
            dt=dt,
            concept=pol_concept,
            uuid_cfdi=uuid,
            counterparty_rfc=cp_rfc,
            counterparty_name=cp_nom,
            cfdi_effect="Nómina (Patrón)",
            payment_method="Nómina",
            payment_form_code="03",
            raw_lines=lines,
        )

    # Employee perspective (Recibido): cleanly aligns personal Trial Balance with SAT Visor de Nomina
    b_code, b_sat, b_name = registry.settlement_account("03", is_expense=False)
    if neto > ZERO:
        lines.append(JournalLine(b_code, b_sat, b_name, f"Cobro neto nómina de {cp_nom} ({periodo})", debit=neto, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto, payment_method_code="03"))
    if ded_isr > ZERO:
        s = SAT_ANEXO24_ACCOUNTS["113.06"]
        lines.append(JournalLine(s.code, s.code, "ISR retenido por sueldos y salarios (acreditable)", f"ISR retenido por {cp_nom}", debit=ded_isr, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))
    if (ded_imss + ded_otras) > ZERO:
        s = SAT_ANEXO24_ACCOUNTS["601.84"]
        lines.append(JournalLine(s.code, s.code, "Cuotas IMSS y otras deducciones de nómina", f"Deducciones nómina · {cp_nom}", debit=(ded_imss + ded_otras), uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))

    s_inc = SAT_ANEXO24_ACCOUNTS["401.38"]
    lines.append(JournalLine(s_inc.code, s_inc.code, s_inc.name, f"Ingreso bruto nómina · {cp_nom} ({periodo})", credit=gross, uuid_cfdi=uuid, counterparty_rfc=cp_rfc, cfdi_total=neto))

    return _finalize_policy(
        registry=registry,
        counters=counters,
        policy_type_code=1,  # Ingreso
        dt=dt,
        concept=f"Ingreso por nómina de {cp_nom} · Periodo {periodo}",
        uuid_cfdi=uuid,
        counterparty_rfc=cp_rfc,
        counterparty_name=cp_nom,
        cfdi_effect="Nómina (Trabajador)",
        payment_method="Nómina",
        payment_form_code="03",
        raw_lines=lines,
    )


def _compute_trial_balance(
    policies: List[AccountingPolicy],
    accounts: Dict[str, ChartAccount],
    initial_balances: Optional[Dict[str, Decimal]] = None,
) -> List[TrialBalanceRow]:
    """Aggregate debits, credits, and nature-aware ending balances per account."""
    debits_by_acct: Dict[str, Decimal] = defaultdict(lambda: ZERO)
    credits_by_acct: Dict[str, Decimal] = defaultdict(lambda: ZERO)
    init_map = initial_balances or {}

    for pol in policies:
        for ln in pol.lines:
            debits_by_acct[ln.account_code] += ln.debit
            credits_by_acct[ln.account_code] += ln.credit

    active_codes = sorted(set(debits_by_acct.keys()) | set(credits_by_acct.keys()) | set(init_map.keys()))
    rows: List[TrialBalanceRow] = []
    for code in active_codes:
        acct = accounts.get(code)
        if acct is None:
            spec = get_account_spec(code)
            acct = ChartAccount(code, get_sat_group_code(code), spec.name, spec.parent_code, spec.level, spec.nature, spec.group)
        ini = init_map.get(code, ZERO)
        deb = debits_by_acct.get(code, ZERO).quantize(CENT, rounding=ROUND_HALF_UP)
        cre = credits_by_acct.get(code, ZERO).quantize(CENT, rounding=ROUND_HALF_UP)
        if acct.nature == "D":
            fin = (ini + deb - cre).quantize(CENT, rounding=ROUND_HALF_UP)
        else:
            fin = (ini + cre - deb).quantize(CENT, rounding=ROUND_HALF_UP)
        rows.append(
            TrialBalanceRow(
                account_code=acct.account_code,
                sat_group_code=acct.sat_group_code,
                name=acct.name,
                nature=acct.nature,
                group=acct.group,
                initial_balance=ini,
                debits=deb,
                credits=cre,
                final_balance=fin,
            )
        )
    return rows


def _compute_income_statement(trial_balance: List[TrialBalanceRow]) -> IncomeStatementSummary:
    """Derive a clean Preliminary Income Statement directly from the Trial Balance."""
    gross_rev = ZERO
    sales_ret = ZERO
    cost_sales = ZERO
    op_exp = ZERO
    payroll_exp = ZERO
    fin_exp = ZERO
    fin_inc = ZERO

    for row in trial_balance:
        sat = row.sat_group_code
        if sat.startswith("401"):
            gross_rev += row.final_balance
        elif sat.startswith("402"):
            sales_ret += row.final_balance
        elif sat.startswith("501"):
            cost_sales += row.final_balance
        elif sat.startswith("503"):
            cost_sales -= row.final_balance
        elif sat.startswith("601.01") or sat in ("601.06", "601.07", "601.12"):
            payroll_exp += row.final_balance
            op_exp += row.final_balance
        elif sat.startswith("601"):
            op_exp += row.final_balance
        elif sat.startswith("701"):
            fin_exp += row.final_balance
        elif sat.startswith("702"):
            fin_inc += row.final_balance

    net_rev = (gross_rev - sales_ret).quantize(CENT, rounding=ROUND_HALF_UP)
    gross_profit = (net_rev - cost_sales).quantize(CENT, rounding=ROUND_HALF_UP)
    op_profit = (gross_profit - op_exp).quantize(CENT, rounding=ROUND_HALF_UP)
    pretax = (op_profit + fin_inc - fin_exp).quantize(CENT, rounding=ROUND_HALF_UP)

    return IncomeStatementSummary(
        gross_revenue=gross_rev.quantize(CENT, rounding=ROUND_HALF_UP),
        sales_returns_discounts=sales_ret.quantize(CENT, rounding=ROUND_HALF_UP),
        net_revenue=net_rev,
        cost_of_sales=cost_sales.quantize(CENT, rounding=ROUND_HALF_UP),
        gross_profit=gross_profit,
        operating_expenses=op_exp.quantize(CENT, rounding=ROUND_HALF_UP),
        payroll_expenses=payroll_exp.quantize(CENT, rounding=ROUND_HALF_UP),
        financing_expenses=fin_exp.quantize(CENT, rounding=ROUND_HALF_UP),
        financing_income=fin_inc.quantize(CENT, rounding=ROUND_HALF_UP),
        operating_profit=op_profit,
        pretax_profit=pretax,
    )


def generate_accounting_ledger(
    taxpayer_bundle: Dict[str, Any],
    config: Optional[AccountingConfig] = None,
) -> AccountingLedgerBundle:
    """
    Generate a complete, balanced Mexican SAT Anexo 24 accounting ledger
    for a single taxpayer bundle produced by `cfdi_parser.detect_and_split_taxpayers`.
    """
    cfg = config or AccountingConfig()
    registry = _ChartRegistry(cfg)
    counters: Dict[Tuple[int, int, int], int] = {}
    rep_stats: Dict[str, Decimal] = {"iva_collected": ZERO, "iva_paid": ZERO}

    records = list(taxpayer_bundle.get("records") or [])
    excluded: List[Dict[str, Any]] = []
    active_records: List[Dict[str, Any]] = []

    for r in records:
        status = str(r.get("estatus") or r.get("estatus_sat") or "Vigente").strip().lower()
        if cfg.exclude_cancelled and status == "cancelado":
            excluded.append({
                "uuid": r.get("uuid", ""),
                "fecha": str(_record_date(r)),
                "tipo": r.get("efecto", r.get("tipo", "")),
                "total": r.get("total_mxn", r.get("total", 0.0)),
                "motivo": "Comprobante cancelado ante el SAT (excluido de balanza activa)",
            })
            continue
        if r.get("tipo") == "T":
            excluded.append({
                "uuid": r.get("uuid", ""),
                "fecha": str(_record_date(r)),
                "tipo": "Traslado",
                "total": 0.0,
                "motivo": "CFDI de Traslado / Carta Porte (sin impacto monetario en balanza)",
            })
            continue
        active_records.append(r)

    # Sort chronologically so policy numbering is clean and deterministic per month
    active_records.sort(key=lambda r: (_record_date(r), r.get("tipo", ""), r.get("uuid", "")))

    # Lookup map of PPD invoices so REP 1.0 can derive proportional VAT if needed
    ppd_lookup = {
        r["uuid"]: r
        for r in active_records
        if r.get("tipo") == "I" and (r.get("metodo_pago") or "").upper() == "PPD"
    }

    policies: List[AccountingPolicy] = []
    for rec in active_records:
        tipo = str(rec.get("tipo") or "").upper()
        rol = rec.get("rol_contribuyente", "")
        if tipo == "I":
            pol = (
                _build_emitted_income_policy(rec, registry, counters, cfg)
                if rol == "Emitido"
                else _build_received_expense_policy(rec, registry, counters, cfg)
            )
            if pol is not None:
                policies.append(pol)
        elif tipo == "E":
            pol = _build_credit_note_policy(rec, registry, counters, cfg)
            if pol is not None:
                policies.append(pol)
        elif tipo == "P":
            policies.extend(_build_rep_payment_policies(rec, ppd_lookup, registry, counters, cfg, rep_stats))
        elif tipo == "N":
            pol = _build_payroll_policy(rec, registry, counters, cfg)
            if pol is not None:
                policies.append(pol)

    # Annual / full-period Trial Balance
    trial_balance = _compute_trial_balance(policies, registry.accounts)

    # Monthly rolling Trial Balances (carrying ending balance of month M into M+1!)
    months_sorted = sorted({(p.year, p.month) for p in policies})
    monthly_tbs: Dict[Tuple[int, int], List[TrialBalanceRow]] = {}
    running_init: Dict[str, Decimal] = {}
    for ym in months_sorted:
        m_pols = [p for p in policies if (p.year, p.month) == ym]
        m_tb = _compute_trial_balance(m_pols, registry.accounts, initial_balances=running_init)
        monthly_tbs[ym] = m_tb
        running_init = {row.account_code: row.final_balance for row in m_tb}

    income_stmt = _compute_income_statement(trial_balance)

    total_debits = sum((p.total_debit for p in policies), ZERO).quantize(CENT, rounding=ROUND_HALF_UP)
    total_credits = sum((p.total_credit for p in policies), ZERO).quantize(CENT, rounding=ROUND_HALF_UP)
    variance = abs(total_debits - total_credits).quantize(CENT, rounding=ROUND_HALF_UP)
    all_balanced = all(p.is_balanced for p in policies) and (variance == ZERO)

    counts_by_type = {
        "Ingreso": sum(1 for p in policies if p.policy_type_code == 1),
        "Egreso": sum(1 for p in policies if p.policy_type_code == 2),
        "Diario": sum(1 for p in policies if p.policy_type_code == 3),
    }

    return AccountingLedgerBundle(
        rfc=taxpayer_bundle.get("rfc", ""),
        taxpayer_name=taxpayer_bundle.get("nombre", ""),
        person_type=taxpayer_bundle.get("tipo_persona", ""),
        years=sorted({p.year for p in policies}),
        months=months_sorted,
        config=cfg,
        policies=policies,
        chart_of_accounts=registry.sorted_accounts(),
        trial_balance=trial_balance,
        monthly_trial_balances=monthly_tbs,
        income_statement=income_stmt,
        excluded_records=excluded,
        audit_summary={
            "total_policies": len(policies),
            "total_lines": sum(len(p.lines) for p in policies),
            "counts_by_type": counts_by_type,
            "total_debits": float(total_debits),
            "total_credits": float(total_credits),
            "variance": float(variance),
            "all_balanced": all_balanced,
            "active_accounts": len(registry.accounts),
            "excluded_count": len(excluded),
            "rep_iva_collected": float(rep_stats["iva_collected"]),
            "rep_iva_paid": float(rep_stats["iva_paid"]),
        },
    )
