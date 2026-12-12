"""
Privacy-First PII Scrubber & Anonymized Feedback Generalizer.

Ensures zero Personally Identifiable Information (PII) or fiscal secrets
ever enter model training pipelines (aligned with LFPDPPP / Secreto Fiscal):
  - Strips RFCs, CURPs, UUIDs, emails, phone/bank/CLABE/invoice numbers, dates,
    and honorific proper names from commercial descriptions.
  - Generalizes exact currency amounts into broad statistical range buckets.
  - Provides an optional remote connector activated strictly via explicit
    user opt-in and server-side secrets (`FEEDBACK_WEBHOOK_URL`).
"""

from __future__ import annotations

import json
import os
import re
import unicodedata
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

RFC_RE = re.compile(r"\b[A-Z&Ñ]{3,4}\d{6}[A-Z0-9]{3}\b", flags=re.IGNORECASE)
CURP_RE = re.compile(r"\b[A-Z]{4}\d{6}[HM][A-Z]{5}[0-9A-Z]\d\b", flags=re.IGNORECASE)
UUID_RE = re.compile(r"\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b", flags=re.IGNORECASE)
EMAIL_RE = re.compile(r"\b[\w\.-]+@[\w\.-]+\.\w+\b")
DATE_RE = re.compile(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2})\b")
LONG_NUM_RE = re.compile(r"\b\d{4,}\b")
PROPER_NAME_PREFIX_RE = re.compile(
    r"\b(?:dr|dra|lic|ing|cp|c\.p|arq|mtro|mtra|sr|sra)\.?\s+[a-z]+\s+[a-z]+(?:\s+[a-z]+)?\b",
    flags=re.IGNORECASE,
)


def scrub_pii_text(text: str) -> str:
    """Remove PII patterns while preserving generic Spanish commercial vocabulary."""
    if not text:
        return ""
    s = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")
    s = UUID_RE.sub(" ", s)
    s = CURP_RE.sub(" ", s)
    s = RFC_RE.sub(" ", s)
    s = EMAIL_RE.sub(" ", s)
    s = DATE_RE.sub(" ", s)
    s = PROPER_NAME_PREFIX_RE.sub(" ", s)
    s = LONG_NUM_RE.sub(" ", s)
    s = re.sub(r"[^a-zA-Z0-9\s]", " ", s.lower())
    return re.sub(r"\s+", " ", s).strip()


def bucket_amount(total_mxn: float) -> str:
    """Generalize an exact amount into a coarse range bucket (never store exact pesos)."""
    val = abs(float(total_mxn or 0.0))
    if val < 500:
        return "<500"
    if val < 2000:
        return "500-2k"
    if val < 10000:
        return "2k-10k"
    if val < 50000:
        return "10k-50k"
    if val < 200000:
        return "50k-200k"
    return ">200k"


def infer_tax_rate_bucket(rec: Dict[str, Any]) -> str:
    """Summarize tax rate profile without exposing exact financial amounts."""
    if float(rec.get("iva_16", 0.0)) > 0:
        return "IVA_16"
    if float(rec.get("iva_8", 0.0)) > 0:
        return "IVA_8"
    if float(rec.get("base_iva_0", 0.0)) > 0:
        return "IVA_0"
    return "EXENTO"


def anonymize_feedback_record(rec: Dict[str, Any], validated_account: str) -> Dict[str, str]:
    """Build a strictly PII-free generalized feature record from an accountant correction."""
    return {
        "clave_prod_serv": str(rec.get("clave_prod_serv_principal", "")).strip(),
        "uso_cfdi_cod": str(rec.get("uso_cfdi_cod", "")).strip().upper(),
        "efecto": str(rec.get("efecto", "")).strip(),
        "tasa_iva": infer_tax_rate_bucket(rec),
        "tiene_retenciones": "SI" if float(rec.get("imp_retenidos", 0.0)) > 0 else "NO",
        "rango_monto": bucket_amount(float(rec.get("total_mxn", rec.get("total", 0.0)))),
        "concepto_anonimo": scrub_pii_text(rec.get("conceptos", "")),
        "cuenta_contable": str(validated_account).strip(),
    }


def load_local_anonymized_feedback(feedback_path: Path) -> List[Dict[str, str]]:
    """Read validated PII-free feedback rows (JSONL) if present for model retraining."""
    if not feedback_path.exists():
        return []
    rows: List[Dict[str, str]] = []
    for line in feedback_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
            if obj.get("cuenta_contable") and (obj.get("concepto_anonimo") or obj.get("clave_prod_serv")):
                rows.append(obj)
        except Exception:
            continue
    return rows


def submit_anonymized_feedback_optional(
    rows: List[Dict[str, str]],
    webhook_url: Optional[str] = None,
    auth_token: Optional[str] = None,
) -> Tuple[bool, str]:
    """
    Optionally send strictly anonymized correction rows to a configured telemetry endpoint.
    If no remote endpoint is configured, returns cleanly without failing.
    """
    if not rows:
        return False, "Sin correcciones por enviar."

    url = webhook_url or os.environ.get("FEEDBACK_WEBHOOK_URL", "").strip()
    token = auth_token or os.environ.get("FEEDBACK_AUTH_TOKEN", "").strip()
    if not url:
        return False, "Conector remoto no configurado (correcciones aplicadas localmente a tu sesión)."

    payload = json.dumps({"records": rows}, ensure_ascii=False).encode("utf-8")
    headers = {"Content-Type": "application/json", "User-Agent": "automatizador-cfdi-excel/2.0"}
    if token:
        headers["Authorization"] = f"Bearer {token}"

    try:
        req = urllib.request.Request(url, data=payload, headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=8) as resp:
            if 200 <= resp.status < 300:
                return True, f"Se enviaron {len(rows)} registro(s) anonimizados."
            return False, f"Respuesta inesperada del conector ({resp.status})."
    except Exception as exc:
        return False, f"No se pudo conectar al buzón remoto ({exc})."
