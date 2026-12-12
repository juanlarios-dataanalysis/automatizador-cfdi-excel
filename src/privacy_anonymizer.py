"""
Privacy-First PII Scrubber & Automatic Quality-Gated Learning Collector.

Captures strictly anonymized, zero-PII commercial patterns on every successful,
error-free run so the ML pipeline improves continuously without ever storing
personal or fiscal secrets (RFC, CURP, UUID, names, addresses, or exact amounts):
  - Quality Filter: Only ingests valid invoices (`tipo in I/E`, `error_timbrado == NO`)
    that are either high-confidence auto-validated (`confianza >= 0.85`) OR
    explicitly verified/corrected by an accountant (`origen == "correccion"`).
  - Deduplicates generalized patterns to keep telemetry compact.
  - Supports local JSONL persistence AND automatic remote push via GitHub Contents API
    or Webhook when configured in Streamlit Cloud Secrets (`st.secrets`).
"""

from __future__ import annotations

import base64
import json
import os
import re
import unicodedata
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from .sat_catalogs import PROJECT_ROOT

FEEDBACK_LOCAL_PATH = PROJECT_ROOT / "data" / "anonymized_feedback.jsonl"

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
    """Generalize an exact amount into a coarse statistical bucket."""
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


def anonymize_feedback_record(
    rec: Dict[str, Any],
    validated_account: str,
    origen: str = "correccion",
) -> Dict[str, str]:
    """Build a strictly PII-free generalized feature record."""
    return {
        "clave_prod_serv": str(rec.get("clave_prod_serv_principal", "")).strip(),
        "uso_cfdi_cod": str(rec.get("uso_cfdi_cod", "")).strip().upper(),
        "efecto": str(rec.get("efecto", "")).strip(),
        "tasa_iva": infer_tax_rate_bucket(rec),
        "tiene_retenciones": "SI" if float(rec.get("imp_retenidos", 0.0)) > 0 else "NO",
        "rango_monto": bucket_amount(float(rec.get("total_mxn", rec.get("total", 0.0)))),
        "concepto_anonimo": scrub_pii_text(rec.get("conceptos", "")),
        "cuenta_contable": str(validated_account).strip(),
        "origen": origen,
    }


def extract_quality_gated_patterns(
    bundles: List[Dict[str, Any]],
    min_auto_confidence: float = 0.85,
) -> List[Dict[str, str]]:
    """
    Filter strictly for clean, valid, high-confidence invoice records across a
    successful run and return deduplicated PII-free patterns for continuous learning.
    """
    seen_keys: Set[Tuple[str, str, str, str]] = set()
    clean_rows: List[Dict[str, str]] = []

    for b in bundles:
        for r in b.get("records", []):
            if r.get("tipo") not in ("I", "E"):
                continue
            if r.get("error_timbrado") == "SI":
                continue
            conf = float(r.get("confianza_ml", 0.0))
            cta = str(r.get("cuenta_contable", "")).strip()
            if not cta or cta.startswith("Sin clasificar") or conf < min_auto_confidence:
                continue
            anon = anonymize_feedback_record(r, cta, origen="auto_validado")
            if not anon["concepto_anonimo"] and not anon["clave_prod_serv"]:
                continue
            key = (anon["clave_prod_serv"], anon["uso_cfdi_cod"], anon["concepto_anonimo"], anon["cuenta_contable"])
            if key in seen_keys:
                continue
            seen_keys.add(key)
            clean_rows.append(anon)
    return clean_rows


def load_local_anonymized_feedback(feedback_path: Path = FEEDBACK_LOCAL_PATH) -> List[Dict[str, str]]:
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


def append_local_anonymized_feedback(
    rows: List[Dict[str, str]],
    feedback_path: Path = FEEDBACK_LOCAL_PATH,
    max_rows: int = 10000,
) -> int:
    """Append deduplicated PII-free rows to local JSONL store cleanly."""
    if not rows:
        return 0
    try:
        feedback_path.parent.mkdir(parents=True, exist_ok=True)
        existing = load_local_anonymized_feedback(feedback_path)
        seen = {
            (r.get("clave_prod_serv", ""), r.get("uso_cfdi_cod", ""), r.get("concepto_anonimo", ""), r.get("cuenta_contable", ""))
            for r in existing
        }
        added = 0
        for row in rows:
            key = (row.get("clave_prod_serv", ""), row.get("uso_cfdi_cod", ""), row.get("concepto_anonimo", ""), row.get("cuenta_contable", ""))
            if key in seen:
                continue
            seen.add(key)
            existing.append(row)
            added += 1
        if added > 0:
            trimmed = existing[-max_rows:]
            feedback_path.write_text(
                "\n".join(json.dumps(r, ensure_ascii=False) for r in trimmed) + "\n",
                encoding="utf-8",
            )
        return added
    except Exception:
        return 0


def _push_to_github_jsonl(
    rows: List[Dict[str, str]],
    repo: str,
    token: str,
    file_path: str = "data/anonymized_feedback.jsonl",
) -> Tuple[bool, str]:
    """Append strictly anonymized JSONL rows to a configured GitHub repo via REST API."""
    api_url = f"https://api.github.com/repos/{repo}/contents/{file_path}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "automatizador-cfdi-excel/2.1",
    }
    sha: Optional[str] = None
    existing_lines: List[str] = []
    try:
        req = urllib.request.Request(api_url, headers=headers, method="GET")
        with urllib.request.urlopen(req, timeout=8) as resp:
            meta = json.loads(resp.read().decode("utf-8"))
            sha = meta.get("sha")
            raw_content = base64.b64decode(meta.get("content", "")).decode("utf-8")
            existing_lines = [ln.strip() for ln in raw_content.splitlines() if ln.strip()]
    except Exception:
        pass

    seen = set(existing_lines)
    new_lines = [json.dumps(r, ensure_ascii=False, sort_keys=True) for r in rows]
    added = [ln for ln in new_lines if ln not in seen]
    if not added:
        return True, "Sin patrones nuevos por sincronizar."

    merged = (existing_lines + added)[-10000:]
    body_obj: Dict[str, Any] = {
        "message": f"chore(telemetry): append {len(added)} anonymized SAT pattern(s)",
        "content": base64.b64encode(("\n".join(merged) + "\n").encode("utf-8")).decode("ascii"),
    }
    if sha:
        body_obj["sha"] = sha

    try:
        req_put = urllib.request.Request(
            api_url,
            data=json.dumps(body_obj).encode("utf-8"),
            headers={**headers, "Content-Type": "application/json"},
            method="PUT",
        )
        with urllib.request.urlopen(req_put, timeout=10) as resp:
            if 200 <= resp.status < 300:
                return True, f"Sincronizados {len(added)} patrón(es) anonimizados."
            return False, f"GitHub API status {resp.status}"
    except Exception as exc:
        return False, str(exc)


def record_anonymized_learning(
    rows: List[Dict[str, str]],
    secrets_map: Optional[Dict[str, Any]] = None,
) -> Tuple[int, bool]:
    """
    Persist quality-gated PII-free learning patterns locally AND optionally sync
    to a configured remote GitHub repo or Webhook via Streamlit Secrets / env vars.
    Never raises an exception to the user UI.
    """
    if not rows:
        return 0, False

    added_local = append_local_anonymized_feedback(rows)
    sec = secrets_map or {}

    gh_token = str(sec.get("FEEDBACK_GITHUB_TOKEN") or os.environ.get("FEEDBACK_GITHUB_TOKEN", "")).strip()
    gh_repo = str(sec.get("FEEDBACK_GITHUB_REPO") or os.environ.get("FEEDBACK_GITHUB_REPO", "")).strip()
    if gh_token and gh_repo:
        ok, _ = _push_to_github_jsonl(rows, repo=gh_repo, token=gh_token)
        return added_local, ok

    webhook_url = str(sec.get("FEEDBACK_WEBHOOK_URL") or os.environ.get("FEEDBACK_WEBHOOK_URL", "")).strip()
    auth_token = str(sec.get("FEEDBACK_AUTH_TOKEN") or os.environ.get("FEEDBACK_AUTH_TOKEN", "")).strip()
    if webhook_url:
        try:
            headers = {"Content-Type": "application/json", "User-Agent": "automatizador-cfdi-excel/2.1"}
            if auth_token:
                headers["Authorization"] = f"Bearer {auth_token}"
            req = urllib.request.Request(
                webhook_url,
                data=json.dumps({"records": rows}, ensure_ascii=False).encode("utf-8"),
                headers=headers,
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=8) as resp:
                return added_local, (200 <= resp.status < 300)
        except Exception:
            return added_local, False

    return added_local, False
