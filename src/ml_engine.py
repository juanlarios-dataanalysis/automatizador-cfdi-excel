"""
Autonomous Machine Learning & Mexican SAT Fiscal Audit Engine (v2.0).

Combines:
  1. Accounting Ledger Classifier (`Word + Char-WB TF-IDF` + `Calibrated LinearSVC`)
     trained across the full 52,514-entry official SAT `c_ClaveProdServ` catalog,
     tax-rate signals, and anonymized accountant feedback.
  2. Hybrid Fiscal Audit & Anomaly Engine (`RobustScaler + IsolationForest` +
     deterministic Mexican SAT LISR/CFF rules):
     - Art. 151 LISR Personal Deductions (D01-D10): flags ANY cash payment (01)
       and validates bancarización requirements.
     - Art. 27 Fracc. III LISR Operating Expenses: flags cash > $2,000 MXN.
     - SAT PUE/PPD emission consistency (PUE + 99 or PPD + non-99).
     - PPD without REP (Complemento de Pago) reconciliation.
     - Cross-year Fecha de Pago vs. Fecha de Emisión on Nómina.
     - Stamping / arithmetic integrity checks and potential duplicate detection.
"""

from __future__ import annotations

import json
import math
import re
import unicodedata
from collections import defaultdict
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import joblib
import numpy as np
from sklearn.calibration import CalibratedClassifierCV
from sklearn.ensemble import IsolationForest
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics import accuracy_score, classification_report, f1_score
from sklearn.model_selection import train_test_split
from sklearn.pipeline import FeatureUnion, Pipeline
from sklearn.preprocessing import StandardScaler
from sklearn.svm import LinearSVC

from .sat_catalogs import (
    DEDUCCION_PERSONAL_USOS,
    FORMAS_PAGO_BANCARIZADAS_ART151,
    PROJECT_ROOT,
)

MODELS_DIR = PROJECT_ROOT / "models"
CLASSIFIER_PATH = MODELS_DIR / "expense_classifier.joblib"
ANOMALY_PATH = MODELS_DIR / "anomaly_detector.joblib"
METRICS_PATH = MODELS_DIR / "model_metrics.json"


def normalize_spanish_text(text: str) -> str:
    """Lowercase and strip accents while keeping alphanumeric characters clean."""
    if not text:
        return ""
    s = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^a-zA-Z0-9\s]", " ", s.lower())
    return re.sub(r"\s+", " ", s).strip()


def build_classifier_text(
    clave_prod_serv: str = "",
    concepto: str = "",
    uso_cfdi_cod: str = "",
    emisor_nombre: str = "",
    tasa_iva: str = "",
    tiene_retenciones: bool = False,
) -> str:
    """Build combined structured SAT + tax + free-text feature string for NLP inference."""
    tokens: List[str] = []
    code = re.sub(r"\D", "", str(clave_prod_serv or ""))
    if len(code) >= 4 and code != "01010101":
        tokens.append(f"SEG_{code[:2]}")
        tokens.append(f"FAM_{code[:4]}")
        if len(code) >= 6:
            tokens.append(f"CLS_{code[:6]}")
    uso = (uso_cfdi_cod or "").split(" - ")[0].strip().upper()
    if uso and uso not in ("P01", "S01", "CN01", "CP01"):
        tokens.append(f"USO_{uso}")
    if tasa_iva:
        tokens.append(f"TAX_{tasa_iva}")
    if tiene_retenciones:
        tokens.append("RET_SI")

    clean_conc = normalize_spanish_text(concepto)
    if clean_conc:
        tokens.append(clean_conc)
    clean_em = normalize_spanish_text(emisor_nombre)
    if clean_em:
        tokens.append(clean_em)
    return " ".join(tokens)


def extract_anomaly_features(rec: Dict[str, Any]) -> np.ndarray:
    """Extract numeric behavioral feature vector for Isolation Forest scoring."""
    total_mxn = max(0.0, float(rec.get("total_mxn", rec.get("total", 0.0))))
    subtotal = max(0.0, float(rec.get("subtotal", 0.0)))
    descuento = max(0.0, float(rec.get("descuento", 0.0)))
    imp_tras = max(0.0, float(rec.get("imp_trasladados", 0.0)))
    imp_ret = max(0.0, float(rec.get("imp_retenidos", 0.0)))

    denom = subtotal if subtotal > 1e-6 else (total_mxn if total_mxn > 1e-6 else 1.0)
    iva_ratio = min(1.0, imp_tras / denom)
    ret_ratio = min(1.0, imp_ret / denom)
    desc_ratio = min(1.0, descuento / denom)

    f_em: Optional[date] = rec.get("fecha_emision")
    f_pg: Optional[date] = rec.get("fecha_pago")
    days_diff = abs((f_em - f_pg).days) if (f_em and f_pg) else 0
    is_weekend = 1.0 if (f_em and f_em.weekday() >= 5) else 0.0
    is_efectivo = 1.0 if rec.get("forma_pago_cod") == "01" else 0.0
    is_ppd = 1.0 if rec.get("metodo_pago") == "PPD" else 0.0
    is_ded_personal = 1.0 if rec.get("uso_cfdi_cod") in DEDUCCION_PERSONAL_USOS else 0.0
    is_cash_risk = 1.0 if (is_efectivo == 1.0 and (total_mxn > 2000.0 or is_ded_personal == 1.0)) else 0.0
    n_conc = len(rec.get("conceptos_detalle", [])) or 1

    return np.array(
        [
            math.log1p(total_mxn),
            iva_ratio,
            ret_ratio,
            desc_ratio,
            math.log1p(days_diff),
            is_cash_risk,
            is_ppd,
            is_weekend,
            math.log1p(n_conc),
        ],
        dtype=float,
    )


def build_expense_pipeline() -> Pipeline:
    """Construct compact high-accuracy Word+Char TF-IDF + Calibrated LinearSVC pipeline."""
    vectorizer = FeatureUnion(
        [
            (
                "word",
                TfidfVectorizer(
                    ngram_range=(1, 2),
                    sublinear_tf=True,
                    min_df=2,
                    max_features=45000,
                ),
            ),
            (
                "char",
                TfidfVectorizer(
                    analyzer="char_wb",
                    ngram_range=(3, 5),
                    sublinear_tf=True,
                    min_df=3,
                    max_features=35000,
                ),
            ),
        ]
    )
    clf = CalibratedClassifierCV(
        LinearSVC(C=1.2, class_weight="balanced", random_state=42),
        cv=3,
        method="sigmoid",
    )
    return Pipeline([("features", vectorizer), ("clf", clf)])


def train_and_evaluate_candidate(
    texts: List[str],
    labels: List[str],
    normal_feature_matrix: np.ndarray,
    anomaly_eval_matrix: Optional[np.ndarray] = None,
    anomaly_eval_labels: Optional[np.ndarray] = None,
) -> Tuple[Pipeline, Dict[str, Any], Dict[str, Any]]:
    """Train candidate classifier + anomaly detector and compute strict held-out metrics."""
    X_train, X_test, y_train, y_test = train_test_split(
        texts, labels, test_size=0.20, random_state=42, stratify=labels
    )
    eval_pipe = build_expense_pipeline()
    eval_pipe.fit(X_train, y_train)

    y_pred = eval_pipe.predict(X_test)
    acc = float(accuracy_score(y_test, y_pred))
    macro_f1 = float(f1_score(y_test, y_pred, average="macro"))
    weighted_f1 = float(f1_score(y_test, y_pred, average="weighted"))
    report_dict = classification_report(y_test, y_pred, output_dict=True, zero_division=0)

    # Fit production classifier on 100% of verified data
    prod_pipe = build_expense_pipeline()
    prod_pipe.fit(texts, labels)

    # Anomaly detector
    scaler = StandardScaler()
    X_norm_scaled = scaler.fit_transform(normal_feature_matrix)
    iso = IsolationForest(
        n_estimators=220,
        contamination=0.04,
        max_samples=256,
        random_state=42,
        n_jobs=-1,
    )
    iso.fit(X_norm_scaled)
    anomaly_bundle = {"scaler": scaler, "model": iso}

    anomaly_metrics: Dict[str, Any] = {"trained_samples": int(len(normal_feature_matrix))}
    if anomaly_eval_matrix is not None and anomaly_eval_labels is not None:
        eval_scaled = scaler.transform(anomaly_eval_matrix)
        preds = (iso.predict(eval_scaled) == -1).astype(int)
        tp = int(((preds == 1) & (anomaly_eval_labels == 1)).sum())
        fp = int(((preds == 1) & (anomaly_eval_labels == 0)).sum())
        fn = int(((preds == 0) & (anomaly_eval_labels == 1)).sum())
        prec = tp / (tp + fp) if (tp + fp) else 0.0
        rec = tp / (tp + fn) if (tp + fn) else 0.0
        f1_a = (2 * prec * rec / (prec + rec)) if (prec + rec) else 0.0
        anomaly_metrics.update({
            "eval_samples": int(len(anomaly_eval_labels)),
            "precision": round(prec, 4),
            "recall": round(rec, 4),
            "f1": round(f1_a, 4),
        })

    metrics = {
        "expense_classifier": {
            "train_samples_total": int(len(texts)),
            "eval_test_samples": int(len(X_test)),
            "num_classes": int(len(set(labels))),
            "accuracy": round(acc, 4),
            "macro_f1": round(macro_f1, 4),
            "weighted_f1": round(weighted_f1, 4),
            "per_class_f1": {
                k: round(float(v["f1-score"]), 4)
                for k, v in report_dict.items()
                if isinstance(v, dict) and "f1-score" in v and k not in ("macro avg", "weighted avg")
            },
        },
        "anomaly_detector": anomaly_metrics,
    }
    return prod_pipe, anomaly_bundle, metrics


def train_and_save_models(
    texts: List[str],
    labels: List[str],
    normal_feature_matrix: np.ndarray,
    anomaly_eval_matrix: Optional[np.ndarray] = None,
    anomaly_eval_labels: Optional[np.ndarray] = None,
    models_dir: Path = MODELS_DIR,
) -> Dict[str, Any]:
    """Train and persist production models directly."""
    models_dir.mkdir(parents=True, exist_ok=True)
    prod_pipe, anomaly_bundle, metrics = train_and_evaluate_candidate(
        texts, labels, normal_feature_matrix, anomaly_eval_matrix, anomaly_eval_labels
    )
    joblib.dump(prod_pipe, models_dir / "expense_classifier.joblib", compress=3)
    joblib.dump(anomaly_bundle, models_dir / "anomaly_detector.joblib", compress=3)
    (models_dir / "model_metrics.json").write_text(
        json.dumps(metrics, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return metrics


class SATCFDIMLEngine:
    """Loaded autonomous inference & Mexican SAT fiscal audit engine."""

    def __init__(self, models_dir: Path = MODELS_DIR) -> None:
        self.models_dir = models_dir
        self.classifier: Optional[Pipeline] = None
        self.anomaly_bundle: Optional[Dict[str, Any]] = None
        self.metrics: Dict[str, Any] = {}
        self._load()

    def _load(self) -> None:
        clf_p = self.models_dir / "expense_classifier.joblib"
        ano_p = self.models_dir / "anomaly_detector.joblib"
        met_p = self.models_dir / "model_metrics.json"
        if clf_p.exists():
            self.classifier = joblib.load(clf_p)
        if ano_p.exists():
            self.anomaly_bundle = joblib.load(ano_p)
        if met_p.exists():
            try:
                self.metrics = json.loads(met_p.read_text(encoding="utf-8"))
            except Exception:
                self.metrics = {}

    @property
    def is_ready(self) -> bool:
        return self.classifier is not None and self.anomaly_bundle is not None

    def classify_record(self, rec: Dict[str, Any]) -> Tuple[str, float]:
        """Predict Mexican accounting category + calibrated confidence for one CFDI."""
        tipo = rec.get("tipo", "")
        if tipo == "N":
            return ("Sueldos, Salarios y Nómina", 1.00)
        if tipo == "P":
            return ("Complemento de Pago (REP)", 1.00)
        if tipo == "T":
            return ("Traslado / Carta Porte", 1.00)

        if self.classifier is None:
            return ("Sin clasificar", 0.0)

        tasa_tag = ""
        if float(rec.get("iva_16", 0.0)) > 0:
            tasa_tag = "IVA_16"
        elif float(rec.get("iva_8", 0.0)) > 0:
            tasa_tag = "IVA_8"
        elif float(rec.get("base_exenta", 0.0)) > 0:
            tasa_tag = "EXENTO"

        text = build_classifier_text(
            clave_prod_serv=rec.get("clave_prod_serv_principal", ""),
            concepto=rec.get("conceptos", ""),
            uso_cfdi_cod=rec.get("uso_cfdi_cod", ""),
            emisor_nombre=rec.get("emisor_canon", rec.get("emisor_nombre", "")),
            tasa_iva=tasa_tag,
            tiene_retenciones=float(rec.get("imp_retenidos", 0.0)) > 0,
        )
        probs = self.classifier.predict_proba([text])[0]
        best_idx = int(np.argmax(probs))
        label = str(self.classifier.classes_[best_idx])
        conf = float(probs[best_idx])
        return (label, round(conf, 4))

    def enrich_taxpayer_bundle(self, bundle: Dict[str, Any]) -> Dict[str, Any]:
        """Run silent ML classification + deterministic Mexican SAT fiscal audit on a taxpayer."""
        records: List[Dict[str, Any]] = bundle["records"]
        if not records:
            bundle["alerts"] = []
            return bundle

        # Collect paid UUIDs & their payment method from Complementos de Pago (Tipo P)
        paid_uuids: Dict[str, List[str]] = defaultdict(list)
        for r in records:
            if r["tipo"] == "P":
                for p in r.get("pagos_rep", []):
                    if p.get("id_documento"):
                        paid_uuids[p["id_documento"]].append(p.get("forma_pago_cod", ""))

        amounts_by_role_tipo: Dict[Tuple[str, str], List[float]] = defaultdict(list)
        dup_index: Dict[Tuple[str, str, float], List[Tuple[int, Optional[date]]]] = defaultdict(list)

        for i, r in enumerate(records):
            if r["tipo"] in ("I", "E", "N") and r["total_mxn"] > 0:
                amounts_by_role_tipo[(r["rol_contribuyente"], r["tipo"])].append(r["total_mxn"])
                dup_index[(r["emisor_rfc"], r["receptor_rfc"], round(r["total_mxn"], 2))].append(
                    (i, r["fecha_emision"])
                )

        dup_indices: Set[int] = set()
        for _, entries in dup_index.items():
            if len(entries) < 2:
                continue
            entries_sorted = sorted(entries, key=lambda x: x[1] or date(1900, 1, 1))
            for a_idx in range(len(entries_sorted) - 1):
                i1, d1 = entries_sorted[a_idx]
                i2, d2 = entries_sorted[a_idx + 1]
                if d1 and d2 and abs((d2 - d1).days) <= 3:
                    dup_indices.add(i1)
                    dup_indices.add(i2)

        ml_scores = np.zeros(len(records), dtype=float)
        ml_flags = np.zeros(len(records), dtype=bool)
        if self.anomaly_bundle is not None:
            X_mat = np.vstack([extract_anomaly_features(r) for r in records])
            # Guard feature dimension compatibility if older model loaded
            expected_dim = self.anomaly_bundle["scaler"].n_features_in_
            if X_mat.shape[1] == expected_dim:
                X_scaled = self.anomaly_bundle["scaler"].transform(X_mat)
                ml_scores = self.anomaly_bundle["model"].decision_function(X_scaled)
                ml_flags = self.anomaly_bundle["model"].predict(X_scaled) == -1

        alerts: List[Dict[str, Any]] = []

        for idx, r in enumerate(records):
            cat, conf = self.classify_record(r)
            r["cuenta_contable"] = cat
            r["confianza_ml"] = conf
            r["ml_anomaly_score"] = round(float(ml_scores[idx]), 4)
            r["deduccion_personal_estatus"] = ""
            r["deduccion_personal_motivo"] = ""

            row_alerts: List[Tuple[str, str]] = []

            # Rule 1: Structural / stamping error check
            if r.get("error_timbrado") == "SI":
                row_alerts.append(("Alto", f"Error de timbrado o estructura: {r.get('error_timbrado_detalle', '')}"))

            # Rule 2: Art. 151 LISR Personal Deductions (D01 - D10)
            is_ded_pers = (
                r["rol_contribuyente"] == "Recibido"
                and r["tipo"] == "I"
                and r.get("uso_cfdi_cod") in DEDUCCION_PERSONAL_USOS
            )
            if is_ded_pers:
                fp_cod = r.get("forma_pago_cod", "")
                if fp_cod == "01":
                    r["deduccion_personal_estatus"] = "No procede"
                    r["deduccion_personal_motivo"] = "Pago en efectivo (Art. 151 LISR exige medio bancarizado)"
                    row_alerts.append(("Alto", "Deducción personal (Art. 151 LISR) pagada en efectivo — no deducible"))
                elif fp_cod in FORMAS_PAGO_BANCARIZADAS_ART151:
                    r["deduccion_personal_estatus"] = "Procede"
                    r["deduccion_personal_motivo"] = "Cumple forma de pago bancarizada y Uso de CFDI"
                elif fp_cod == "99" and r["uuid"] in paid_uuids:
                    rep_fps = paid_uuids[r["uuid"]]
                    if any(f in FORMAS_PAGO_BANCARIZADAS_ART151 for f in rep_fps):
                        r["deduccion_personal_estatus"] = "Procede"
                        r["deduccion_personal_motivo"] = "Liquidada mediante REP con medio bancarizado"
                    else:
                        r["deduccion_personal_estatus"] = "No procede"
                        r["deduccion_personal_motivo"] = "REP sin forma de pago bancarizada (Art. 151 LISR)"
                        row_alerts.append(("Alto", "Deducción personal con REP en efectivo o no bancarizado"))
                else:
                    r["deduccion_personal_estatus"] = "Revisar"
                    r["deduccion_personal_motivo"] = "Verificar medio de pago bancarizado para Declaración Anual"
                    row_alerts.append(("Revisar", "Deducción personal sin pago bancarizado confirmado"))

            # Rule 3: Art. 27 Fracc. III LISR — Operating expense cash payment > $2,000 MXN
            elif (
                r["rol_contribuyente"] == "Recibido"
                and r["tipo"] == "I"
                and r.get("forma_pago_cod") == "01"
                and r["total_mxn"] > 2000.0
            ):
                row_alerts.append(("Alto", "Pago en efectivo mayor a $2,000 MXN (revisar deducibilidad Art. 27 LISR)"))

            # Rule 4: SAT PUE vs PPD emission consistency
            if r["tipo"] in ("I", "E"):
                mp = r.get("metodo_pago", "")
                fp_cod = r.get("forma_pago_cod", "")
                if mp == "PUE" and fp_cod == "99":
                    row_alerts.append(("Alto", "Inconsistencia SAT: método PUE con Forma de Pago 99 (Por definir)"))
                elif mp == "PPD" and fp_cod and fp_cod != "99":
                    row_alerts.append(("Revisar", f"Inconsistencia SAT: método PPD con Forma de Pago {fp_cod} (debe ser 99)"))

            # Rule 5: Cross-year Fecha de Pago vs Fecha de Emisión (Nómina)
            if (
                r["tipo"] == "N"
                and r["fecha_pago"]
                and r["fecha_emision"]
                and r["fecha_pago"].year != r["fecha_emision"].year
            ):
                row_alerts.append(
                    ("Revisar", f"Fecha de Pago ({r['fecha_pago'].year}) en ejercicio distinto a Emisión ({r['fecha_emision'].year})")
                )

            # Rule 6: PPD invoice without REP in batch
            if r["tipo"] == "I" and r.get("metodo_pago") == "PPD" and r["uuid"] not in paid_uuids:
                row_alerts.append(("Revisar", "Factura PPD sin Complemento de Pago (REP) en este lote"))

            # Rule 7: Potential duplicate invoice
            if idx in dup_indices and r["tipo"] in ("I", "E"):
                row_alerts.append(("Alto", "Posible duplicado (mismo emisor, monto exacto y fecha cercana)"))

            # Rule 8: Statistical anomaly detector (Isolation Forest)
            grp_vals = amounts_by_role_tipo.get((r["rol_contribuyente"], r["tipo"]), [])
            if ml_flags[idx] and r["tipo"] in ("I", "E", "N") and ml_scores[idx] < -0.06:
                is_strong_z = False
                if len(grp_vals) >= 5:
                    med = float(np.median(grp_vals))
                    mad = float(np.median(np.abs(np.array(grp_vals) - med))) or 1.0
                    mod_z = 0.6745 * abs(r["total_mxn"] - med) / mad
                    is_strong_z = mod_z >= 3.5
                if is_strong_z or ml_scores[idx] < -0.14:
                    row_alerts.append(("Revisar", "Monto o perfil inusual respecto al patrón habitual — conviene verificar"))

            # Rule 9: Low categorization confidence on facturas
            if r["tipo"] in ("I", "E") and conf < 0.55 and not row_alerts:
                row_alerts.append(("Revisar", "Validar cuenta contable sugerida"))

            if any(sev == "Alto" for sev, _ in row_alerts):
                r["nivel_riesgo"] = "Alto"
            elif row_alerts:
                r["nivel_riesgo"] = "Revisar"
            else:
                r["nivel_riesgo"] = "Normal"

            r["observacion_fiscal"] = " | ".join(msg for _, msg in row_alerts)

            for sev, msg in row_alerts:
                dt = r["fecha_pago"] if (r["tipo"] == "N" and r["fecha_pago"]) else r["fecha_emision"]
                alerts.append({
                    "Severidad": sev,
                    "Rol": r["rol_contribuyente"],
                    "Efecto": r["efecto"],
                    "Fecha": dt,
                    "Contraparte": (
                        r.get("emisor_canon", r["emisor_nombre"])
                        if r["rol_contribuyente"] == "Recibido"
                        else r.get("receptor_canon", r["receptor_nombre"])
                    ),
                    "UUID": r["uuid"],
                    "Total": r["total_mxn"],
                    "Observación": msg,
                })

        bundle["alerts"] = alerts
        return bundle
