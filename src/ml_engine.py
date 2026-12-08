"""
Autonomous Machine Learning Engine for Mexican SAT CFDIs.

Two complementary ML models + deterministic Mexican SAT fiscal audit rules:
  1. Expense / Cuenta Contable Classifier:
     TF-IDF (word + char_wb n-grams) + Calibrated LinearSVC trained on the
     52,514-entry official SAT `c_ClaveProdServ` catalog + Mexican invoice phrasings.
  2. Fiscal Anomaly & Risk Detector:
     RobustScaler + IsolationForest combined with Mexican LISR / CFF audit rules
     (Efectivo > $2,000 MXN, Cross-Year FechaPago, PPD without REP, Duplicates,
     and Arithmetic Reconciliation).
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
from sklearn.preprocessing import RobustScaler
from sklearn.svm import LinearSVC

from .sat_catalogs import PROJECT_ROOT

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
) -> str:
    """Build combined structured + free-text feature string for the NLP classifier."""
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
    n_conc = len(rec.get("conceptos_detalle", [])) or 1

    return np.array(
        [
            math.log1p(total_mxn),
            iva_ratio,
            ret_ratio,
            desc_ratio,
            math.log1p(days_diff),
            is_efectivo,
            is_ppd,
            is_weekend,
            math.log1p(n_conc),
        ],
        dtype=float,
    )


def build_expense_pipeline() -> Pipeline:
    """Construct the word+char TF-IDF + Calibrated LinearSVC classification pipeline."""
    vectorizer = FeatureUnion(
        [
            (
                "word",
                TfidfVectorizer(
                    ngram_range=(1, 2),
                    sublinear_tf=True,
                    min_df=2,
                    max_features=30000,
                ),
            ),
            (
                "char",
                TfidfVectorizer(
                    analyzer="char_wb",
                    ngram_range=(3, 5),
                    sublinear_tf=True,
                    min_df=3,
                    max_features=25000,
                ),
            ),
        ]
    )
    clf = CalibratedClassifierCV(
        LinearSVC(C=1.0, class_weight="balanced", random_state=42),
        cv=3,
        method="sigmoid",
    )
    return Pipeline([("features", vectorizer), ("clf", clf)])


def train_and_save_models(
    texts: List[str],
    labels: List[str],
    normal_feature_matrix: np.ndarray,
    anomaly_eval_matrix: Optional[np.ndarray] = None,
    anomaly_eval_labels: Optional[np.ndarray] = None,
    models_dir: Path = MODELS_DIR,
) -> Dict[str, Any]:
    """Train both ML models, compute held-out validation metrics, and persist artifacts."""
    models_dir.mkdir(parents=True, exist_ok=True)

    # 1. Stratified Train/Test Split for Expense Classifier
    X_train, X_test, y_train, y_test = train_test_split(
        texts, labels, test_size=0.20, random_state=42, stratify=labels
    )
    pipe = build_expense_pipeline()
    pipe.fit(X_train, y_train)

    y_pred = pipe.predict(X_test)
    acc = float(accuracy_score(y_test, y_pred))
    macro_f1 = float(f1_score(y_test, y_pred, average="macro"))
    weighted_f1 = float(f1_score(y_test, y_pred, average="weighted"))
    report_dict = classification_report(y_test, y_pred, output_dict=True, zero_division=0)

    # Refit final production classifier on 100% of data for maximum recall
    final_pipe = build_expense_pipeline()
    final_pipe.fit(texts, labels)
    joblib.dump(final_pipe, models_dir / "expense_classifier.joblib", compress=3)

    # 2. Unsupervised Fiscal Anomaly Detector (RobustScaler + IsolationForest)
    scaler = RobustScaler()
    X_norm_scaled = scaler.fit_transform(normal_feature_matrix)
    iso = IsolationForest(
        n_estimators=200,
        contamination=0.04,
        max_samples="auto",
        random_state=42,
        n_jobs=-1,
    )
    iso.fit(X_norm_scaled)
    joblib.dump({"scaler": scaler, "model": iso}, models_dir / "anomaly_detector.joblib", compress=3)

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
    (models_dir / "model_metrics.json").write_text(
        json.dumps(metrics, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return metrics


class SATCFDIMLEngine:
    """Loaded autonomous ML inference engine for Mexican SAT CFDIs."""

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
        """Predict Mexican accounting category + confidence for one CFDI record."""
        tipo = rec.get("tipo", "")
        if tipo == "N":
            return ("Sueldos, Salarios y Nómina", 1.00)
        if tipo == "P":
            return ("Complemento de Pago (REP)", 1.00)
        if tipo == "T":
            return ("Traslado / Carta Porte", 1.00)

        if self.classifier is None:
            return ("Sin clasificar (modelo no cargado)", 0.0)

        text = build_classifier_text(
            clave_prod_serv=rec.get("clave_prod_serv_principal", ""),
            concepto=rec.get("conceptos", ""),
            uso_cfdi_cod=rec.get("uso_cfdi_cod", ""),
            emisor_nombre=rec.get("emisor_canon", rec.get("emisor_nombre", "")),
        )
        probs = self.classifier.predict_proba([text])[0]
        best_idx = int(np.argmax(probs))
        label = str(self.classifier.classes_[best_idx])
        conf = float(probs[best_idx])
        return (label, round(conf, 4))

    def enrich_taxpayer_bundle(self, bundle: Dict[str, Any]) -> Dict[str, Any]:
        """Run ML classification + hybrid SAT/ML anomaly audit on all records of a taxpayer."""
        records: List[Dict[str, Any]] = bundle["records"]
        if not records:
            bundle["alerts"] = []
            return bundle

        # Collect all UUIDs paid via Complemento de Pago (Tipo P) inside this taxpayer's batch
        paid_uuids: Set[str] = set()
        for r in records:
            if r["tipo"] == "P":
                for p in r.get("pagos_rep", []):
                    if p.get("id_documento"):
                        paid_uuids.add(p["id_documento"])

        # Precompute group amount statistics for duplicate & statistical outlier checks
        amounts_by_role_tipo: Dict[Tuple[str, str], List[float]] = defaultdict(list)
        dup_index: Dict[Tuple[str, str, float], List[Tuple[int, Optional[date]]]] = defaultdict(list)

        for i, r in enumerate(records):
            if r["tipo"] in ("I", "E", "N") and r["total_mxn"] > 0:
                amounts_by_role_tipo[(r["rol_contribuyente"], r["tipo"])].append(r["total_mxn"])
                dup_index[(r["emisor_rfc"], r["receptor_rfc"], round(r["total_mxn"], 2))].append(
                    (i, r["fecha_emision"])
                )

        # Identify potential duplicates (same emisor, receptor, exact total within 3 days)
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

        # Batch Isolation Forest scoring
        ml_scores = np.zeros(len(records), dtype=float)
        ml_flags = np.zeros(len(records), dtype=bool)
        if self.anomaly_bundle is not None:
            X_mat = np.vstack([extract_anomaly_features(r) for r in records])
            X_scaled = self.anomaly_bundle["scaler"].transform(X_mat)
            ml_scores = self.anomaly_bundle["model"].decision_function(X_scaled)
            ml_flags = self.anomaly_bundle["model"].predict(X_scaled) == -1

        alerts: List[Dict[str, Any]] = []

        for idx, r in enumerate(records):
            cat, conf = self.classify_record(r)
            r["cuenta_contable"] = cat
            r["confianza_ml"] = conf
            r["ml_anomaly_score"] = round(float(ml_scores[idx]), 4)

            row_alerts: List[Tuple[str, str]] = []  # (severity, concise Spanish message)

            # Rule 1: Arithmetic balance check
            if r["tipo"] == "N":
                neto_calc = round(
                    r["perc_grav"] + r["perc_exen"] + r["otros_pagos"]
                    - (r["ded_isr"] + r["ded_imss"] + r["ded_otras"]),
                    2,
                )
                if abs(neto_calc - r["total"]) > 0.02:
                    row_alerts.append(("Alto", f"Diferencia aritmética Nómina (calc {neto_calc:,.2f} vs XML {r['total']:,.2f})"))
            elif r["tipo"] in ("I", "E"):
                tot_calc = round(r["subtotal"] - r["descuento"] + r["imp_trasladados"] - r["imp_retenidos"], 2)
                if abs(tot_calc - r["total"]) > 0.02:
                    row_alerts.append(("Alto", f"Diferencia aritmética CFDI (calc {tot_calc:,.2f} vs XML {r['total']:,.2f})"))

            # Rule 2: LISR Art. 27 Fracc. III — Cash payment > $2,000 MXN (Recibidos Ingreso)
            if (
                r["rol_contribuyente"] == "Recibido"
                and r["tipo"] == "I"
                and r["forma_pago_cod"] == "01"
                and r["total_mxn"] > 2000.0
            ):
                row_alerts.append(("Alto", "Pago en efectivo > $2,000 MXN (posible no deducible Art. 27 LISR)"))

            # Rule 3: Cross-year Fecha de Pago vs Fecha de Emisión (Nómina)
            if (
                r["tipo"] == "N"
                and r["fecha_pago"]
                and r["fecha_emision"]
                and r["fecha_pago"].year != r["fecha_emision"].year
            ):
                row_alerts.append(
                    ("Revisar", f"Fecha de Pago ({r['fecha_pago'].year}) distinta a Emisión ({r['fecha_emision'].year})")
                )

            # Rule 4: PPD invoice without REP in batch
            if r["tipo"] == "I" and r["metodo_pago"] == "PPD" and r["uuid"] not in paid_uuids:
                row_alerts.append(("Revisar", "Factura PPD sin Complemento de Pago (REP) en el lote"))

            # Rule 5: Potential duplicate invoice (different UUID, same vendor/amount within 3 days)
            if idx in dup_indices and r["tipo"] in ("I", "E"):
                row_alerts.append(("Alto", "Posible duplicado (mismo emisor, monto exacto y fecha cercana)"))

            # Rule 6: ML Isolation Forest statistical outlier (calibrated to avoid false alarms on tiny batches)
            grp_vals = amounts_by_role_tipo.get((r["rol_contribuyente"], r["tipo"]), [])
            if ml_flags[idx] and r["tipo"] in ("I", "E", "N") and ml_scores[idx] < -0.06:
                is_strong_z = False
                if len(grp_vals) >= 5:
                    med = float(np.median(grp_vals))
                    mad = float(np.median(np.abs(np.array(grp_vals) - med))) or 1.0
                    mod_z = 0.6745 * abs(r["total_mxn"] - med) / mad
                    is_strong_z = mod_z >= 3.5
                if is_strong_z or ml_scores[idx] < -0.14:
                    row_alerts.append(("Revisar", f"Perfil/monto atípico detectado por ML (score {ml_scores[idx]:.2f})"))

            # Rule 7: Low ML categorization confidence on facturas (flag for quick human review)
            if r["tipo"] in ("I", "E") and conf < 0.55 and not row_alerts:
                row_alerts.append(("Revisar", f"Clasificación contable con confianza baja ({conf:.0%}) — validar cuenta"))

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
                    "Contraparte": r["emisor_canon"] if r["rol_contribuyente"] == "Recibido" else r["receptor_canon"],
                    "UUID": r["uuid"],
                    "Total": r["total_mxn"],
                    "Observación": msg,
                })

        bundle["alerts"] = alerts
        return bundle
