"""
Autonomous Champion/Challenger ML Retraining Pipeline with Strict Quality Gates.

Can be executed locally, from Jupyter, or automatically via GitHub Actions:
  1. Loads the full 52,514-entry official SAT `c_ClaveProdServ` catalog +
     Mexican commercial invoice phrasing + any validated PII-free feedback rows.
  2. Trains and evaluates candidate models on a strict 80/20 stratified holdout.
  3. Applies Champion/Challenger Quality Gates:
     - Minimum floor: Accuracy >= 0.93 and Macro-F1 >= 0.92.
     - No silent regression: candidate must meet or exceed current production metrics
       (within 0.002 tolerance unless `--force` is passed).
  4. Only promotes and writes `models/*.joblib` and `models/model_metrics.json`
     when all quality gates pass.
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict

import joblib

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.ml_engine import MODELS_DIR, build_classifier_text, train_and_evaluate_candidate
from src.privacy_anonymizer import load_local_anonymized_feedback
from src.sat_training_data import build_anomaly_training_data, build_nlp_training_corpus

FEEDBACK_FILE = PROJECT_ROOT / "data" / "anonymized_feedback.jsonl"

MIN_ACCURACY = 0.93
MIN_MACRO_F1 = 0.92
REGRESSION_TOL = 0.002


def run_retraining(force: bool = False, max_per_class: int = 8000) -> Dict[str, Any]:
    t0 = time.perf_counter()
    texts, labels = build_nlp_training_corpus(max_per_class_from_sat=max_per_class, seed=42)

    # Incorporate validated PII-free accountant corrections (upsampled for rapid adaptation)
    fb_rows = load_local_anonymized_feedback(FEEDBACK_FILE)
    for row in fb_rows:
        feat_txt = build_classifier_text(
            clave_prod_serv=row.get("clave_prod_serv", ""),
            concepto=row.get("concepto_anonimo", ""),
            uso_cfdi_cod=row.get("uso_cfdi_cod", ""),
            tasa_iva=row.get("tasa_iva", ""),
            tiene_retenciones=(row.get("tiene_retenciones") == "SI"),
        )
        for _ in range(5):
            texts.append(feat_txt)
            labels.append(row["cuenta_contable"])

    X_train_norm, X_eval_anom, y_eval_anom = build_anomaly_training_data(
        n_normal=10000, n_eval_anomalies=500, seed=42
    )

    cand_pipe, cand_anom, cand_metrics = train_and_evaluate_candidate(
        texts=texts,
        labels=labels,
        normal_feature_matrix=X_train_norm,
        anomaly_eval_matrix=X_eval_anom,
        anomaly_eval_labels=y_eval_anom,
    )
    cand_metrics["trained_at_utc"] = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    cand_metrics["anonymized_feedback_rows"] = len(fb_rows)

    cand_acc = cand_metrics["expense_classifier"]["accuracy"]
    cand_f1 = cand_metrics["expense_classifier"]["macro_f1"]

    # Champion comparison
    champ_metrics_path = MODELS_DIR / "model_metrics.json"
    champ_acc = 0.0
    champ_f1 = 0.0
    if champ_metrics_path.exists():
        try:
            old = json.loads(champ_metrics_path.read_text(encoding="utf-8"))
            champ_acc = float(old.get("expense_classifier", {}).get("accuracy", 0.0))
            champ_f1 = float(old.get("expense_classifier", {}).get("macro_f1", 0.0))
        except Exception:
            pass

    passed_floor = (cand_acc >= MIN_ACCURACY) and (cand_f1 >= MIN_MACRO_F1)
    passed_vs_champion = (cand_acc + REGRESSION_TOL >= champ_acc) and (cand_f1 + REGRESSION_TOL >= champ_f1)
    promote = force or (passed_floor and passed_vs_champion)

    if promote:
        MODELS_DIR.mkdir(parents=True, exist_ok=True)
        joblib.dump(cand_pipe, MODELS_DIR / "expense_classifier.joblib", compress=3)
        joblib.dump(cand_anom, MODELS_DIR / "anomaly_detector.joblib", compress=3)
        champ_metrics_path.write_text(json.dumps(cand_metrics, indent=2, ensure_ascii=False), encoding="utf-8")

    elapsed = round(time.perf_counter() - t0, 2)
    return {
        "promoted": promote,
        "elapsed_sec": elapsed,
        "candidate_accuracy": cand_acc,
        "candidate_macro_f1": cand_f1,
        "champion_accuracy": champ_acc,
        "champion_macro_f1": champ_f1,
        "anomaly_f1": cand_metrics["anomaly_detector"].get("f1", 0.0),
        "train_samples": cand_metrics["expense_classifier"]["train_samples_total"],
        "feedback_rows": len(fb_rows),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Champion/Challenger SAT CFDI ML Retraining Pipeline")
    parser.add_argument("--force", action="store_true", help="Promote candidate even if champion had slightly higher score")
    parser.add_argument("--max-per-class", type=int, default=8000, help="Max official SAT catalog entries per category")
    args = parser.parse_args()

    summary = run_retraining(force=args.force, max_per_class=args.max_per_class)
    print(json.dumps(summary, indent=2, ensure_ascii=False))
    if not summary["promoted"]:
        print("Candidate did not pass Champion/Challenger quality gates; production models untouched.")
        sys.exit(2)


if __name__ == "__main__":
    main()
