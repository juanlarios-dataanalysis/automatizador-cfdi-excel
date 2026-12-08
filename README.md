# SAT CFDI AI Workbench — Papel de Trabajo Contable Autónomo

A standalone Python + Machine Learning web application for Mexican accountants (*Contadores Públicos*) and finance teams that turns **SAT *Descarga Masiva* `.zip` / `.xml` files** (CFDI 3.3 & 4.0, Nómina 1.2, Pagos 2.0 / REP) into clean, formula-driven **Excel workpapers (*Papeles de Trabajo Contables*)** in under a second.

---

## Key Capabilities

1. **Automatic Multi-Taxpayer Splitting (*Personas Físicas* & *Personas Morales*):**
   - Upload a single client's SAT download → generates **1 clean Excel** (`Papel_de_Trabajo_<RFC>_<Nombre>.xlsx`).
   - Upload a mixed `.zip` containing multiple clients → automatically separates each taxpayer entity using a deterministic weighted hitting-set algorithm over the `Emisor ↔ Receptor` graph, splits **Emitidos** vs. **Recibidos**, and outputs **1 Excel per client + `00_Indice_General_Despacho.xlsx`** packaged in a `.zip`.
2. **100% Deterministic SAT Anexo 20 Financial Math:**
   - Exact CFDI 3.3 & 4.0 parsing (`I`, `E`, `N`, `P`, `T`), official SAT catalogs (`c_UsoCFDI`, `c_FormaPago`, `c_RegimenFiscal`, `c_TipoRegimen`), SAT *Visor de Nómina* `Fecha de Pago` year classification, live Excel `SUMIFS` / `COUNTIFS` / `SUM` formulas, Mexican dates (`dd/mm/yyyy`), and Landscape print setup.
3. **Autonomous Machine Learning Layer (`scikit-learn`):**
   - **Expense & Accounting Ledger Classifier** (`Word + Char-WB TF-IDF` + `Calibrated LinearSVC`): Trained on **25,042 examples** derived from the official **52,514-entry SAT `c_ClaveProdServ` catalog** + real Mexican commercial invoice phrasing across **14 Mexican accounting categories** — **93.75% Accuracy / 92.46% Macro-F1** on 5,009 held-out test samples (accurate even when vendors use `ClaveProdServ = 01010101`).
   - **Hybrid Fiscal Risk & Anomaly Detector** (`RobustScaler + IsolationForest` — **87.76% Precision / 80.00% F1** + Mexican SAT LISR/CFF audit rules): Flags cash payments `> $2,000 MXN` (Art. 27 LISR), cross-year `Fecha de Pago` vs. `Fecha de Emisión`, `PPD` invoices missing a `Complemento de Pago (REP)`, potential duplicate invoices, arithmetic mismatches, and statistical amount/profile outliers.
4. **Zero-Persistence Privacy:**
   - Uploaded XMLs and ZIPs are processed strictly in RAM and never saved to disk.

---

## Project Structure

```text
sat-cfdi-ai-workbench/
├── app.py                                              # Standalone Streamlit web application
├── requirements.txt                                    # Deployment dependencies
├── src/
│   ├── sat_catalogs.py                                 # Official SAT Anexo 20 catalogs & RFC classifier
│   ├── cfdi_parser.py                                  # CFDI 3.3/4.0 parser + Multi-Taxpayer Auto-Splitter
│   ├── ml_engine.py                                    # Autonomous ML classifier + hybrid fiscal auditor
│   ├── excel_builder.py                                # Formula-driven Papel de Trabajo .xlsx & .zip builder
│   └── sat_training_data.py                            # Official SAT corpus + zero-PII 3-client demo generator
├── notebooks/
│   └── 01_SAT_CFDI_ML_Training_and_Evaluation.ipynb    # Reproducible PACE ML training & validation notebook
├── models/
│   ├── expense_classifier.joblib                       # Trained NLP accounting classifier (93.75% acc)
│   ├── anomaly_detector.joblib                         # Trained Isolation Forest fiscal anomaly detector
│   └── model_metrics.json                              # Verified held-out validation metrics
├── sample_data/
│   └── Demo_Descarga_Masiva_SAT_MultiCliente.zip       # Zero-PII 3-client demo ZIP (27 CFDI 4.0 XMLs)
├── scripts/
│   └── fetch_sat_catalogs.py                           # Re-download official SAT JSON catalogs for retraining
└── tests/
    └── test_pipeline.py                                # Automated end-to-end verification suite
```

---

## Run Locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

### Retrain Models from Scratch (Optional)

```bash
python scripts/fetch_sat_catalogs.py
jupyter nbconvert --to notebook --execute --inplace notebooks/01_SAT_CFDI_ML_Training_and_Evaluation.ipynb
```

---

## Deploy Free & Standalone on Streamlit Community Cloud (2 Minutes)

1. Push this repository to GitHub (completely independent of Antigravity).
2. Go to [share.streamlit.io](https://share.streamlit.io) → **Create app** → pick this GitHub repo, branch `main`, main file `app.py`.
3. Click **Deploy** — you get a permanent live HTTPS link (e.g. `https://sat-cfdi-ai-workbench.streamlit.app`) you can share directly with accountants and demo clients!

---

*Built by Juan Pablo Larios — Data Science & Financial Automation.*
