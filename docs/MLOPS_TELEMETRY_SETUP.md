# Activación de Sincronización Remota de Aprendizaje Anonimizado (MLOps)

La aplicación registra automáticamente patrones comerciales genéricos **sin datos personales (cero PII)** en cada corrida válida y en cada corrección contable de los usuarios.

Como el almacenamiento local de Streamlit Community Cloud es temporal entre reinicios, para que esos patrones anonimizados se sincronicen automáticamente con tu pipeline mensual de **GitHub Actions** (`.github/workflows/retrain_ml.yml`), solo configura dos secretos en Streamlit Cloud:

1. En GitHub, genera un **Fine-grained Personal Access Token** con permiso `Contents: Read and write` únicamente sobre el repositorio `juanlarios-dataanalysis/automatizador-cfdi-excel` (o un repositorio privado dedicado a telemetría).
2. En Streamlit Community Cloud (`Manage app -> Settings -> Secrets`), pega:

```toml
FEEDBACK_GITHUB_TOKEN = "github_pat_tu_token_aqui"
FEEDBACK_GITHUB_REPO = "juanlarios-dataanalysis/automatizador-cfdi-excel"
```

3. Guarda cambios. A partir de ese momento:
   - Cada corrida exitosa con comprobantes válidos agrega únicamente patrones generalizados (`clave_prod_serv`, `uso_cfdi_cod`, `tasa_iva`, `rango_monto`, `concepto_anonimo`, `cuenta_contable`) a `data/anonymized_feedback.jsonl`.
   - El workflow mensual `.github/workflows/retrain_ml.yml` reentrena el modelo automáticamente, valida el Quality Gate **Champion / Challenger** (`Accuracy >= 93%`, `Macro-F1 >= 92%`, sin regresión) y actualiza los pesos portables `.npz` / `.json`.
