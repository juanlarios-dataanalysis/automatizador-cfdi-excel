# Automatizador CFDI · XML y ZIP a Excel

Aplicación web independiente en Python para convertir archivos XML y descargas masivas (`.zip`) del **SAT en México** (**CFDI 3.3 y 4.0**, **Nómina 1.2** y **Complementos de Pago REP 1.0/2.0**) en **Papeles de Trabajo Contables en Excel** alineados a los estándares oficiales de los **4 Visores del SAT**.

- **Aplicación en vivo:** https://automatizador-cfdi-excel.streamlit.app/

---

## Capacidades Principales (v2.2)

1. **Contabilidad Formal Completa (SAT Anexo 24 v1.3):**
   - **Pólizas Contables de Partida Doble (`Ingreso`, `Egreso`, `Diario`):** cálculo en aritmética exacta (`Decimal`) garantizando `Debe = Haber` al centavo (`$0.00` diferencia) con tratamiento oficial de **PUE** (flujo inmediato), **PPD** (provisión en Diario) y **REP 2.0** (reclasificación proporcional automática de IVA `209.01 -> 208.01` y `119.01 -> 118.01`), retenciones **RESICO `1.25%`**, honorarios/arrendamiento `10%`, IVA retenido `2/3`, **Nómina 1.2** (Patrón y Trabajador), **Notas de Crédito (`E`)** y activos fijos (`I01`–`I08`).
   - **Catálogo de Cuentas Editable (`Código Agrupador SAT`):** vincula automáticamente las clasificaciones contables ML al catálogo oficial del SAT, soporta cuentas de Clientes/Proveedores en modo **Global** o **Subcuenta automática por RFC**, y permite personalizar cuentas desde pantalla sin archivos manuales.
   - **3 Formatos Profesionales de Entrega:** (1) 4 hojas integradas y libro contable independiente en **Excel** (`Pólizas Contables`, `Balanza de Comprobación`, `Estado de Resultados`, `Catálogo Anexo 24`), (2) paquete **XML oficial SAT Anexo 24 v1.3** (`CatalogoCuentas`, `BalanzaComprobacion`, `PolizasPeriodo` con `PLZ:CompNal` y `UUID_CFDI`), y (3) **Layout CONTPAQi (`.txt`)** + **Libro Diario (`.csv`)**.
2. **Alineación a los 4 Visores Oficiales del SAT:**
   - **Visor de Nómina (`Detalle Mensual Nómina` + `UUIDs Nómina`):** Matriz horizontal `Total | Enero ... Diciembre` agrupada por **Ejercicio y Mes de Fecha de Pago** con fórmulas vivas (`SUMIFS` / `COUNTIFS`), desglose de **Aguinaldo exento (`002`)**, **Prima vacacional exenta (`021`)**, **PTU exenta (`003`)**, **ISR retenido y claves de ajuste oficiales** (`024`, `026`, `042`, `101`, `001`, `004`, `005`), **Subsidio al empleo** y hoja oficial de `UUIDs` con validación de `Error de Timbrado`.
   - **Visor de Facturas Emitidas y Recibidas (`Detalle Mensual Facturas`):** Matriz mensual `Enero–Diciembre` separando **PUE vs. PPD**, bases e impuestos por tasa (**IVA 16%**, **IVA 8%**, **IVA 0%**, **Base Exenta**, **IEPS**), **Retenciones de ISR e IVA**, **Notas de Crédito (`E`)** y flujo de **Complementos de Pago (`P`)**. Vista completa o compacta configurable en `Preferencias`.
   - **Visor de Deducciones Personales (`Deducciones Personales` — Art. 151 LISR):** Identifica automáticamente comprobantes `D01`–`D10` y valida el requisito de forma de pago bancarizada (*Procede / Revisar / No procede*).
   - **Folio Fiscal (`UUID`) visible en todas las tablas** (tanto en pantalla como al frente de cada hoja de Excel) para cotejo directo contra el portal del SAT.
2. **Conciliador Automático contra Excel del Visor SAT:**
   - Permite subir opcionalmente el archivo `.xlsx` oficial descargado del **Visor de Nómina del SAT** (`DetalleMensual` y `UUIDs`) para detectar al instante **UUIDs faltantes en tus XMLs**, **UUIDs adicionales** y **diferencias mensuales al centavo**, exportables en la hoja `Conciliación Visor SAT`.
3. **Separación Automática Multi-Contribuyente (*Personas Físicas* y *Personas Morales*):**
   - Un contribuyente -> genera **1 Excel** (`Papel_de_Trabajo_<RFC>_<Nombre>.xlsx`).
   - Múltiples contribuyentes mezclados en un solo `.zip` -> detecta cada entidad fiscal automáticamente, separa *Emitidos* y *Recibidos*, y entrega **1 Excel por cliente + `00_Indice_General_Despacho.xlsx`** en un solo `.zip`.
4. **Filtros Interactivos, Modo Claro/Oscuro y Preferencias:**
   - Filtrado en tiempo real por ejercicio, mes, tipo, contraparte, método (`PUE`/`PPD`), búsqueda por UUID/RFC/concepto y filtro de observaciones, con descarga del reporte completo o de la vista filtrada.
   - Clasificación contable inteligente y auditoría fiscal automática (Art. 27 y 151 LISR, consistencia `PUE`/`PPD`, `PPD` sin `REP`, cruce de ejercicio en nómina, duplicados y anomalías estadísticas), con edición directa de cuentas contables en pantalla.
5. **Privacidad Fiscal y Reentrenamiento Seguro (MLOps sin PII):**
   - Todos los archivos XML/ZIP se procesan exclusivamente en memoria RAM.
   - El pipeline automático **Champion / Challenger** (`.github/workflows/retrain_ml.yml`) actualiza catálogos oficiales del SAT, integra correcciones estrictamente anonimizadas (limpiadas con `src/privacy_anonymizer.py`, sin RFC, nombres, UUID ni montos exactos) y solo promueve modelos que superan los umbrales de calidad.

---

## Estructura del Proyecto

```text
automatizador-cfdi-excel/
├── app.py                                              # Aplicación web Streamlit (Claro/Oscuro, filtros, conciliación)
├── requirements.txt                                    # Dependencias de producción
├── .github/workflows/retrain_ml.yml                    # Pipeline MLOps Champion/Challenger mensual
├── src/
│   ├── sat_catalogs.py                                 # Catálogos oficiales SAT Anexo 20 y Nómina 1.2
│   ├── anexo24_catalog.py                              # Catálogo oficial Código Agrupador SAT (Anexo 24)
│   ├── accounting_policies.py                          # Motor puro de pólizas, balanza y estado de resultados
│   ├── accounting_exporters.py                         # Exportadores XML SAT v1.3, CONTPAQi TXT, CSV y Excel
│   ├── cfdi_parser.py                                  # Parser CFDI 3.3/4.0 + separador multi-contribuyente
│   ├── sat_visor_reconciler.py                         # Conciliador 1-a-1 contra Excel oficial del Visor SAT
│   ├── ml_engine.py                                    # Clasificador contable + auditoría fiscal híbrida
│   ├── privacy_anonymizer.py                           # Limpiador de PII y generalizador de retroalimentación
│   ├── retrain_pipeline.py                             # Reentrenamiento con Quality Gates (Champion/Challenger)
│   ├── excel_builder.py                                # Generador de Papeles de Trabajo estándar SAT (.xlsx / .zip)
│   └── sat_training_data.py                            # Corpus oficial SAT y generador sintético sin PII
├── models/
│   ├── expense_classifier_weights.npz                  # Pesos portables NumPy (independientes de versión Python/sklearn)
│   ├── expense_classifier_vocab.json                   # Vocabulario SAT TF-IDF portable
│   └── model_metrics.json                              # Métricas verificadas en conjunto de prueba
├── docs/
│   └── MLOPS_TELEMETRY_SETUP.md                        # Guía para activar sincronización remota sin PII
├── notebooks/
│   └── 01_SAT_CFDI_ML_Training_and_Evaluation.ipynb    # Notebook reproducible de entrenamiento y validación
├── scripts/
│   └── fetch_sat_catalogs.py                           # Descarga de catálogos oficiales SAT
└── tests/
    ├── test_pipeline.py                                # Pruebas automatizadas de punta a punta e higiene
    └── test_accounting_policies.py                     # Pruebas de partida doble, Anexo 24 XML y CONTPAQi
```

---

## Ejecución Local

```bash
pip install -r requirements.txt
streamlit run app.py
```

### Reentrenamiento y Pruebas

```bash
python scripts/fetch_sat_catalogs.py
python src/retrain_pipeline.py
python tests/test_pipeline.py
```

---

*Desarrollado por Juan Pablo Larios.*
