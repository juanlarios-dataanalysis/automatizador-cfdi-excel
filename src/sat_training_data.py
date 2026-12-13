"""
Official SAT Catalog Training Pipeline + Multi-Client CFDI 4.0 Demo Generator.

1. Uses the 52,514-entry official SAT `c_ClaveProdServ.json` catalog + Mexican
   real-world commercial phrasing to generate clean labeled NLP training data.
2. Generates realistic numerical CFDI distributions + labeled fiscal anomalies
   to train and evaluate the Isolation Forest model.
3. Generates a 100% synthetic (zero-PII) SAT CFDI 4.0 Multi-Client Descarga Masiva
   ZIP with 3 taxpayers (2 Personas Físicas + 1 Persona Moral), Emitidos, Recibidos,
   Nómina 1.2, Complementos de Pago (REP 2.0), and realistic fiscal alerts so any
   accountant can test the standalone web app in 1 click.
"""

from __future__ import annotations

import io
import math
import random
import uuid as uuidlib
import zipfile
from datetime import date, timedelta
from pathlib import Path
from typing import Dict, List, Tuple

import numpy as np

from .ml_engine import build_classifier_text
from .sat_catalogs import load_clave_prod_serv_catalog, map_sat_code_to_account

# Real-world Mexican commercial invoice phrasing per accounting category
# (augmented with and without SAT code so the NLP model stays accurate even on 01010101!)
MEXICAN_INVOICE_PHRASES: Dict[str, List[Tuple[str, str, str]]] = {
    "Salud y Honorarios Médicos": [
        ("85121600", "D01", "HONORARIOS MEDICOS POR CIRUGIA DE CATARATA CONSULTA OFTALMOLOGICA"),
        ("85121600", "D01", "CONSULTA MEDICA ESPECIALIDAD CARDIOLOGIA DIAGNOSTICO CLINICO"),
        ("85122001", "D01", "SERVICIOS DENTALES ODONTOLOGIA LIMPIEZA Y RESINA"),
        ("85121800", "D01", "ESTUDIOS DE LABORATORIO QUIMICA SANGUINEA Y BIOMETRIA HEMATICA"),
        ("85101500", "D01", "GASTOS HOSPITALARIOS QUIROFANO Y MEDICAMENTOS INTERNAMIENTO"),
        ("51101500", "G03", "COMPRA MEDICAMENTOS FARMACIA SAN PABLO ANTIBIOTICO RECETA"),
        ("85121600", "D01", "TERAPIA PSICOLOGICA Y CONSULTA NUTRICION CLINICA"),
        ("42142900", "D01", "LENTES OPTICOS GRADUADOS ARMAZON OFTALMICO"),
    ],
    "Combustibles y Lubricantes": [
        ("15101514", "G03", "GASOLINA MAGNA REGULAR 87 OCTANOS 45 LITROS ESTACION PEMEX"),
        ("15101515", "G03", "COMBUSTIBLE GASOLINA PREMIUM 91 OCTANOS CARGA VEHICULAR"),
        ("15101505", "G03", "DIESEL AUTOMOTRIZ ULTRA BAJO AZUFRE FLOTILLA"),
        ("15121501", "G03", "ACEITE LUBRICANTE SINTETICO MOTOR 5W30 ANTICONGELANTE"),
        ("15101514", "G03", "VALES DE GASOLINA Y CONSUMO COMBUSTIBLE SHELL MOBIL BP"),
    ],
    "Tecnología, Software y Telecomunicaciones": [
        ("81112501", "G03", "SERVICIO DE COMPUTO EN LA NUBE AWS GOOGLE CLOUD HOSTING SERVIDOR"),
        ("43231513", "G03", "LICENCIA ANUAL MICROSOFT 365 GOOGLE WORKSPACE ADOBE CREATIVE CLOUD"),
        ("43211503", "I04", "COMPUTADORA PORTATIL LAPTOP MACBOOK PRO 16GB SSD EQUIPO DE COMPUTO"),
        ("81161700", "G03", "SERVICIO DE INTERNET FIBRA OPTICA EMPRESARIAL TELMEX TOTALPLAY"),
        ("83111603", "G03", "PLAN TELEFONIA MOVIL CELULAR DATOS TELCEL AT&T"),
        ("81111508", "G03", "DESARROLLO DE SOFTWARE A LA MEDIDA APLICACION WEB Y API"),
        ("43211902", "I04", "MONITOR LED 27 PULGADAS TECLADO MOUSE ACCESORIOS COMPUTO"),
        ("43232304", "G03", "SUSCRIPCION MENSUAL SISTEMA CONTABLE CONTPAQI ASPEL NOI COI"),
    ],
    "Servicios Profesionales y Consultoría": [
        ("84111500", "G03", "HONORARIOS CONTABLES Y FISCALES DECLARACION MENSUAL ANUAL SAT"),
        ("80121600", "G03", "SERVICIOS LEGALES ASESORIA JURIDICA CORPORATIVA CONTRATOS LITIGIO"),
        ("80101500", "G03", "CONSULTORIA DE NEGOCIOS ESTRATEGIA COMERCIAL Y ANALISIS DE DATOS"),
        ("80111600", "G03", "SERVICIOS PROFESIONALES DE RECLUTAMIENTO Y RECURSOS HUMANOS"),
        ("84111600", "G03", "AUDITORIA FINANCIERA DICTAMEN FISCAL ESTADOS FINANCIEROS"),
        ("80121700", "G03", "HONORARIOS NOTARIALES PROTOCOLIZACION ACTA CONSTITUTIVA PODER"),
        ("81101500", "G03", "SERVICIOS DE INGENIERIA ARQUITECTURA PERITAJE Y AVALUO PROFESIONAL"),
        ("80101600", "G03", "GESTION DE PROYECTOS ASESORIA ADMINISTRATIVA Y FINANCIERA"),
    ],
    "Papelería y Gastos de Oficina": [
        ("14111507", "G03", "CAJA PAPEL BOND TAMAÑO CARTA 5000 HOJAS OFICINA"),
        ("44103103", "G03", "CARTUCHO TONER IMPRESORA LASER HP BROTHER TINTA NEGRA"),
        ("44121600", "G03", "ARTICULOS DE PAPELERIA CARPETAS PLUMAS FOLDERS ENGARGOLADO OFFICE DEPOT"),
        ("56112100", "I02", "SILLA ERGONOMICA EJECUTIVA Y ESCRITORIO DE OFICINA"),
        ("47131800", "G03", "INSUMOS DE LIMPIEZA OFICINA JABON CLORO PAPEL HIGIENICO"),
    ],
    "Viáticos, Hospedaje y Restaurantes": [
        ("90111501", "G03", "HOSPEDAJE HOTEL EJECUTIVO 3 NOCHES VIAJE DE NEGOCIOS MONTERREY"),
        ("90101501", "G03", "CONSUMO DE ALIMENTOS RESTAURANTE COMIDA EJECUTIVA VIATICOS"),
        ("78111500", "G03", "BOLETO DE AVION VUELO REDONDO CDMX GUADALAJARA AEROMEXICO VOLARIS"),
        ("78111808", "G03", "SERVICIO TRANSPORTE TERRESTRE UBER TAXI AEROPUERTO CASETAS PEAJE"),
        ("90101503", "G03", "SERVICIO DE CAFETERIA Y CATERING JUNTA DE TRABAJO"),
    ],
    "Transporte, Fletes y Logística": [
        ("78102200", "G03", "SERVICIO DE PAQUETERIA Y MENSAJERIA ENVIOS NACIONALES DHL ESTAFETA FEDEX"),
        ("78101800", "G03", "FLETE TERRESTRE CARGA CONSOLIDADA TRANSPORTE DE MERCANCIA"),
        ("78131800", "G03", "ALMACENAJE BODEGA LOGISTICA DISTRIBUCION Y MANIOBRAS"),
        ("78141500", "G03", "SERVICIOS ADUANALES DESPACHO IMPORTACION EXPORTACION"),
    ],
    "Mantenimiento, Construcción e Inmuebles": [
        ("80131502", "G03", "RENTA MENSUAL OFICINA LOCAL COMERCIAL ARRENDAMIENTO INMUEBLE"),
        ("72101507", "G03", "SERVICIO DE MANTENIMIENTO PREVENTIVO AIRE ACONDICIONADO Y ELECTRICIDAD"),
        ("78181500", "G03", "SERVICIO DE MANTENIMIENTO AUTOMOTRIZ AFINACION FRENOS Y LLANTAS"),
        ("72151500", "G03", "REMODELACION PINTURA PLOMERIA E INSTALACIONES GENERALES"),
        ("76111501", "G03", "SERVICIO DE LIMPIEZA Y SANITIZACION DE OFICINAS CORPORATIVAS"),
    ],
    "Servicios Financieros y Seguros": [
        ("84121500", "G03", "COMISIONES BANCARIAS MANEJO DE CUENTA TRANSFERENCIAS SPEI BBVA BANORTE"),
        ("84131602", "D07", "PRIMA DE SEGURO DE GASTOS MEDICOS MAYORES POLIZA ANUAL GNP AXA METLIFE"),
        ("84131503", "G03", "SEGURO AUTOMOTRIZ COBERTURA AMPLIA VEHICULO UTILITARIO QUALITAS"),
        ("84121700", "D05", "INTERESES REALES CREDITO HIPOTECARIO INFONAVIT FOVISSSTE BANCO"),
        ("84121600", "G03", "COMISION TERMINAL PUNTO DE VENTA CLIP MERCADOPAGO STRIPE OPENPAY"),
        ("84131601", "D06", "APORTACION VOLUNTARIA PLAN PERSONAL DE RETIRO AFORE SEGURO VIDA"),
        ("84141600", "G03", "SERVICIOS DE FACTORAJE ARRENDAMIENTO FINANCIERO Y FIANZAS"),
    ],
    "Servicios Públicos (Luz, Agua, Gas)": [
        ("83101800", "G03", "SUMINISTRO DE ENERGIA ELECTRICA CFE RECIBO BIMESTRAL LUZ"),
        ("83101500", "G03", "SERVICIO DE SUMINISTRO DE AGUA POTABLE Y DRENAJE SACMEX CESPT SIAPA"),
        ("83101600", "G03", "SUMINISTRO DE GAS NATURAL NATURGY ENGIE Y GAS LP ESTACIONARIO"),
        ("83101801", "G03", "CONSUMO ELECTRICO TARIFA PDBT GDMTO COMISION FEDERAL DE ELECTRICIDAD"),
        ("83101501", "G03", "DERECHOS DE AGUA ALCANTARILLADO Y SANEAMIENTO MUNICIPAL"),
        ("83101602", "G03", "SERVICIO DISTRIBUCION GAS LICUADO PETROLEO TANQUE ESTACIONARIO"),
        ("83101900", "G03", "SUMINISTRO DE VAPOR CALEFACCION Y SERVICIOS PUBLICOS MUNICIPALES"),
    ],
    "Educación y Capacitación": [
        ("86121500", "D10", "COLEGIATURA MENSUAL PRIMARIA SECUNDARIA PREPARATORIA INSTITUTO"),
        ("86111500", "G03", "CURSO CAPACITACION DIPLOMADO CIENCIA DE DATOS Y ACTUALIZACION FISCAL"),
        ("86132000", "G03", "TALLER CERTIFICACION PROFESIONAL ENTRENAMIENTO CORPORATIVO"),
    ],
    "Alimentos y Bebidas": [
        ("50202306", "G03", "COMPRA AGUA EMBOTELLADA GARRAFONES CAFE Y DESPENSA OFICINA"),
        ("50192100", "G01", "INSUMOS ALIMENTICIOS ABARROTES BEBIDAS Y REFRESCOS"),
        ("50181900", "G01", "PRODUCTOS DE PANADERIA LACTEOS Y ALIMENTOS PROCESADOS"),
    ],
    "Mercancías, Insumos y Equipo": [
        ("41111500", "G01", "COMPRA DE MERCANCIA PARA REVENTA INVENTARIO MAYOREO"),
        ("23153000", "I08", "MAQUINARIA INDUSTRIAL HERRAMIENTAS Y REFACCIONES MECANICAS"),
        ("53102700", "G03", "UNIFORMES DE TRABAJO EQUIPO DE SEGURIDAD INDUSTRIAL BOTAS CHALECO"),
        ("45121500", "G01", "EQUIPO FOTOGRAFICO AUDIO VIDEO Y ACCESORIOS DE PRODUCCION"),
    ],
    "Publicidad y Mercadotecnia": [
        ("82101603", "G03", "PAUTA PUBLICITARIA DIGITAL META ADS GOOGLE ADS CAMPAÑA MARKETING"),
        ("82141500", "G03", "DISEÑO GRAFICO BRANDING IDENTIDAD VISUAL Y REDES SOCIALES"),
        ("82121500", "G03", "IMPRESION DE LONAS TARJETAS DE PRESENTACION VOLANTES PUBLICITARIOS"),
    ],
}


def build_nlp_training_corpus(max_per_class_from_sat: int = 8000, seed: int = 42) -> Tuple[List[str], List[str]]:
    """
    Build labeled NLP training corpus from the real 52,514-entry official SAT
    c_ClaveProdServ catalog + realistic Mexican invoice phrasings (both with
    and without official SAT code prefixes so free-text invoices generalize well).
    """
    rng = random.Random(seed)
    sat_rows = load_clave_prod_serv_catalog()

    buckets: Dict[str, List[Tuple[str, str, str]]] = {}
    for row in sat_rows:
        cid = str(row.get("id", "")).strip()
        desc = str(row.get("descripcion", "")).strip()
        sim = str(row.get("palabrasSimilares", "")).strip()
        label = map_sat_code_to_account(cid)
        if not label or not desc:
            continue
        combined_desc = f"{desc} {sim}".strip()
        buckets.setdefault(label, []).append((cid, combined_desc, "G03"))

    texts: List[str] = []
    labels: List[str] = []

    for label, items in buckets.items():
        rng.shuffle(items)
        chosen = items[:max_per_class_from_sat]
        for cid, desc, uso in chosen:
            # 1) Full official SAT entry (code + official Spanish description + synonyms)
            texts.append(build_classifier_text(clave_prod_serv=cid, concepto=desc, uso_cfdi_cod=uso))
            labels.append(label)
            # 2) Code-blind text view (~35% of rows) so messy 01010101 invoices still classify accurately
            if rng.random() < 0.35:
                texts.append(build_classifier_text(clave_prod_serv="01010101", concepto=desc, uso_cfdi_cod=""))
                labels.append(label)

    # Upsample real-world Mexican commercial invoice phrasing (with & without code)
    vendors_noise = ["", "SA DE CV", "S DE RL DE CV", "SC", "MEXICO", "SERVICIOS", "MX"]
    for label, templates in MEXICAN_INVOICE_PHRASES.items():
        # Boost smaller SAT categories slightly so Macro-F1 stays strong across all 14 accounts
        n_rep = 85 if len(buckets.get(label, [])) < 300 else 55
        for _ in range(n_rep):
            cid, uso, phrase = rng.choice(templates)
            words = phrase.split()
            if len(words) > 4 and rng.random() < 0.35:
                sub = " ".join(rng.sample(words, k=rng.randint(3, len(words))))
            else:
                sub = phrase
            noise = rng.choice(vendors_noise)
            use_code = cid if rng.random() < 0.60 else "01010101"
            tasa = "EXENTO" if uso == "D01" else rng.choice(["IVA_16", "IVA_16", "IVA_8"])
            texts.append(
                build_classifier_text(
                    clave_prod_serv=use_code,
                    concepto=sub,
                    uso_cfdi_cod=uso,
                    emisor_nombre=noise,
                    tasa_iva=tasa,
                )
            )
            labels.append(label)

    return texts, labels


def build_anomaly_training_data(n_normal: int = 12000, n_eval_anomalies: int = 600, seed: int = 42) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """
    Generate realistic Mexican CFDI numerical feature distributions for training
    IsolationForest (normal invoices + normal Mexican payroll 1.2 incl. Aguinaldo/PTU)
    + labeled evaluation set (normal + anomalies).
    Feature order matches `ml_engine.extract_anomaly_features` (9 features):
      [log1p(total_mxn), iva_ratio, ret_ratio, desc_ratio, log1p(days_diff),
       is_cash_risk, is_ppd, is_weekend, log1p(n_conc)]
    """
    rng = np.random.default_rng(seed)

    def sample_normal(n: int) -> np.ndarray:
        n_nom = int(n * 0.25)
        n_fac = n - n_nom
        # 1) Normal commercial & personal-deduction invoices (IVA 16%, 8% frontera, 0%/exento)
        log_tot_f = rng.normal(loc=8.2, scale=1.20, size=n_fac).clip(4.5, 11.9)
        iva_choices = rng.choice([0.0, 0.08, 0.16], size=n_fac, p=[0.28, 0.08, 0.64])
        iva_ratio_f = np.clip(iva_choices + rng.normal(0, 0.004, size=n_fac), 0.0, 0.165)
        ret_ratio_f = rng.choice([0.0, 0.0125, 0.10, 0.2067], size=n_fac, p=[0.84, 0.06, 0.05, 0.05])
        desc_ratio_f = np.where(rng.random(n_fac) < 0.12, rng.uniform(0.01, 0.15, size=n_fac), 0.0)
        days_diff_f = np.where(rng.random(n_fac) < 0.20, rng.integers(0, 5, size=n_fac), 0)
        is_cash_f = (rng.random(n_fac) < 0.003).astype(float)
        is_ppd_f = (rng.random(n_fac) < 0.22).astype(float)
        is_wknd_f = (rng.random(n_fac) < 0.10).astype(float)
        n_conc_f = rng.integers(1, 6, size=n_fac)
        X_fac = np.column_stack([
            log_tot_f, iva_ratio_f, ret_ratio_f, desc_ratio_f, np.log1p(days_diff_f),
            is_cash_f, is_ppd_f, is_wknd_f, np.log1p(n_conc_f),
        ])

        # 2) Normal Mexican Nomina 1.2 receipts (including executive salaries, Aguinaldo, PTU)
        log_tot_n = rng.normal(loc=9.7, scale=0.75, size=n_nom).clip(7.5, 11.7)
        iva_ratio_n = np.zeros(n_nom)
        ret_ratio_n = np.zeros(n_nom)
        desc_ratio_n = rng.uniform(0.08, 0.34, size=n_nom)
        days_diff_n = np.where(rng.random(n_nom) < 0.25, rng.integers(0, 5, size=n_nom), 0)
        is_cash_n = np.zeros(n_nom)
        is_ppd_n = np.zeros(n_nom)
        is_wknd_n = (rng.random(n_nom) < 0.04).astype(float)
        n_conc_n = np.ones(n_nom)
        X_nom = np.column_stack([
            log_tot_n, iva_ratio_n, ret_ratio_n, desc_ratio_n, np.log1p(days_diff_n),
            is_cash_n, is_ppd_n, is_wknd_n, np.log1p(n_conc_n),
        ])
        X = np.vstack([X_fac, X_nom])
        rng.shuffle(X)
        return X

    def sample_anomalies(n: int) -> np.ndarray:
        rows = []
        for i in range(n):
            kind = i % 5
            if kind == 0:
                rows.append([rng.uniform(13.4, 16.0), 0.16, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, math.log1p(1)])
            elif kind == 1:
                rows.append([rng.uniform(9.8, 12.6), 0.16, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, math.log1p(1)])
            elif kind == 2:
                rows.append([rng.uniform(7.5, 11.2), 0.0, 0.0, 0.0, math.log1p(rng.uniform(90, 450)), 0.0, 0.0, 0.0, math.log1p(2)])
            elif kind == 3:
                rows.append([rng.uniform(8.5, 13.0), rng.uniform(0.35, 0.70), rng.uniform(0.25, 0.50), rng.uniform(0.45, 0.85), 0.0, 0.0, 1.0, 1.0, math.log1p(18)])
            else:
                rows.append([rng.uniform(8.2, 11.5), 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, math.log1p(1)])
        return np.array(rows, dtype=float)

    X_train_normal = sample_normal(n_normal)
    X_eval_norm = sample_normal(n_eval_anomalies * 2)
    X_eval_anom = sample_anomalies(n_eval_anomalies)
    X_eval = np.vstack([X_eval_norm, X_eval_anom])
    y_eval = np.concatenate([np.zeros(len(X_eval_norm), dtype=int), np.ones(len(X_eval_anom), dtype=int)])
    return X_train_normal, X_eval, y_eval


# ==============================================================================
# 100% SYNTHETIC SAT CFDI 4.0 MULTI-CLIENT DEMO ZIP GENERATOR (ZERO REAL PII!)
# ==============================================================================
def _xml_invoice(
    *,
    uid: str,
    fecha: str,
    tipo: str,
    emisor_rfc: str,
    emisor_nom: str,
    emisor_reg: str,
    receptor_rfc: str,
    receptor_nom: str,
    receptor_reg: str,
    uso_cfdi: str,
    metodo: str,
    forma: str,
    clave_ps: str,
    concepto: str,
    subtotal: float,
    descuento: float = 0.0,
    iva_rate: float = 0.16,
    isr_ret_rate: float = 0.0,
    iva_ret_rate: float = 0.0,
) -> str:
    base = round(subtotal - descuento, 2)
    iva = round(base * iva_rate, 2)
    isr_r = round(base * isr_ret_rate, 2)
    iva_r = round(base * iva_ret_rate, 2)
    tot_ret = round(isr_r + iva_r, 2)
    total = round(base + iva - tot_ret, 2)

    imp_block = ""
    if iva > 0 or tot_ret > 0:
        attrs = []
        if iva > 0:
            attrs.append(f'TotalImpuestosTrasladados="{iva:.2f}"')
        if tot_ret > 0:
            attrs.append(f'TotalImpuestosRetenidos="{tot_ret:.2f}"')
        ret_xml = ""
        if tot_ret > 0:
            r_items = []
            if isr_r > 0:
                r_items.append(f'<cfdi:Retencion Impuesto="001" Importe="{isr_r:.2f}"/>')
            if iva_r > 0:
                r_items.append(f'<cfdi:Retencion Impuesto="002" Importe="{iva_r:.2f}"/>')
            ret_xml = f"<cfdi:Retenciones>{''.join(r_items)}</cfdi:Retenciones>"
        tras_xml = ""
        if iva > 0:
            tras_xml = (
                f'<cfdi:Traslados><cfdi:Traslado Base="{base:.2f}" Impuesto="002" '
                f'TipoFactor="Tasa" TasaOCuota="{iva_rate:.6f}" Importe="{iva:.2f}"/></cfdi:Traslados>'
            )
        imp_block = f'<cfdi:Impuestos {" ".join(attrs)}>{ret_xml}{tras_xml}</cfdi:Impuestos>'

    desc_attr = f' Descuento="{descuento:.2f}"' if descuento > 0 else ""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital"
  Version="4.0" Fecha="{fecha}T11:30:00" FormaPago="{forma}" MetodoPago="{metodo}"
  SubTotal="{subtotal:.2f}"{desc_attr} Moneda="MXN" Total="{total:.2f}"
  TipoDeComprobante="{tipo}" Exportacion="01" LugarExpedicion="06600">
  <cfdi:Emisor Rfc="{emisor_rfc}" Nombre="{emisor_nom}" RegimenFiscal="{emisor_reg}"/>
  <cfdi:Receptor Rfc="{receptor_rfc}" Nombre="{receptor_nom}" DomicilioFiscalReceptor="06600" RegimenFiscalReceptor="{receptor_reg}" UsoCFDI="{uso_cfdi}"/>
  <cfdi:Conceptos>
    <cfdi:Concepto ClaveProdServ="{clave_ps}" Cantidad="1" ClaveUnidad="E48" Descripcion="{concepto}" ValorUnitario="{subtotal:.2f}" Importe="{subtotal:.2f}"{desc_attr} ObjetoImp="02"/>
  </cfdi:Conceptos>
  {imp_block}
  <cfdi:Complemento>
    <tfd:TimbreFiscalDigital Version="1.1" UUID="{uid}" FechaTimbrado="{fecha}T11:30:05" RfcProvCertif="SAT970701NN3"/>
  </cfdi:Complemento>
</cfdi:Comprobante>"""


def _xml_nomina(
    *,
    uid: str,
    fecha_emision: str,
    fecha_pago: str,
    fecha_ini: str,
    fecha_fin: str,
    dias: int,
    emisor_rfc: str,
    emisor_nom: str,
    receptor_rfc: str,
    receptor_nom: str,
    gravado: float,
    exento: float,
    isr: float,
    imss: float,
    regimen_nom: str = "02",
) -> str:
    subtotal = round(gravado + exento, 2)
    ded = round(isr + imss, 2)
    total = round(subtotal - ded, 2)
    imss_node = f'<nomina12:Deduccion TipoDeduccion="001" Clave="D01" Concepto="Seguridad Social IMSS" Importe="{imss:.2f}"/>' if imss > 0 else ""
    exento_node = f'<nomina12:Percepcion TipoPercepcion="002" Clave="P02" Concepto="Aguinaldo / Prestación Exenta" ImporteGravado="0.00" ImporteExento="{exento:.2f}"/>' if exento > 0 else ""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" xmlns:nomina12="http://www.sat.gob.mx/nomina12" xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital"
  Version="4.0" Fecha="{fecha_emision}T09:15:00" SubTotal="{subtotal:.2f}" Descuento="{ded:.2f}"
  Moneda="MXN" Total="{total:.2f}" TipoDeComprobante="N" MetodoPago="PUE" Exportacion="01" LugarExpedicion="06600">
  <cfdi:Emisor Rfc="{emisor_rfc}" Nombre="{emisor_nom}" RegimenFiscal="601"/>
  <cfdi:Receptor Rfc="{receptor_rfc}" Nombre="{receptor_nom}" DomicilioFiscalReceptor="06600" RegimenFiscalReceptor="605" UsoCFDI="CN01"/>
  <cfdi:Conceptos>
    <cfdi:Concepto ClaveProdServ="84111505" Cantidad="1" ClaveUnidad="ACT" Descripcion="Pago de nómina" ValorUnitario="{subtotal:.2f}" Importe="{subtotal:.2f}" Descuento="{ded:.2f}" ObjetoImp="01"/>
  </cfdi:Conceptos>
  <cfdi:Complemento>
    <nomina12:Nomina Version="1.2" TipoNomina="O" FechaPago="{fecha_pago}" FechaInicialPago="{fecha_ini}" FechaFinalPago="{fecha_fin}" NumDiasPagados="{dias}" TotalPercepciones="{subtotal:.2f}" TotalDeducciones="{ded:.2f}">
      <nomina12:Emisor RegistroPatronal="Y6012345109"/>
      <nomina12:Receptor Curp="ROCA850412HDFRRS01" TipoContrato="01" TipoRegimen="{regimen_nom}" NumEmpleado="0042" PeriodicidadPago="04" ClaveEntFed="CMX"/>
      <nomina12:Percepciones TotalSueldos="{subtotal:.2f}" TotalGravado="{gravado:.2f}" TotalExento="{exento:.2f}">
        <nomina12:Percepcion TipoPercepcion="001" Clave="P01" Concepto="Sueldos, Salarios Rayas y Jornales" ImporteGravado="{gravado:.2f}" ImporteExento="0.00"/>
        {exento_node}
      </nomina12:Percepciones>
      <nomina12:Deducciones TotalOtrasDeducciones="{imss:.2f}" TotalImpuestosRetenidos="{isr:.2f}">
        <nomina12:Deduccion TipoDeduccion="002" Clave="D02" Concepto="ISR Retenido" Importe="{isr:.2f}"/>
        {imss_node}
      </nomina12:Deducciones>
    </nomina12:Nomina>
    <tfd:TimbreFiscalDigital Version="1.1" UUID="{uid}" FechaTimbrado="{fecha_emision}T09:15:05" RfcProvCertif="SAT970701NN3"/>
  </cfdi:Complemento>
</cfdi:Comprobante>"""


def _xml_rep(
    *,
    uid: str,
    fecha_emision: str,
    fecha_pago: str,
    emisor_rfc: str,
    emisor_nom: str,
    receptor_rfc: str,
    receptor_nom: str,
    id_doc_relacionado: str,
    monto_pagado: float,
    forma_pago_p: str = "03",
) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<cfdi:Comprobante xmlns:cfdi="http://www.sat.gob.mx/cfd/4" xmlns:pago20="http://www.sat.gob.mx/Pagos20" xmlns:tfd="http://www.sat.gob.mx/TimbreFiscalDigital"
  Version="4.0" Fecha="{fecha_emision}T14:00:00" SubTotal="0" Total="0" Moneda="XXX" TipoDeComprobante="P" Exportacion="01" LugarExpedicion="06600">
  <cfdi:Emisor Rfc="{emisor_rfc}" Nombre="{emisor_nom}" RegimenFiscal="601"/>
  <cfdi:Receptor Rfc="{receptor_rfc}" Nombre="{receptor_nom}" DomicilioFiscalReceptor="06600" RegimenFiscalReceptor="601" UsoCFDI="CP01"/>
  <cfdi:Conceptos>
    <cfdi:Concepto ClaveProdServ="84111506" Cantidad="1" ClaveUnidad="ACT" Descripcion="Pago" ValorUnitario="0" Importe="0" ObjetoImp="01"/>
  </cfdi:Conceptos>
  <cfdi:Complemento>
    <pago20:Pagos Version="2.0">
      <pago20:Totales MontoTotalPagos="{monto_pagado:.2f}"/>
      <pago20:Pago FechaPago="{fecha_pago}T12:00:00" FormaDePagoP="{forma_pago_p}" MonedaP="MXN" TipoCambioP="1" Monto="{monto_pagado:.2f}">
        <pago20:DoctoRelacionado IdDocumento="{id_doc_relacionado}" MonedaDR="MXN" EquivalenciaDR="1" NumParcialidad="1" ImpSaldoAnt="{monto_pagado:.2f}" ImpPagado="{monto_pagado:.2f}" ImpSaldoInsoluto="0.00" ObjetoImpDR="02"/>
      </pago20:Pago>
    </pago20:Pagos>
    <tfd:TimbreFiscalDigital Version="1.1" UUID="{uid}" FechaTimbrado="{fecha_emision}T14:00:05" RfcProvCertif="SAT970701NN3"/>
  </cfdi:Complemento>
</cfdi:Comprobante>"""


def generate_demo_multi_client_zip(output_path: Path) -> Dict[str, int]:
    """Create a realistic 100% synthetic 3-taxpayer SAT CFDI 4.0 Descarga Masiva ZIP."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    xml_files: List[Tuple[str, str]] = []

    def mk_uuid(seed_idx: int) -> str:
        return str(uuidlib.UUID(int=0x10000000000000000000000000000000 + seed_idx * 987654321)).upper()

    uid_counter = 1

    def next_uid() -> str:
        nonlocal uid_counter
        u = mk_uuid(uid_counter)
        uid_counter += 1
        return u

    # -------------------------------------------------------------------------
    # CLIENT 1: Persona Física (Asalariado + Deducciones Personales)
    # -------------------------------------------------------------------------
    c1_rfc, c1_nom = "ROCA850412H89", "CARLOS ROBERTO RODRIGUEZ CASTRO"
    emp_rfc, emp_nom = "GIC140210MN5", "GRUPO INDUSTRIAL DEL CENTRO S.A. DE C.V."

    # 5 payroll receipts (1 intentionally cross-year: FechaPago 2024-12-30, timbrado 2025-01-03!)
    nom_specs = [
        ("2025-01-03", "2024-12-30", "2024-12-16", "2024-12-31", 15, 18500.00, 3200.00, 3120.45, 512.30),
        ("2025-01-15", "2025-01-15", "2025-01-01", "2025-01-15", 15, 18500.00, 0.00, 3120.45, 512.30),
        ("2025-01-31", "2025-01-31", "2025-01-16", "2025-01-31", 15, 18500.00, 0.00, 3120.45, 512.30),
        ("2025-02-14", "2025-02-14", "2025-02-01", "2025-02-15", 15, 18500.00, 0.00, 3120.45, 512.30),
        ("2025-02-28", "2025-02-28", "2025-02-16", "2025-02-28", 15, 18500.00, 0.00, 3120.45, 512.30),
    ]
    for fe, fp, fi, ff, dias, grav, exen, isr, imss in nom_specs:
        u = next_uid()
        xml_files.append((f"Cliente1_PF/{u}.xml", _xml_nomina(
            uid=u, fecha_emision=fe, fecha_pago=fp, fecha_ini=fi, fecha_fin=ff, dias=dias,
            emisor_rfc=emp_rfc, emisor_nom=emp_nom, receptor_rfc=c1_rfc, receptor_nom=c1_nom,
            gravado=grav, exento=exen, isr=isr, imss=imss,
        )))

    c1_facturas = [
        ("2025-01-20", "MORM790510KL2", "DRA. MONICA RIOS MENDEZ", "612", "D01", "PUE", "28", "85121600", "HONORARIOS MEDICOS CONSULTA CARDIOLOGIA Y ELECTROCARDIOGRAMA", 2800.00, 0.0),
        ("2025-02-05", "SEGM900101AB1", "SEGUROS MONTERREY DEMO S.A.", "601", "D07", "PUE", "04", "84131602", "PRIMA ANUAL SEGURO DE GASTOS MEDICOS MAYORES", 18900.00, 0.16),
        ("2025-02-12", "COL050308RT9", "COLEGIO AMERICANO DEMO A.C.", "603", "D10", "PUE", "03", "86121500", "COLEGIATURA FEBRERO 2025 NIVEL PRIMARIA", 6400.00, 0.0),
        # Deliberate LISR Art. 27 alert: cash payment > $2,000 MXN!
        ("2025-02-19", "ESCA110922PL8", "ESTACION SERVICIO REFORMA S.A. DE C.V.", "601", "G03", "PUE", "01", "15101515", "GASOLINA PREMIUM 91 OCTANOS CARGA FLOTILLA", 2650.00, 0.16),
    ]
    for fe, erfc, enom, ereg, uso, met, fp, cps, conc, sub, iva in c1_facturas:
        u = next_uid()
        xml_files.append((f"Cliente1_PF/{u}.xml", _xml_invoice(
            uid=u, fecha=fe, tipo="I", emisor_rfc=erfc, emisor_nom=enom, emisor_reg=ereg,
            receptor_rfc=c1_rfc, receptor_nom=c1_nom, receptor_reg="605", uso_cfdi=uso,
            metodo=met, forma=fp, clave_ps=cps, concepto=conc, subtotal=sub, iva_rate=iva,
        )))

    # -------------------------------------------------------------------------
    # CLIENT 2: Persona Moral (SaaS / Consultoría — Emitidos + Recibidos + REP!)
    # -------------------------------------------------------------------------
    c2_rfc, c2_nom = "TSI180615KQ4", "TECNOLOGIA Y SOLUCIONES INTEGRALES S.A. DE C.V."

    # Emitidas (Ingresos)
    uid_ppd_paid = next_uid()
    xml_files.append((f"Cliente2_PM/Emitidos/{uid_ppd_paid}.xml", _xml_invoice(
        uid=uid_ppd_paid, fecha="2025-01-10", tipo="I", emisor_rfc=c2_rfc, emisor_nom=c2_nom, emisor_reg="601",
        receptor_rfc="GIC140210MN5", receptor_nom="GRUPO INDUSTRIAL DEL CENTRO S.A. DE C.V.", receptor_reg="601",
        uso_cfdi="G03", metodo="PPD", forma="99", clave_ps="81111508",
        concepto="DESARROLLO DE PLATAFORMA ANALITICA EN LA NUBE FASE 1", subtotal=85000.00, iva_rate=0.16,
    )))
    # Matching REP 2.0 paying uid_ppd_paid!
    u_rep = next_uid()
    xml_files.append((f"Cliente2_PM/Emitidos/{u_rep}.xml", _xml_rep(
        uid=u_rep, fecha_emision="2025-01-28", fecha_pago="2025-01-25",
        emisor_rfc=c2_rfc, emisor_nom=c2_nom, receptor_rfc="GIC140210MN5", receptor_nom="GRUPO INDUSTRIAL DEL CENTRO S.A. DE C.V.",
        id_doc_relacionado=uid_ppd_paid, monto_pagado=98600.00, forma_pago_p="03",
    )))
    # Second PPD invoice WITHOUT REP yet (triggers PPD sin REP alert!)
    u_ppd_unpaid = next_uid()
    xml_files.append((f"Cliente2_PM/Emitidos/{u_ppd_unpaid}.xml", _xml_invoice(
        uid=u_ppd_unpaid, fecha="2025-02-18", tipo="I", emisor_rfc=c2_rfc, emisor_nom=c2_nom, emisor_reg="601",
        receptor_rfc="COM120804DF3", receptor_nom="COMERCIALIZADORA DEL PACIFICO S.A. DE C.V.", receptor_reg="601",
        uso_cfdi="G03", metodo="PPD", forma="99", clave_ps="80101500",
        concepto="CONSULTORIA DE CIENCIA DE DATOS Y TABLEROS EJECUTIVOS", subtotal=62000.00, iva_rate=0.16,
    )))
    # Standard PUE sales invoice + 1 Credit Note (Egreso)
    for fe, rrfc, rnom, cps, conc, sub, tipo in [
        ("2025-01-22", "FAR090315GH6", "FARMACEUTICA NACIONAL DEMO S.A. DE C.V.", "81112501", "LICENCIAMIENTO MENSUAL SOFTWARE BI ENERO 2025", 45000.00, "I"),
        ("2025-02-22", "FAR090315GH6", "FARMACEUTICA NACIONAL DEMO S.A. DE C.V.", "81112501", "LICENCIAMIENTO MENSUAL SOFTWARE BI FEBRERO 2025", 45000.00, "I"),
        ("2025-02-24", "FAR090315GH6", "FARMACEUTICA NACIONAL DEMO S.A. DE C.V.", "84111506", "DESCUENTO POR PRONTO PAGO NOTA DE CREDITO", 4500.00, "E"),
    ]:
        u = next_uid()
        xml_files.append((f"Cliente2_PM/Emitidos/{u}.xml", _xml_invoice(
            uid=u, fecha=fe, tipo=tipo, emisor_rfc=c2_rfc, emisor_nom=c2_nom, emisor_reg="601",
            receptor_rfc=rrfc, receptor_nom=rnom, receptor_reg="601",
            uso_cfdi="G02" if tipo == "E" else "G03", metodo="PUE", forma="03",
            clave_ps=cps, concepto=conc, subtotal=sub, iva_rate=0.16,
        )))

    # Recibidos (Gastos) for Client 2 — includes 1 potential duplicate + 1 messy 01010101 code to test NLP!
    c2_gastos = [
        ("2025-01-05", "INM070601QW2", "INMOBILIARIA POLANCO DEMO S.A. DE C.V.", "601", "G03", "PUE", "03", "80131502", "RENTA OFICINA CORPORATIVA PISO 4 ENERO 2025", 32000.00, 0.16, 0.0, 0.0),
        ("2025-01-12", "NUB200101MX9", "SERVICIOS CLOUD MEXICO S. DE R.L.", "601", "G03", "PUE", "04", "01010101", "HOSTING SERVIDORES AWS INSTANCIAS EC2 Y BASE DE DATOS CLOUD", 14800.00, 0.16, 0.0, 0.0),
        ("2025-01-19", "CFE370814QI0", "COMISION FEDERAL DE ELECTRICIDAD", "601", "G03", "PUE", "03", "83101800", "SUMINISTRO DE ENERGIA ELECTRICA OFICINA BIMESTRE 1", 4350.00, 0.16, 0.0, 0.0),
        ("2025-02-03", "DES150412VC7", "DESPACHO CONTABLE LARIOS Y ASOCIADOS S.C.", "601", "G03", "PUE", "03", "84111500", "HONORARIOS CONTABLES Y AUDITORIA FISCAL FEBRERO 2025", 12500.00, 0.16, 0.0, 0.0),
        # Deliberate potential duplicate (same vendor, same exact amount, 1 day apart, different UUID!)
        ("2025-02-10", "PAQ980711ZX4", "PAQUETERIA EXPRES DEMO S.A. DE C.V.", "601", "G03", "PUE", "03", "78102200", "ENVIO PAQUETERIA NACIONAL EQUIPOS A MONTERREY", 1850.00, 0.16, 0.0, 0.0),
        ("2025-02-11", "PAQ980711ZX4", "PAQUETERIA EXPRES DEMO S.A. DE C.V.", "601", "G03", "PUE", "03", "78102200", "ENVIO PAQUETERIA NACIONAL EQUIPOS A MONTERREY", 1850.00, 0.16, 0.0, 0.0),
    ]
    for fe, erfc, enom, ereg, uso, met, fp, cps, conc, sub, iva, isrr, ivar in c2_gastos:
        u = next_uid()
        xml_files.append((f"Cliente2_PM/Recibidos/{u}.xml", _xml_invoice(
            uid=u, fecha=fe, tipo="I", emisor_rfc=erfc, emisor_nom=enom, emisor_reg=ereg,
            receptor_rfc=c2_rfc, receptor_nom=c2_nom, receptor_reg="601", uso_cfdi=uso,
            metodo=met, forma=fp, clave_ps=cps, concepto=conc, subtotal=sub,
            iva_rate=iva, isr_ret_rate=isrr, iva_ret_rate=ivar,
        )))

    # -------------------------------------------------------------------------
    # CLIENT 3: Persona Física RESICO (626) — Includes 1 cross-client invoice TO Client 2!
    # -------------------------------------------------------------------------
    c3_rfc, c3_nom = "MEGL9109204A7", "LAURA ELENA MENDOZA GUZMAN"

    # Cross-client invoice: Laura (RESICO 626) invoices Client 2 (PM 601) with 1.25% ISR retention!
    u_cross = next_uid()
    xml_files.append((f"Cliente3_PF_RESICO/{u_cross}.xml", _xml_invoice(
        uid=u_cross, fecha="2025-02-08", tipo="I", emisor_rfc=c3_rfc, emisor_nom=c3_nom, emisor_reg="626",
        receptor_rfc=c2_rfc, receptor_nom=c2_nom, receptor_reg="601", uso_cfdi="G03",
        metodo="PUE", forma="03", clave_ps="82141500",
        concepto="DISEÑO DE IDENTIDAD VISUAL Y CAMPAÑA MARKETING DIGITAL", subtotal=18000.00,
        iva_rate=0.16, isr_ret_rate=0.0125,
    )))
    for fe, rrfc, rnom, conc, sub in [
        ("2025-01-16", "EST190220PL1", "ESTUDIO CREATIVO NORTE S.A. DE C.V.", "GESTION DE REDES SOCIALES Y PAUTA DIGITAL ENERO", 14500.00),
        ("2025-02-16", "EST190220PL1", "ESTUDIO CREATIVO NORTE S.A. DE C.V.", "GESTION DE REDES SOCIALES Y PAUTA DIGITAL FEBRERO", 14500.00),
    ]:
        u = next_uid()
        xml_files.append((f"Cliente3_PF_RESICO/{u}.xml", _xml_invoice(
            uid=u, fecha=fe, tipo="I", emisor_rfc=c3_rfc, emisor_nom=c3_nom, emisor_reg="626",
            receptor_rfc=rrfc, receptor_nom=rnom, receptor_reg="601", uso_cfdi="G03",
            metodo="PUE", forma="03", clave_ps="82101603", concepto=conc, subtotal=sub,
            iva_rate=0.16, isr_ret_rate=0.0125,
        )))

    c3_gastos = [
        ("2025-01-08", "TEC160504AA2", "TIENDA TECNOLOGIA MEXICO S.A. DE C.V.", "601", "I04", "04", "43211503", "LAPTOP MACBOOK AIR M3 16GB EQUIPO DE COMPUTO", 24999.00),
        ("2025-01-24", "PAP040911BB8", "PAPELERIA CORPORATIVA DEMO S.A.", "601", "G03", "28", "44121600", "SUMINISTROS PAPELERIA HOJAS BOND Y CARPETAS", 1120.00),
        ("2025-02-14", "HOT081203CC9", "HOTEL EJECUTIVO GUADALAJARA S.A.", "601", "G03", "04", "90111501", "HOSPEDAJE 2 NOCHES VIAJE CLIENTE GUADALAJARA", 4800.00),
    ]
    for fe, erfc, enom, ereg, uso, fp, cps, conc, sub in c3_gastos:
        u = next_uid()
        xml_files.append((f"Cliente3_PF_RESICO/{u}.xml", _xml_invoice(
            uid=u, fecha=fe, tipo="I", emisor_rfc=erfc, emisor_nom=enom, emisor_reg=ereg,
            receptor_rfc=c3_rfc, receptor_nom=c3_nom, receptor_reg="626", uso_cfdi=uso,
            metodo="PUE", forma=fp, clave_ps=cps, concepto=conc, subtotal=sub, iva_rate=0.16,
        )))

    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for rel_name, xml_str in xml_files:
            zf.writestr(rel_name, xml_str.encode("utf-8"))

    return {"total_xmls": len(xml_files), "taxpayers": 3}
