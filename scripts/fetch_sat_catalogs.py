#!/usr/bin/env python3
"""Download official SAT Anexo 20 and Nómina 1.2 catalogs for ML training and validation."""

from __future__ import annotations

import json
import re
import urllib.request
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parent.parent / "data" / "official_sat"
OUT_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "automatizador-cfdi-excel/2.0"}


def fetch_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read()


def main() -> None:
    cfdi_base = "https://raw.githubusercontent.com/bambucode/catalogos_sat_JSON/master"
    for fname in [
        "c_ClaveProdServ.json",
        "c_UsoCFDI.json",
        "c_FormaPago.json",
        "c_RegimenFiscal.json",
        "c_TipoRelacion.json",
        "c_Impuesto.json",
        "c_TipoDeComprobante.json",
    ]:
        raw = fetch_bytes(f"{cfdi_base}/{fname}")
        (OUT_DIR / fname).write_bytes(raw)
        print(f"Downloaded {fname}: {len(raw):,} bytes")

    nomina_base = "https://raw.githubusercontent.com/phpcfdi/resources-sat-catalogs/main/database/data"
    for sql_name in [
        "nomina_tipos_percepciones.sql",
        "nomina_tipos_deducciones.sql",
        "nomina_tipos_otros_pagos.sql",
        "nomina_tipos_regimenes.sql",
    ]:
        sql_txt = fetch_bytes(f"{nomina_base}/{sql_name}").decode("utf-8")
        rows = [
            {"id": m.group(1), "descripcion": m.group(2)}
            for m in re.finditer(r"VALUES\s*\('([^']+)','([^']+)'", sql_txt)
        ]
        out_name = sql_name.replace(".sql", ".json")
        (OUT_DIR / out_name).write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"Converted {out_name}: {len(rows)} entries")


if __name__ == "__main__":
    main()
