#!/usr/bin/env python3
"""Download official SAT Anexo 20 JSON catalogs (derived from SAT catCFDI.xls) for ML retraining."""

from pathlib import Path
import urllib.request

OUT_DIR = Path(__file__).resolve().parent.parent / "data" / "official_sat"
OUT_DIR.mkdir(parents=True, exist_ok=True)
BASE_URL = "https://raw.githubusercontent.com/bambucode/catalogos_sat_JSON/master"

for fname in ["c_ClaveProdServ.json", "c_UsoCFDI.json", "c_FormaPago.json", "c_RegimenFiscal.json"]:
    url = f"{BASE_URL}/{fname}"
    req = urllib.request.Request(url, headers={"User-Agent": "sat-cfdi-ai-workbench/1.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = resp.read()
    (OUT_DIR / fname).write_bytes(raw)
    print(f"Downloaded {fname}: {len(raw):,} bytes")
