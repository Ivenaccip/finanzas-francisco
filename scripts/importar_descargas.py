"""Mueve los JSON descargados de TIKR desde Descargas a 03_datos_tikr/<TICKER>/.

Acepta archivos por empresa (TIKR_AAPL.json) y lotes (TIKR_lote_*.json), que reparte por empresa.
Uso:  python importar_descargas.py
"""
import json
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
DESTINO = BASE / "03_datos_tikr"
LOTES = DESTINO / "_lotes"


def guardar(empresa):
    t = empresa["ticker"].upper()
    carpeta = DESTINO / t
    carpeta.mkdir(parents=True, exist_ok=True)
    (carpeta / f"TIKR_{t}.json").write_text(json.dumps(empresa, ensure_ascii=False), encoding="utf-8")
    return t


def main():
    archivos = sorted((Path.home() / "Downloads").glob("TIKR_*.json"), key=lambda p: p.stat().st_mtime)
    if not archivos:
        print("No hay archivos TIKR_*.json en Descargas.")
        return
    LOTES.mkdir(parents=True, exist_ok=True)
    for f in archivos:
        data = json.loads(f.read_text(encoding="utf-8"))
        if "companies" in data:
            tickers = [guardar(c) for c in data["companies"]]
            print(f"{f.name}: {len(tickers)} empresas -> {', '.join(tickers)}")
            for linea in data.get("log", []):
                print("   ", linea)
            f.replace(LOTES / f.name)
        else:
            print(f"{f.name}: {guardar(data)}")
            f.unlink()


if __name__ == "__main__":
    main()
