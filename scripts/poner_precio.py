"""Escribe el precio actual en 4.Valoracion!B21 de cada plantilla, recalcula y guarda.

Uso:  python poner_precio.py            (usa 03_datos_tikr/_precios_actuales.json)

El JSON de precios se genera desde la pestaña de TIKR (lastquote_v3) y se contrasta con Yahoo antes de usarlo.
"""
import json
import sys
import time
from pathlib import Path

import win32com.client
from win32com.client import gencache

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent


def main():
    info = json.loads((BASE / "03_datos_tikr" / "_precios_actuales.json").read_text(encoding="utf-8"))
    precios = info["precios"]
    xl = gencache.EnsureDispatch(win32com.client.DispatchEx("Excel.Application"))  # instancia propia de Excel
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        for t, precio in precios.items():
            ruta = BASE / "04_excels" / f"{t}_Valoracion_IDC.xlsx"
            if not ruta.exists():
                print(f"{t:5s} sin plantilla, se omite")
                continue
            wb = xl.Workbooks.Open(str(ruta))
            try:
                ws = wb.Worksheets("4.Valoracion")
                for intento in range(6):
                    try:
                        ws.Range("B21").Value = precio
                        break
                    except Exception:
                        if intento == 5:
                            raise
                        time.sleep(2)
                xl.CalculateFull()
                print(f"{t:5s} B21 = {ws.Range('B21').Value}  ({info['fecha']})")
                wb.Save()
            finally:
                wb.Close(SaveChanges=False)
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()
