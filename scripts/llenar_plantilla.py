"""Llena una copia de la plantilla IDC por empresa con los datos extraídos de TIKR.

Uso:  python llenar_plantilla.py AAPL MSFT ...      (o "todos" para cada carpeta de 03_datos_tikr)

Lee 03_datos_tikr/<TICKER>/TIKR_<TICKER>.json y escribe las hojas 7.TIKR_IS, 8.TIKR_BS y 9.TIKR_CF desde A1
con el mismo formato que el copiar/pegar manual desde TIKR en inglés.

Solo se escriben los años fiscales desbloqueados por el plan de TIKR. Van alineados a la derecha
(el último año cerrado en la columna K) y las columnas anteriores quedan vacías, sin fecha: así la plantilla
entra en su modo de "pocos años fiscales" y sus medias y medianas usan solo los años con datos.
El LTM va en la columna L, fuera del rango B:K que leen las fórmulas.

Usa Excel (COM) para conservar gráficos y formatos, recalcula y guarda en 04_excels/<TICKER>_Valoracion_IDC.xlsx.
"""
import csv
import datetime as dt
import fnmatch
import glob
import json
import re
import shutil
import sys
import time
from pathlib import Path

import openpyxl
import win32com.client
from win32com.client import gencache

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
TEMPLATE = glob.glob(str(Path.home() / "Downloads" / "M*dulo 7_ Plantilla Valoraci*TIKR.xlsx"))[0]
HEADERS = {"IS": "Income Statement | TIKR.com", "BS": "Balance Sheet | TIKR.com", "CF": "Cash Flow | TIKR.com"}
SHEETS = {"IS": "7.TIKR_IS", "BS": "8.TIKR_BS", "CF": "9.TIKR_CF"}
SLOTS = 10  # columnas B:K


def build_tables(data):
    """Devuelve las tablas por hoja y la lista de periodos usados."""
    periods = data["periods"]
    fy_ok = [i for i, p in enumerate(periods) if not p["ltm"] and not p["unauth"]][-SLOTS:]
    ltm_ok = [i for i, p in enumerate(periods) if p["ltm"] and not p["unauth"]]
    # columnas B..K: huecos vacíos a la izquierda y años desbloqueados a la derecha; luego LTM en L
    cols = [None] * (SLOTS - len(fy_ok)) + fy_ok + ltm_ok[-1:]

    def header(i):
        if i is None:
            return None
        p = periods[i]
        if p["ltm"]:
            return "LTM"
        # número de serie de Excel (evita que COM desplace la fecha por la zona horaria)
        return (dt.date.fromisoformat(p["end"]) - dt.date(1899, 12, 30)).days

    def values(row):
        return [None if i is None or row[1 + i] in ("", "PRO") else row[1 + i] for i in cols]

    tables = {}
    for key in ("IS", "BS", "CF"):
        rows = [[HEADERS[key], *[header(i) for i in cols]]]
        rows += [[r[0], *values(r)] for r in data[key]]
        if key == "IS":  # TIKR muestra "Price Factors" al final del Income Statement
            rows.append(["Price Factors:"] + [None] * len(cols))
            rows += [[r[0], *values(r)] for r in data["PRICE"]]
        tables[key] = rows
    usados = [periods[i]["end"] + (" (LTM)" if periods[i]["ltm"] else "") for i in cols if i is not None]
    return tables, usados


def template_lookups():
    """{hoja_tikr: etiquetas que busca la plantilla}."""
    wb = openpyxl.load_workbook(TEMPLATE, data_only=False)
    found = {s: set() for s in SHEETS.values()}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and "TIKR_" in v):
                    continue
                for m in re.finditer(r"VLOOKUP\(\s*(\"[^\"]+\"|\$?A\$?(\d+))\s*,\s*'(\d+\.TIKR_\w+)'", v):
                    label = m.group(1).strip('"') if m.group(1).startswith('"') else ws.cell(int(m.group(2)), 1).value
                    if label and m.group(3) in found:
                        found[m.group(3)].add(label)
                for m in re.finditer(r"SUMIF\(\s*'(\d+\.TIKR_\w+)'!\$A:\$A\s*,\s*\"([^\"]+)\"", v):
                    if m.group(1) in found:
                        found[m.group(1)].add(m.group(2))
    return found


def missing_labels(tables, lookups):
    missing = []
    for key, sheet in SHEETS.items():
        names = [str(r[0]).lower() for r in tables[key]]
        for label in sorted(lookups[sheet]):
            if not any(fnmatch.fnmatchcase(n, label.lower()) for n in names):
                missing.append(label.rstrip("*"))
    return missing


def write_with_retry(ws, rows, sheet):
    ncol = max(len(r) for r in rows)
    rows = [list(r) + [None] * (ncol - len(r)) for r in rows]
    for intento in range(6):  # Excel a veces rechaza llamadas mientras recalcula
        try:
            ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), ncol)).Value = rows
            ws.Range(ws.Cells(1, 2), ws.Cells(1, ncol)).NumberFormat = "m/d/yyyy"
            if ws.Range("A1").Value != rows[0][0]:
                raise RuntimeError("la escritura no quedó aplicada")
            return
        except Exception as e:
            if intento == 5:
                raise RuntimeError(f"No se pudo escribir {sheet}: {e}")
            time.sleep(2)


def fill(xl, ticker, lookups):
    data = json.loads((BASE / "03_datos_tikr" / ticker / f"TIKR_{ticker}.json").read_text(encoding="utf-8"))
    tables, usados = build_tables(data)
    out = BASE / "04_excels" / f"{ticker}_Valoracion_IDC.xlsx"
    shutil.copy(TEMPLATE, out)
    wb = xl.Workbooks.Open(str(out))
    try:
        for key, sheet in SHEETS.items():
            ws = wb.Worksheets(sheet)
            ws.Cells.ClearContents()
            write_with_retry(ws, tables[key], sheet)
        xl.CalculateFull()
        isw = wb.Worksheets("1.IS")
        txt = lambda ws, r, c: str(ws.Cells(r, c).Text).strip()
        fila = lambda r: [txt(isw, r, c) for c in (9, 10, 11)]  # I, J, K
        res = {
            "ticker": ticker,
            "empresa": (data.get("meta") or {}).get("name", ""),
            "divisa": data.get("currency"),
            "periodos": " | ".join(usados),
            "anios": " | ".join(fila(2)),
            "ventas": " | ".join(fila(3)),
            "ebit": " | ".join(fila(9)),
            "beneficio_neto": " | ".join(fila(20)),
            "aviso_ltm": txt(wb.Worksheets("TIKR_Calculos"), 87, 2),
            "etiquetas_sin_dato": ", ".join(missing_labels(tables, lookups)),
            "archivo": out.name,
        }
        wb.Save()
    finally:
        wb.Close(SaveChanges=False)
    return res


def main(tickers):
    lookups = template_lookups()
    xl = gencache.EnsureDispatch(win32com.client.DispatchEx("Excel.Application"))  # instancia propia de Excel
    xl.Visible = False
    xl.DisplayAlerts = False
    resultados = []
    try:
        for t in tickers:
            inicio = time.time()
            try:
                r = fill(xl, t, lookups)
                resultados.append(r)
                print(f"{t:5s} ok ({time.time() - inicio:4.1f}s)  años {r['anios']}  ventas {r['ventas']}  "
                      f"BN {r['beneficio_neto']}")
            except Exception as e:
                resultados.append({"ticker": t, "error": str(e)})
                print(f"{t:5s} ERROR {e}")
    finally:
        xl.Quit()
    resumen = BASE / "04_excels" / "_resumen_llenado.csv"
    campos = ["ticker", "empresa", "divisa", "periodos", "anios", "ventas", "ebit", "beneficio_neto",
              "aviso_ltm", "etiquetas_sin_dato", "archivo", "error"]
    with open(resumen, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, extrasaction="ignore")
        w.writeheader()
        w.writerows(resultados)
    print(f"\nResumen: {resumen}")


if __name__ == "__main__":
    args = [a.upper() for a in sys.argv[1:]]
    if args == ["TODOS"]:
        args = sorted(p.name for p in (BASE / "03_datos_tikr").iterdir() if p.is_dir() and not p.name.startswith("_"))
    main(args)
