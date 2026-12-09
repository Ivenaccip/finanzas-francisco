"""Fase 1: ranking del S&P 500 por rentabilidad a 5 años.

- Composición actual del índice: Wikipedia ("List of S&P 500 companies").
- Precios diarios: Yahoo Finance (API pública de gráficos), sin instalar paquetes.
- Rentabilidad total = con dividendos reinvertidos (adjclose); rentabilidad de precio = solo cotización.

Uso:  python top_sp500.py [N]      (N = tamaño del top, por defecto 20)
Salida en 01_investigacion/: sp500_rentabilidad_5a.csv (todas) y top<N>_sp500_5a.xlsx
"""
import csv
import datetime as dt
import random
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "01_investigacion"
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"}
YEARS = 5


def constituents():
    html = requests.get("https://en.wikipedia.org/wiki/List_of_S%26P_500_companies", headers=UA, timeout=30).text
    table = BeautifulSoup(html, "lxml").find("table", id="constituents")
    texto = lambda el: " ".join(el.get_text(" ", strip=True).split())
    head = [texto(th) for th in table.find("tr").find_all("th")]
    rows = []
    for tr in table.find_all("tr")[1:]:
        cells = [texto(td) for td in tr.find_all("td")]
        if len(cells) >= 4:
            rows.append(dict(zip(head, cells)))
    return rows


def history(symbol, start, end):
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"
    params = {"period1": int(start.timestamp()), "period2": int(end.timestamp()), "interval": "1d",
              "events": "div,split", "includeAdjustedClose": "true"}
    for intento in range(5):
        r = requests.get(url, params=params, headers=UA, timeout=30)
        if r.status_code == 429:
            time.sleep(2 + intento * 3 + random.random())
            continue
        r.raise_for_status()
        res = r.json()["chart"]["result"][0]
        ts = res.get("timestamp") or []
        q = res["indicators"]["quote"][0]["close"]
        adj = res["indicators"]["adjclose"][0]["adjclose"]
        return [(dt.datetime.fromtimestamp(t, dt.timezone.utc).date(), c, a) for t, c, a in zip(ts, q, adj) if c and a]
    raise RuntimeError("Yahoo sigue limitando peticiones (429)")


def rendimiento(item, start_target, start, end):
    sym = item["Symbol"].replace(".", "-")
    try:
        h = history(sym, start, end)
    except Exception as e:
        return {**item, "yahoo": sym, "error": str(e)}
    antes = [x for x in h if x[0] <= start_target]
    if not antes:  # cotiza desde hace menos de 5 años
        return {**item, "yahoo": sym, "error": f"sin precio en {start_target} (primer dato {h[0][0] if h else '-'})"}
    d0, c0, a0 = antes[-1]
    d1, c1, a1 = h[-1]
    tr = a1 / a0 - 1
    return {**item, "yahoo": sym, "fecha_inicio": d0, "precio_inicio": c0, "fecha_fin": d1, "precio_fin": c1,
            "rent_precio": c1 / c0 - 1, "rent_total": tr, "cagr_total": (1 + tr) ** (1 / YEARS) - 1, "error": ""}


def main(n=20):
    OUT.mkdir(parents=True, exist_ok=True)
    comp = constituents()
    print(f"Empresas en el S&P 500 (Wikipedia): {len(comp)}")
    end = dt.datetime.now(dt.timezone.utc)
    start_target = (end - dt.timedelta(days=round(365.25 * YEARS))).date()
    start = dt.datetime.combine(start_target - dt.timedelta(days=15), dt.time(), dt.timezone.utc)

    def tarea(item):
        time.sleep(random.random() * 0.4)
        return rendimiento(item, start_target, start, end)

    with ThreadPoolExecutor(max_workers=6) as ex:
        res = list(ex.map(tarea, comp))

    ok = sorted([r for r in res if not r["error"]], key=lambda r: r["rent_total"], reverse=True)
    fallos = [r for r in res if r["error"]]
    print(f"Con 5 años de historia: {len(ok)}   Sin datos suficientes / error: {len(fallos)}")
    for r in fallos:
        print(f"   - {r['Symbol']}: {r['error']}")

    campos = ["Symbol", "Security", "GICS Sector", "GICS Sub-Industry", "Date added", "yahoo", "fecha_inicio",
              "precio_inicio", "fecha_fin", "precio_fin", "rent_precio", "rent_total", "cagr_total", "error"]
    with open(OUT / "sp500_rentabilidad_5a.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, extrasaction="ignore")
        w.writeheader()
        w.writerows(ok + fallos)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Top {n} S&P 500"
    ws.append([f"Top {n} del S&P 500 por rentabilidad total a {YEARS} años ({start_target} a {ok[0]['fecha_fin']})"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(["Fuente: composición actual según Wikipedia; precios de Yahoo Finance. Rentabilidad total = con dividendos reinvertidos."])
    ws.append([])
    cab = ["#", "Ticker", "Empresa", "Sector", "Subindustria", "Rent. total 5a", "CAGR total", "Rent. precio 5a",
           "Precio inicio", "Precio fin", "En el índice desde"]
    ws.append(cab)
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(ok[:n], 1):
        ws.append([i, r["Symbol"], r["Security"], r["GICS Sector"], r["GICS Sub-Industry"], r["rent_total"],
                   r["cagr_total"], r["rent_precio"], round(r["precio_inicio"], 2), round(r["precio_fin"], 2), r["Date added"]])
    for row in ws.iter_rows(min_row=5, max_row=4 + n):
        for c in row[5:8]:
            c.number_format = "0.0%"
        for c in row[8:10]:
            c.number_format = "#,##0.00"
    for col, ancho in zip("ABCDEFGHIJK", (4, 8, 32, 24, 38, 13, 11, 13, 12, 12, 14)):
        ws.column_dimensions[col].width = ancho
    ws.freeze_panes = "A5"
    destino = OUT / f"top{n}_sp500_5a.xlsx"
    wb.save(destino)

    print(f"\nTop {n} por rentabilidad total a {YEARS} años ({start_target} -> {ok[0]['fecha_fin']}):")
    for i, r in enumerate(ok[:n], 1):
        print(f"{i:2d}. {r['Symbol']:6s} {r['Security'][:30]:30s} {r['GICS Sector'][:22]:22s} "
              f"total {r['rent_total']:8.1%}  CAGR {r['cagr_total']:6.1%}  precio {r['rent_precio']:8.1%}")
    print(f"\nGuardado: {destino}")


if __name__ == "__main__":
    main(int(sys.argv[1]) if len(sys.argv) > 1 else 20)
