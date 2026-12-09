"""Prompt Filtro 5.0 aplicado de forma cuantitativa a las empresas con datos de TIKR.

Uso:  python filtro_5.py            (todas las carpetas de 03_datos_tikr)

Va justo después de la fase 1 (investigación): solo necesita los datos de TIKR, no la plantilla.
Fuentes: 03_datos_tikr/<T>/TIKR_<T>.json (3 años fiscales desbloqueados + LTM),
         03_datos_tikr/_precios_actuales.json (precio de cierre actual).
El ROIC se calcula con la misma fórmula que la hoja 3.ROIC de la plantilla IDC (ver roic_plantilla).
Salida:  02_filtro/filtro_5_0.xlsx y 02_filtro/filtro_5_0.md

Enrutador de industria: ninguna de las 20 es REIT ni banco, así que todas usan el bloque
"Empresas Tradicionales/Tecnología": ROIC > 10 %, margen FCF positivo, Deuda Neta/EBITDA < 3x.

Supuestos explícitos (el prompt no fija la fórmula exacta):
- Situación actual = LTM (últimos 12 meses); tendencias = los 3 años fiscales desbloqueados.
- Estrés de ventas -30 %: los costes variables caen con las ventas y los gastos operativos no.
  EBIT estresado = EBIT - 30 % x margen de contribución (beneficio bruto; en eléctricas,
  ventas - "Fuel & Purchased Power"). Falla si el EBIT estresado no cubre 1,5x los intereses
  y la caja no aguanta 2 años de pérdidas + intereses.
- Dilución: crecimiento anual compuesto de las acciones diluidas medias entre el primer y el
  último año fiscal (y hasta el LTM). Falla si supera el 5 % anual.
- Calidad: ROIC (fórmula de la plantilla) > 10 % en los 3 años y margen FCF > 0 en los 3 años.
  Con solo 3 años no se puede probar un ciclo completo: se indica en las notas.
- Veredicto: falla Test 1 o 2 -> DESCARTADO. Pasa 1 y 2 pero falla 3, es cíclica/commodity
  (el prompt pide coste en el cuartil 1, no verificable con estos datos) o la valoración es
  exigente (EV/FCF > 50x o PER > 50x) -> EN OBSERVACIÓN. Resto -> ANALIZAR A FONDO.
"""
import fnmatch
import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

sys.stdout.reconfigure(encoding="utf-8")

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "02_filtro"

# Cíclicas / ligadas a precio de commodity (juicio explícito): márgenes de refino, precio de la
# electricidad y precios de memoria/almacenamiento.
CICLICAS = {
    "MPC": "refino: márgenes ligados al crack spread",
    "VLO": "refino: márgenes ligados al crack spread",
    "VST": "generación eléctrica: ligada al precio de la electricidad y el gas",
    "TRGP": "midstream con exposición a precios de NGL",
    "MU": "memoria DRAM/NAND: precios muy cíclicos",
    "WDC": "almacenamiento HDD: precios cíclicos",
    "STX": "almacenamiento HDD: precios cíclicos",
}
LIM_DEUDA = 3.0
LIM_DILUCION = 0.05
LIM_ROIC = 0.10
LIM_VALOR = 50.0


def serie(data, sec, name, idx):
    row = next((r for r in data[sec] if r[0] == name), None)
    if row is None:
        return [None] * len(idx)
    return [(row[1 + i] if isinstance(row[1 + i], (int, float)) else None) for i in idx]


def num(v, default=0.0):
    return v if isinstance(v, (int, float)) else default


def _buscar(data, sec, patron, i):
    """Como VLOOKUP("patron*") de la plantilla: primera fila que coincide; "PRO" o vacío cuentan 0."""
    for r in data[sec]:
        if fnmatch.fnmatchcase(str(r[0]).lower(), patron.lower()):
            return num(r[1 + i])
    return 0.0


def _sumar(data, sec, patron, i):
    """Como SUMIF(A:A, "patron*") de la plantilla."""
    return sum(num(r[1 + i]) for r in data[sec] if fnmatch.fnmatchcase(str(r[0]).lower(), patron.lower()))


def roic_plantilla(data, i):
    """ROIC y ROE con las mismas fórmulas que las hojas 1.IS y 3.ROIC de la plantilla IDC.

    ROIC = EBIT x (1 - t) / capital invertido
      t = |impuestos| / (EBIT + gasto por intereses + ingresos por intereses)
      capital invertido = patrimonio + deuda CP + deuda LP + arrendamientos CP y LP
                          - valores negociables (caja y equivalentes no se restan)
    Así el filtro no necesita la plantilla llena: solo los datos de TIKR.
    """
    ebit = _buscar(data, "IS", "Operating Income*", i)
    ebt = ebit + _sumar(data, "IS", "Interest Expense*", i) + _buscar(data, "IS", "Interest And Investment Income*", i)
    impuestos = _buscar(data, "IS", "Income Tax Expense*", i)
    t = abs(impuestos) / ebt if ebt else None
    nopat = ebit * (1 - t) if t is not None else None
    bs = lambda p: _buscar(data, "BS", p, i)
    deuda_cp = bs("Short-term Borrowings*") + bs("Current Portion of Long-Term Debt*") + bs("Finance Division Debt Current*")
    deuda_lp = bs("Long-term Borrowings*") + bs("Long-Term Debt*") + bs("Finance Division Debt Non Current*")
    arrend = bs("Current Portion of Capital Lease Obligations*") + bs("Capital Leases*")
    patrimonio = bs("Total Equity*")
    # La plantilla usa IFERROR(Total Cash - Cash, 0): si falta la fila de caja total, no resta nada
    tiene_total = any(fnmatch.fnmatchcase(str(r[0]).lower(), "total cash and short term investments*") for r in data["BS"])
    negociables = bs("Total Cash And Short Term Investments*") - bs("Cash And Equivalents*") if tiene_total else 0.0
    capital = patrimonio + deuda_cp + deuda_lp + arrend - negociables
    roic = nopat / capital if (nopat is not None and capital) else None
    beneficio = ebt + impuestos + _buscar(data, "IS", "Minority Interest*", i)
    roe = beneficio / patrimonio if patrimonio else None
    return roic, roe


def analizar(t, precio):
    data = json.loads((BASE / "03_datos_tikr" / t / f"TIKR_{t}.json").read_text(encoding="utf-8"))
    per = data["periods"]
    fy = [i for i, p in enumerate(per) if not p["ltm"] and not p["unauth"]]
    ltm = [i for i, p in enumerate(per) if p["ltm"] and not p["unauth"]][-1:]
    idx = fy + ltm  # 3 FY + LTM
    g = lambda sec, n: serie(data, sec, n, idx)

    rev, ebit, ebitda = g("IS", "Total Revenues"), g("IS", "Operating Income"), g("IS", "EBITDA")
    gp = g("IS", "Gross Profit")
    if all(v is None for v in gp):  # eléctricas: ventas - combustible y energía comprada
        fuel = g("IS", "Fuel & Purchased Power")
        gp = [(r - abs(num(f))) if r is not None else None for r, f in zip(rev, fuel)]
        base_contrib = "ventas - Fuel & Purchased Power"
    else:
        base_contrib = "beneficio bruto"
    interes = [abs(v) if v is not None else None for v in g("IS", "Interest Expense")]
    ni = g("IS", "Net Income")
    acc = g("IS", "Weighted Average Diluted Shares Outstanding")
    caja, deuda = g("BS", "Total Cash And Short Term Investments"), g("BS", "Total Debt")
    if all(v is None for v in caja):  # algunas empresas (p. ej. VST) no traen la fila de caja total
        efectivo, inversiones = g("BS", "Cash And Equivalents"), g("BS", "Short Term Investments")
        caja = [(num(a) + num(b)) if (a is not None or b is not None) else None for a, b in zip(efectivo, inversiones)]
    cfo, fcf, sbc = g("CF", "Cash from Operations"), g("CF", "Free Cash Flow"), g("CF", "Stock-Based Compensation")

    roic, roe = zip(*(roic_plantilla(data, i) for i in fy))

    L = -1  # LTM
    deuda_neta = num(deuda[L]) - num(caja[L])
    nd_ebitda = deuda_neta / ebitda[L] if num(ebitda[L]) > 0 else None
    nd_ebitda_fy = (num(deuda[2]) - num(caja[2])) / ebitda[2] if num(ebitda[2]) > 0 else None

    # Test 1: supervivencia
    alertas1 = []
    if nd_ebitda is None and deuda_neta > 0:
        alertas1.append("EBITDA LTM negativo con deuda neta")
    elif nd_ebitda is not None and nd_ebitda > LIM_DEUDA:
        alertas1.append(f"Deuda Neta/EBITDA {nd_ebitda:.1f}x > {LIM_DEUDA:.0f}x")
    autonomia = None
    if num(ebitda[L]) < 0 or num(cfo[L]) < 0:
        quema = -min(num(cfo[L]), 0) or 1e-9
        autonomia = num(caja[L]) / quema
        if autonomia < 2:
            alertas1.append(f"caja para {autonomia:.1f} años de quema (< 2)")
    int_ltm = interes[L] if interes[L] is not None else next((v for v in reversed(interes) if v), 0) or 0
    ebit_estres = num(ebit[L]) - 0.30 * num(gp[L])
    cobertura_estres = (ebit_estres / int_ltm) if int_ltm else None
    if ebit_estres < 1.5 * int_ltm:
        perdida_anual = max(0.0, int_ltm - ebit_estres)
        if perdida_anual > 0 and num(caja[L]) < 2 * perdida_anual:
            alertas1.append(f"con ventas -30 %: EBIT {ebit_estres:,.0f} vs intereses {int_ltm:,.0f} y caja < 2 años")
    t1 = not alertas1

    # Test 2: dilución. El prompt pide "Shares Outstanding": acciones en circulación del balance.
    # Las diluidas medias se dan como dato informativo: en años con pérdidas excluyen convertibles y
    # opciones, así que el paso de pérdidas a beneficios infla su crecimiento sin emisión real.
    out = g("BS", "Total Shares Out. on Filing Date")
    if not (out[0] and out[2]):
        out = acc
    anios_ltm = 2 + max(0.0, (_fecha(per[idx[L]]["end"]) - _fecha(per[idx[2]]["end"])) / 365.25)
    cagr = lambda s, n: (s[-1] / s[0]) ** (1 / n) - 1 if s[0] and s[-1] else None
    dil = cagr([out[0], out[2]], 2)
    dil_ltm = cagr([out[0], out[L]], anios_ltm)
    dil_diluidas = cagr([acc[0], acc[2]], 2)
    alertas2 = []
    if dil is not None and dil > LIM_DILUCION:
        alertas2.append(f"acciones en circulación +{dil:.1%} anual")
    t2 = not alertas2
    sbc_pct = num(sbc[L]) / rev[L] if num(rev[L]) else None

    # Test 3: calidad
    roic_ok = all(isinstance(r, (int, float)) and r > LIM_ROIC for r in roic)
    fcf_m = [(f / r) if (f is not None and r) else None for f, r in zip(fcf, rev)]
    fcf_ok = all(m is not None and m > 0 for m in fcf_m[:3])
    t3 = roic_ok and fcf_ok

    # Valoración actual (para la duda de la categoría WATCHLIST)
    mcap = precio * num(out[L] or acc[L])  # acciones en circulación más recientes
    ev = mcap + deuda_neta
    ev_fcf = ev / fcf[L] if num(fcf[L]) > 0 else None
    per_ratio = mcap / ni[L] if num(ni[L]) > 0 else None
    cara = (ev_fcf is None or ev_fcf > LIM_VALOR) or (per_ratio is None or per_ratio > LIM_VALOR)

    motivos = []
    if not (t1 and t2):
        veredicto = "DESCARTADO (BASURA)"
        motivos = alertas1 + alertas2
    else:
        if not roic_ok:
            motivos.append("ROIC < 10 % en algún año (" + ", ".join(_pct(r) for r in roic) + ")")
        if not fcf_ok:
            motivos.append("margen FCF negativo en algún año")
        if t in CICLICAS:
            motivos.append("cíclica: " + CICLICAS[t] + "; cuartil de costes no verificable con estos datos")
        if cara:
            motivos.append(f"valoración exigente (EV/FCF {_x(ev_fcf)}, PER {_x(per_ratio)})")
        veredicto = "EN OBSERVACIÓN (WATCHLIST)" if motivos else "ANALIZAR A FONDO"
        if dil_diluidas is not None and dil_diluidas > LIM_DILUCION:  # nota informativa, no cambia el veredicto
            motivos.append(f"ojo: acciones diluidas medias +{dil_diluidas:.1%} anual (SBC, convertibles o M&A)")

    return {
        "ticker": t, "empresa": (data.get("meta") or {}).get("name", t), "industria": (data.get("meta") or {}).get("industry", ""),
        "anios": f"{per[idx[0]]['end'][:4]}-{per[idx[2]]['end'][:4]} + LTM {per[idx[L]]['end'][:7]}",
        "veredicto": veredicto, "motivos": "; ".join(motivos),
        "t1": t1, "t2": t2, "t3": t3,
        "nd_ebitda_ltm": nd_ebitda, "nd_ebitda_fy": nd_ebitda_fy, "deuda_neta": deuda_neta,
        "autonomia_anios": autonomia, "ebit_estres": ebit_estres, "cobertura_estres": cobertura_estres,
        "base_contrib": base_contrib, "dil_anual": dil, "dil_anual_ltm": dil_ltm, "dil_diluidas": dil_diluidas, "sbc_pct": sbc_pct,
        "roic": roic, "roe": roe, "fcf_margen": fcf_m, "ev_fcf": ev_fcf, "per": per_ratio, "mcap": mcap,
        "precio": precio,
    }


def _fecha(s):
    from datetime import date
    return date.fromisoformat(s).toordinal()


def _pct(v):
    return f"{v:.0%}" if isinstance(v, (int, float)) else "—"


def _x(v):
    return f"{v:.0f}x" if isinstance(v, (int, float)) else "n/a"


def guardar(res):
    OUT.mkdir(parents=True, exist_ok=True)
    orden = {"ANALIZAR A FONDO": 0, "EN OBSERVACIÓN (WATCHLIST)": 1, "DESCARTADO (BASURA)": 2}
    res.sort(key=lambda r: (orden[r["veredicto"]], r["ticker"]))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Filtro 5.0"
    cab = ["Ticker", "Empresa", "Industria", "Años", "Veredicto", "Motivo / alerta",
           "T1 Supervivencia", "T2 Dilución", "T3 Calidad", "Deuda neta/EBITDA LTM", "Deuda neta/EBITDA último FY",
           "Autonomía caja (años)", "EBIT con ventas -30 %", "Cobertura intereses estrés", "Acciones en circulación: crec. anual (FY)",
           "Acciones en circulación: crec. anual (a LTM)", "Acciones diluidas medias: crec. anual (FY)", "SBC % ventas LTM", "ROIC FY1", "ROIC FY2", "ROIC FY3", "ROE FY3",
           "Margen FCF FY1", "Margen FCF FY2", "Margen FCF FY3", "Margen FCF LTM", "EV/FCF LTM", "PER LTM", "Precio"]
    ws.append(cab)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    colores = {"ANALIZAR A FONDO": "C6EFCE", "EN OBSERVACIÓN (WATCHLIST)": "FFEB9C", "DESCARTADO (BASURA)": "FFC7CE"}
    ok = lambda b: "PASA" if b else "FALLA"
    for r in res:
        ws.append([r["ticker"], r["empresa"], r["industria"], r["anios"], r["veredicto"], r["motivos"],
                   ok(r["t1"]), ok(r["t2"]), ok(r["t3"]), r["nd_ebitda_ltm"], r["nd_ebitda_fy"], r["autonomia_anios"],
                   r["ebit_estres"], r["cobertura_estres"], r["dil_anual"], r["dil_anual_ltm"], r["dil_diluidas"], r["sbc_pct"],
                   *r["roic"], r["roe"][2], *r["fcf_margen"], r["ev_fcf"], r["per"], r["precio"]])
        ws.cell(ws.max_row, 5).fill = PatternFill("solid", fgColor=colores[r["veredicto"]])
    for row in ws.iter_rows(min_row=2):
        for c in row[9:12] + row[13:14] + row[26:28]:
            c.number_format = '0.0"x"'
        row[12].number_format = "#,##0"
        for c in row[14:26]:
            c.number_format = "0.0%"
        row[28].number_format = "#,##0.00"
    anchos = [7, 28, 30, 22, 26, 60] + [11] * 23
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        row[5].alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    wb.save(OUT / "filtro_5_0.xlsx")

    md = ["# Filtro 5.0 — resultado", "",
          "Aplicado a las 20 empresas del top del S&P 500 con los datos de TIKR (3 años fiscales + LTM) y el ROIC de la plantilla.",
          "Enrutador: todas son *Empresas Tradicionales/Tecnología* (ninguna es REIT ni banco).", ""]
    for r in res:
        md += [f"## {r['ticker']} — {r['empresa']}", f"*{r['industria']} · {r['anios']}*", "",
               f"- **Test 1 Supervivencia:** {ok(r['t1'])} — Deuda neta/EBITDA LTM {_x2(r['nd_ebitda_ltm'])}; "
               f"EBIT con ventas -30 %: {r['ebit_estres']:,.0f} M (cobertura de intereses {_x2(r['cobertura_estres'])})"
               + (f"; autonomía de caja {r['autonomia_anios']:.1f} años" if r['autonomia_anios'] is not None else ""),
               f"- **Test 2 Dilución:** {ok(r['t2'])} — acciones en circulación {_pct1(r['dil_anual'])} anual "
               f"(hasta el LTM {_pct1(r['dil_anual_ltm'])}; diluidas medias {_pct1(r['dil_diluidas'])}); SBC {_pct1(r['sbc_pct'])} de las ventas",
               f"- **Test 3 Calidad:** {ok(r['t3'])} — ROIC {', '.join(_pct(v) for v in r['roic'])}; "
               f"margen FCF {', '.join(_pct(v) for v in r['fcf_margen'][:3])}",
               f"- **Valoración actual:** EV/FCF {_x(r['ev_fcf'])}, PER {_x(r['per'])}",
               "", f"**Veredicto: [x] {r['veredicto']}**" + (f" — {r['motivos']}" if r['motivos'] else ""), ""]
    (OUT / "filtro_5_0.md").write_text("\n".join(md), encoding="utf-8")


def _x2(v):
    return f"{v:.1f}x" if isinstance(v, (int, float)) else "n/a (sin deuda o sin intereses)"


def _pct1(v):
    return f"{v:+.1%}" if isinstance(v, (int, float)) else "n/a"


def main():
    precios = json.loads((BASE / "03_datos_tikr" / "_precios_actuales.json").read_text(encoding="utf-8"))["precios"]
    tickers = sorted(p.name for p in (BASE / "03_datos_tikr").iterdir() if p.is_dir() and not p.name.startswith("_"))
    res = [analizar(t, precios[t]) for t in tickers if t in precios]
    guardar(res)
    for r in res:
        print(f"{r['ticker']:5s} {r['veredicto']:27s} ND/EBITDA {_x2(r['nd_ebitda_ltm'])[:5]:>5s}  acc {_pct1(r['dil_anual']):>6s} (dil {_pct1(r['dil_diluidas']):>6s})  "
              f"ROIC {'/'.join(_pct(v) for v in r['roic']):14s} EV/FCF {_x(r['ev_fcf']):>5s} PER {_x(r['per']):>5s}  {r['motivos'][:110]}")
    print(f"\nGuardado: {OUT / 'filtro_5_0.xlsx'} y filtro_5_0.md")


if __name__ == "__main__":
    main()
