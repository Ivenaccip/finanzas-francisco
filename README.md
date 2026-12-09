# Valoración de empresas con TIKR: paso a paso

Proceso para pasar de "las acciones que más han subido" a "las empresas que merece la pena valorar", sustituyendo el copiar/pegar manual desde TIKR por scripts. Este documento explica cómo funciona, lo que se obtuvo en la sesión del 8 de diciembre de 2026 y cómo repetirlo.

## Qué contiene este repositorio (y qué no)

Incluye el README, los scripts, los prompts, el ranking del S&P 500 (`01_investigacion`) y el resultado del Filtro 5.0 (`02_filtro`).

**No incluye** (se queda solo en el equipo local, ver `.gitignore`):
- `04_excels/` y `_pruebas/`: copias llenas de la plantilla "Módulo 7: Plantilla Valoración IDC". Su aviso legal indica que es propiedad intelectual de Invertir desde Cero, para uso privado del alumno, y prohíbe su distribución. Para usar los scripts necesitas tu propia copia de la plantilla en la carpeta Descargas.
- `03_datos_tikr/`: datos financieros descargados de TIKR, sujetos a la licencia de TIKR. Se regeneran con el extractor desde tu propia cuenta.

## Resumen del proceso

| Fase | Qué se hace | Resultado | Estado |
|---|---|---|---|
| 1. Investigación | Top 20 del S&P 500 por rentabilidad total a 5 años | `01_investigacion/top20_sp500_5a.xlsx` | Hecho |
| 2. Prompt Filtro 5.0 | Escaneo de riesgos de las 20: supervivencia, dilución y calidad | `02_filtro/filtro_5_0.xlsx` y `.md` | Hecho |
| 3. Prompt Maestro 2.1 | Análisis profundo de las que salen "ANALIZAR A FONDO" | `02_filtro/` | Pendiente |
| 4. Datos TIKR | Income Statement, Balance Sheet y Cash Flow desde la sesión de TIKR en Chrome | `03_datos_tikr/<TICKER>/TIKR_<TICKER>.json` | Hecho |
| 5. Plantilla IDC | Llenar una copia de la plantilla por empresa (hojas 7, 8, 9 + precio actual) | `04_excels/<TICKER>_Valoracion_IDC.xlsx` | Hecho |
| 6. Comparativo | Comparar la hoja 4.Valoracion de las finalistas y elegir | `05_resumen/` | Pendiente |

Cómo encajan las fases:
- **Los filtros (fases 2 y 3) van justo después de la investigación.**
- **El filtro necesita datos:** usa los estados financieros de TIKR de las candidatas, que se descargan con la herramienta de la fase 4 en un solo lote, y no necesita la plantilla.
- **La plantilla y el comparativo (fases 5 y 6) son para las que pasan los filtros.**
- **En esta sesión hubo una excepción:** la plantilla se llenó para las 20 porque los prompts llegaron después.

## Estructura de carpetas

```
Valoraciones/
├── README.md                     este documento
├── prompts/                      Prompt Filtro 5.0 y Prompt Maestro 2.1 (texto original)
├── scripts/                      todo lo que se ejecuta (ver "Cómo repetirlo")
├── 01_investigacion/             fase 1: ranking del S&P 500
├── 02_filtro/                    fases 2 y 3: Filtro 5.0 y (pendiente) Prompt Maestro
├── 03_datos_tikr/                fase 4: un JSON por empresa + _lotes/ + _precios_actuales.json   (solo local)
├── 04_excels/                    fase 5: una plantilla llena por empresa + _resumen_llenado.csv   (solo local)
├── 05_resumen/                   fase 6: (pendiente) comparativo final
└── _pruebas/                     pruebas con AAPL (no forman parte del top 20)                      (solo local)
```

Plantilla base: `Descargas/Módulo 7_ Plantilla Valoración IDC v2026.3.1_ TIKR.xlsx` (no se modifica; se copia por empresa).

## Fase 1: investigación (top 20 del S&P 500)

- **Grupo:** composición actual del S&P 500 (503 valores, según Wikipedia).
- **Métrica:** rentabilidad total a 5 años (con dividendos reinvertidos), del 9 de diciembre de 2021 al 7 de diciembre de 2026. También se guarda la rentabilidad solo de precio.
- **Precios:** Yahoo Finance. Se comprobó que coinciden exactamente con los de TIKR (NVDA, FIX, MSFT).
- **Excluidas:** 12 empresas sin 5 años en bolsa (por ejemplo GEV, VLTO, SOLV).
- **Sesgo a tener en cuenta:** es la composición actual, así que algunas (PLTR, VRT, DELL…) entraron al índice durante el periodo.

| # | Ticker | Empresa | Rent. total 5a | CAGR |
|---|---|---|---|---|
| 1 | FIX | Comfort Systems USA | 1.103 % | 64,5 % |
| 2 | PLTR | Palantir | 824 % | 56,0 % |
| 3 | MU | Micron | 718 % | 52,2 % |
| 4 | BE | Bloom Energy | 710 % | 51,9 % |
| 5 | HWM | Howmet Aerospace | 648 % | 49,6 % |
| 6 | WDC | Western Digital | 593 % | 47,3 % |
| 7 | VRT | Vertiv | 576 % | 46,5 % |
| 8 | VST | Vistra | 574 % | 46,5 % |
| 9 | TRGP | Targa Resources | 560 % | 45,9 % |
| 10 | MPC | Marathon Petroleum | 550 % | 45,4 % |
| 11 | DELL | Dell | 539 % | 44,9 % |
| 12 | LLY | Eli Lilly | 514 % | 43,8 % |
| 13 | CAH | Cardinal Health | 512 % | 43,7 % |
| 14 | ANET | Arista Networks | 494 % | 42,8 % |
| 15 | AVGO | Broadcom | 481 % | 42,2 % |
| 16 | VLO | Valero | 477 % | 42,0 % |
| 17 | STX | Seagate | 471 % | 41,7 % |
| 18 | LITE | Lumentum | 470 % | 41,6 % |
| 19 | GE | GE Aerospace | 459 % | 41,1 % |
| 20 | PWR | Quanta Services | 452 % | 40,7 % |

## Fase 2: Prompt Filtro 5.0

Texto original: [prompts/prompt_filtro_5_0.md](prompts/prompt_filtro_5_0.md). Se aplica de forma cuantitativa con `scripts/filtro_5.py` a las 20 candidatas.

**Datos que usa:**
- los estados financieros de TIKR (3 años fiscales + LTM), descargados con el extractor de la fase 4;
- el precio de cierre actual.

**No necesita la plantilla:** el ROIC se calcula con la misma fórmula que la hoja 3.ROIC de la plantilla, y se comprobó que da exactamente lo mismo en las 20.

- **Enrutador de industria:** ninguna de las 20 es REIT ni banco, así que todas usan el bloque "Tradicionales/Tecnología": ROIC > 10 %, margen FCF positivo, Deuda neta/EBITDA < 3x.

**Test 1, supervivencia**
- Deuda neta/EBITDA de los últimos 12 meses (LTM) por debajo de 3x.
- Si quema caja: caja suficiente para más de 2 años.
- Estrés de ventas -30 %: los costes variables bajan con las ventas y los gastos operativos no. Se calcula EBIT estresado = EBIT - 30 % del margen de contribución (en eléctricas, ventas - combustible y energía comprada). Falla si no cubre 1,5x los intereses y la caja no aguanta 2 años.

**Test 2, dilución**
- Crecimiento anual de las acciones en circulación del balance en los 3 años. Falla si supera el 5 % anual.
- Las acciones diluidas medias se muestran solo como dato: en años con pérdidas excluyen convertibles y opciones, y el paso a beneficios infla su crecimiento.

**Test 3, calidad**
- ROIC por encima del 10 % en los 3 años y margen FCF positivo en los 3 años.

**Cómo se asigna el veredicto**
- **DESCARTADO:** falla el Test 1 o el 2.
- **EN OBSERVACIÓN:** pasa el 1 y el 2, pero cumple alguna de estas condiciones:
  - falla el Test 3;
  - es cíclica o de commodity, y su posición en la curva de costes no se puede verificar con estos datos;
  - la valoración es exigente (EV/FCF o PER por encima de 50x).
- **ANALIZAR A FONDO:** el resto.

### Resultado

**ANALIZAR A FONDO (6)**, que pasan al Prompt Maestro:

| Ticker | Deuda neta/EBITDA | Acciones/año | ROIC (3 años) | EV/FCF | PER |
|---|---|---|---|---|---|
| CAH | 0,8x | -2,3 % | 77 % / 28 % / 38 % | 13x | 34x |
| DELL | 1,1x | -4,9 % | 21 % / 27 % / 24 % | 21x | 14x |
| FIX | caja neta | -0,6 % | 22 % / 30 % / 36 % | 16x | 24x |
| GE | 0,9x | -1,8 % | 12 % / 17 % / 20 % | 44x | 38x |
| HWM | 1,3x | -1,1 % | 12 % / 17 % / 20 % | 49x | 44x |
| VRT | caja neta | +0,1 % | 16 % / 19 % / 21 % | 22x | 33x |

HWM queda justo por debajo del límite de valoración (49x frente a 50x).

**EN OBSERVACIÓN (11):**

| Ticker | Motivo |
|---|---|
| ANET | Valoración exigente (PER 51x) |
| LLY | Valoración exigente (EV/FCF 67x) |
| PLTR | Valoración exigente (EV/FCF 107x, PER 121x); acciones diluidas +5,7 %/año |
| AVGO | ROIC del 8 % en 2024 (fondo de comercio de VMware); acciones diluidas +6,6 %/año por la compra |
| PWR | ROIC 8-9 % los tres años y PER 56x |
| MU | Memoria, cíclica; ROIC del 1 % en 2024 |
| WDC | Almacenamiento, cíclica; ROIC del 1 % en 2024 y FCF negativo un año |
| STX | Almacenamiento, cíclica; ROIC del 0 % en 2024 |
| MPC | Refino, cíclica; ROIC del 9 % y 8 % en 2024-2025 |
| VLO | Refino, cíclica; ROIC del 8 % en 2024 |
| VST | Eléctrica, cíclica; ROIC del 7 % en 2025; deuda neta/EBITDA de 2,4x |

**DESCARTADO (3):**

| Ticker | Alerta roja |
|---|---|
| BE | Dilución: acciones en circulación +11,7 % anual |
| LITE | Dilución: acciones en circulación +14,9 % anual |
| TRGP | Deuda neta/EBITDA de 3,4x, por encima de 3x |

El detalle de cada empresa, en el formato del prompt, está en [02_filtro/filtro_5_0.md](02_filtro/filtro_5_0.md). Todas las métricas están en [02_filtro/filtro_5_0.xlsx](02_filtro/filtro_5_0.xlsx).

**Limitaciones del filtro**
- Con 3 años no se puede probar que el ROIC sea sostenido a lo largo de un ciclo completo.
- La pregunta del cuartil de costes en commodities requiere datos sectoriales que TIKR gratuito no da.

## Fase 3: Prompt Maestro 2.1 (pendiente)

Texto original: [prompts/prompt_maestro_2_1.md](prompts/prompt_maestro_2_1.md). Se aplica a las 6 "ANALIZAR A FONDO": CAH, DELL, FIX, GE, HWM y VRT.

Necesita información que no está en los datos de TIKR del plan gratuito:
- múltiplos medios de 5 y 10 años;
- deuda a tipo fijo o variable y calendario de vencimientos;
- WACC.

Hay que obtenerla de los informes anuales (10-K) y de fuentes públicas, con la fuente citada en cada dato. Las que superen el Prompt Maestro son las que pasan a la plantilla (fase 5) y al comparativo (fase 6).

## Fase 4: datos de TIKR desde Chrome

TIKR no tiene API pública, pero su web pide los datos a su propio servidor. El script `scripts/extractor_tikr.js` hace esas mismas peticiones dentro de la pestaña de TIKR, con la sesión del usuario:

- `api.tikr.com/tf`: los tres estados financieros (nombres de partida en inglés aunque la web esté en español).
- `api.tikr.com/daily_v2`: precio y Market Cap diarios; se toma el valor al cierre de cada año fiscal.
- `api.tikr.com/lastquote_v3`: precio de cierre más reciente (`tikrPrecios`).
- Buscador de TIKR (Algolia): pasa de ticker a los identificadores internos (`cid`, `tid`), eligiendo la cotización principal.

Se ejecuta dos veces en el proceso:
- **Al empezar la fase 2,** para las candidatas, en un solo lote.
- **Después, en la plantilla:** se reutilizan esos mismos datos, sin volver a descargarlos.

**Plan gratuito:** la cuenta solo desbloquea los 3 últimos años fiscales + LTM. Los años anteriores vienen marcados como bloqueados y se exportan como "PRO" (igual que al copiar la tabla a mano). Esos valores no se usan: sería saltarse el pago de TIKR.

Resultado de la sesión: 20 de 20 empresas extraídas, todas en su bolsa principal (NYSE/NASDAQ), con 3 años fiscales + LTM.

## Fase 5: plantilla de valoración

- **Hojas 7, 8 y 9:** se escriben desde A1 en el mismo formato que el pegado manual (etiqueta en inglés en la columna A, años en las columnas B:K).
- **Solo los 3 años desbloqueados:** se colocan en las columnas I, J y K (K es el último año cerrado). Las columnas B:H se dejan vacías y sin fecha, de modo que la plantilla entra en su modo de "pocos años fiscales" (H3 = 0) y sus medias y medianas usan solo esos años.
- **LTM:** va en la columna L, fuera del rango que leen las fórmulas.
- **Qué años quedan:**
  - MU, WDC, STX, LITE, CAH y DELL tienen 2024-2026, porque su año fiscal 2026 ya cerró.
  - Las otras 14 cierran el año en diciembre y quedan con 2023-2025.
- **Precio actual en `4.Valoracion!B21`:** cierre del 8 de diciembre de 2026 según TIKR, contrastado con Yahoo (diferencia máxima del 0,06 %).
- **Comprobaciones:** sin errores de fórmula en las 20, y se conservan gráficos y formatos (se escribe con Excel, no con openpyxl).

**Precaución con los resultados de la hoja 4.** Con solo 3 años la plantilla proyecta el crecimiento medio histórico sin frenarlo:

| Empresa | Qué pasa |
|---|---|
| MU | Precios objetivo negativos: proyecta un crecimiento de +152 % anual |
| MPC | CAGR absurdo, por el mismo efecto con las ventas cayendo |
| BE y LITE | No hay valoración: tuvieron pérdidas en esos años y la plantilla no encuentra múltiplos válidos |

Antes del comparativo hay que revisar los supuestos de las celdas naranja.

## Fase 6: comparativo final (pendiente)

Comparar la hoja 4.Valoracion de las finalistas (precio objetivo, CAGR a 5 años, margen de seguridad, precio de compra para un 15 % anual) junto con el veredicto del Prompt Maestro.

## Cómo repetirlo

Requisitos:
- Chrome con la extensión de Claude y la sesión de TIKR iniciada.
- Descargas automáticas permitidas para `app.tikr.com`.
- Excel instalado.
- Python con `openpyxl`, `requests`, `beautifulsoup4`, `lxml` y `pywin32` (ya instalados; no hace falta instalar nada más).

1. **Fase 1, ranking:** `python scripts/top_sp500.py 20`
2. **Fase 2, filtro**
   - a. **Datos de las candidatas:** en una pestaña de app.tikr.com, haz una búsqueda cualquiera en la barra (inicializa el buscador). Después pega en la consola el contenido de `scripts/extractor_tikr.js` y ejecuta:
      - `await tikrBatch(['FIX','PLTR', ...])` → descarga `TIKR_lote_<fecha>.json`
      - `await tikrPrecios(['FIX','PLTR', ...])` → descarga `TIKR_precios_<fecha>.json`
   - b. **Importar:** `python scripts/importar_descargas.py` (reparte el lote en `03_datos_tikr/<TICKER>/` y guarda los precios en `03_datos_tikr/_precios_actuales.json`).
   - c. **Filtro:** `python scripts/filtro_5.py`
3. **Fase 3, Prompt Maestro 2.1:** sobre las que salgan "ANALIZAR A FONDO" (pendiente de automatizar).
4. **Fase 5, plantilla para las que pasen:** `python scripts/llenar_plantilla.py FIX DELL ...` y después `python scripts/poner_precio.py`.
5. **Fase 6, comparativo:** pendiente.

## Hallazgos técnicos de la sesión

- **Signos de los gastos:** TIKR guarda los gastos en positivo y les cambia el signo al mostrarlos (campo `multiplyby`). Sin aplicarlo, el beneficio neto salía inflado.
- **Bolsa equivocada:** un mismo ticker cotiza en varias bolsas. La primera versión tomó AAPL de Viena (en euros); ahora se elige la cotización principal.
- **Descargas bloqueadas:** Chrome bloquea la segunda descarga automática de una página. Por eso el lote se descarga en un solo archivo.
- **Escritura en Excel:** el acceso dinámico a Excel fallaba de forma intermitente; se usa enlace tipado (`gencache`) con reintentos. Cada llenado abre su propia instancia de Excel, sin tocar la que tengas abierta.
- **Fechas:** se escriben como número de serie de Excel para evitar el desfase de 6 horas por zona horaria.
- **Caja total:** algunas empresas (VST) no traen la fila "Total Cash And Short Term Investments". El filtro usa entonces "Cash And Equivalents", y el ROIC replica lo que hace la plantilla en ese caso.
- **Precio del buscador:** el campo de precio del buscador de TIKR puede estar desactualizado. El precio válido sale de `lastquote_v3` o de la serie diaria.
- **Paquetes:** la instalación de paquetes (`pip install yfinance`) fue denegada por la política de permisos, y todo se hizo con lo ya instalado.

## Anexo: los prompts

- [Prompt Filtro 5.0](prompts/prompt_filtro_5_0.md)
- [Prompt Maestro 2.1](prompts/prompt_maestro_2_1.md)
