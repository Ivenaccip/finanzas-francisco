// Extractor TIKR -> JSON para la plantilla IDC.
// Se ejecuta en la consola de una pestaña de app.tikr.com con la sesión iniciada.
// Solo usa los periodos que el plan de la cuenta tiene desbloqueados: los bloqueados salen como "PRO",
// igual que al copiar la tabla a mano.
//
// Uso:
//   await tikrBatch(['AAPL', 'MSFT'])        // descarga un solo TIKR_lote_<fecha>.json con todas
//   await tikrPrecios(['AAPL', 'MSFT'])      // descarga TIKR_precios_<fecha>.json (cierre más reciente)
//   await tikrFind('NVDA')                   // ver a qué empresa resuelve un ticker

window.__tikrPost = async (path, body) => {
  const st = document.querySelector('#app').__vue__.$store.state;
  const auth = st.user.signInUserSession.idToken.jwtToken;
  const r = await fetch('https://api.tikr.com/' + path, {
    method: 'POST',
    headers: {'Accept': 'application/json', 'Content-Type': 'application/json'},
    body: JSON.stringify({...body, auth}),
  });
  if (!r.ok) throw new Error(path + ' HTTP ' + r.status);
  return r.json();
};

window.tikrFind = async (ticker) => {
  if (!window.__alg) {
    const e = performance.getEntriesByType('resource').map(x => x.name).find(u => u.includes('algolia.net/1/indexes'));
    if (!e) throw new Error('Haz una búsqueda en la barra de TIKR una vez para inicializar el buscador');
    const u = new URL(e);
    window.__alg = {host: u.origin, app: u.searchParams.get('x-algolia-application-id'), key: u.searchParams.get('x-algolia-api-key')};
  }
  const r = await fetch(window.__alg.host + '/1/indexes/*/queries', {
    method: 'POST',
    headers: {'content-type': 'application/x-www-form-urlencoded', 'x-algolia-application-id': window.__alg.app, 'x-algolia-api-key': window.__alg.key},
    body: JSON.stringify({requests: [{indexName: 'tikr-terminal-v1', query: ticker, hitsPerPage: 20}]}),
  }).then(r => r.json());
  // Un mismo ticker puede cotizar en varias bolsas y divisas: usar la cotización principal de la empresa.
  const isTrue = v => String(v) === 'true' || String(v) === '1';
  const score = h => (isTrue(h.primaryflag) || String(h.tradingitemid) === String(h.primarytradingitemid) ? 4 : 0)
                   + (isTrue(h.usprimaryflag) ? 2 : 0) + (isTrue(h.active) ? 1 : 0);
  const hits = r.results[0].hits.filter(h => String(h.tickersymbol).toUpperCase() === ticker.toUpperCase());
  hits.sort((a, b) => score(b) - score(a) || (Number(b.rawStdVol) || 0) - (Number(a.rawStdVol) || 0));
  const h = hits[0];
  if (!h) return null;
  return {ticker: h.tickersymbol, name: h.companyname, cid: Number(h.companyid), tid: Number(h.tradingitemid),
          exchange: h.tikrExchangeSymbol, etf: String(h.etf) === 'true', marketCapMM: Number(h.rawMarketCap),
          industry: h.simpleindustrydescription, countryid: h.countryid};
};

window.tikrExtract = async (cid, tid, ticker, years = 10) => {
  const tf = await window.__tikrPost('tf', {cid, tid, p: '1', repid: 1, v: 'v1'});
  const fy = tf.dates.filter(d => d.periodtypeid == 1).sort((a, b) => a.fiscalyear - b.fiscalyear).slice(-years);
  const ltm = tf.dates.filter(d => d.periodtypeid == 4).sort((a, b) => Date.parse(b.fiperiodenddate) - Date.parse(a.fiperiodenddate))[0];
  const periods = [...fy, ...(ltm ? [ltm] : [])].map(d => ({key: d.value, end: d.fiperiodenddate.slice(0, 10), fy: d.fiscalyear,
    ltm: d.periodtypeid == 4, unauth: !!d.unauth, iso: d.isocode, currencyid: d.currencyid}));
  const last = periods[periods.length - 1] || {};
  const daily = await window.__tikrPost('daily_v2', {cid, tid, currency: Number(last.currencyid) || 160, v: 'v2', ntmIds: [], streetIds: [], chd: 'inc'});

  const cell = (row, p) => {
    const c = row[p.key];
    if (p.unauth || (c && c.unauth)) return 'PRO';
    if (!c || c.v === undefined || c.v === null) return '';
    return c.v * (Number(row.multiplyby) || 1);  // TIKR guarda gastos en positivo y los muestra con signo
  };
  const hasData = row => periods.some(p => { const c = row[p.key]; return c && !c.unauth && !p.unauth && c.v; });
  const build = sec => tf.financials[sec]
    .filter(r => r.tikrdisplay == 1 || hasData(r))
    .sort((a, b) => a.lineorder - b.lineorder)
    .map(r => [r.name, ...periods.map(p => cell(r, p))]);

  const m = daily.dailyMultiples || {};
  const at = (series, iso) => {
    if (!series) return '';
    const t = Date.parse(iso + 'T23:59:59Z');
    let best = null;
    for (const pt of series.data) if (pt[0] <= t && (!best || pt[0] > best[0])) best = pt;
    return best ? best[1] : '';
  };
  const PRICE = [['Market Cap', 'val-mc'], ['Price Close', 'val-priceclose'], ['TEV', 'val-tev']]
    .map(([n, k]) => [n, ...periods.map(p => at(m[k], p.end))]);

  return {ticker, cid, tid, fetchedAt: new Date().toISOString(), currency: last.iso || null, periods,
          IS: build(0), BS: build(1), CF: build(2), PRICE};
};

window.tikrDownload = (obj) => {
  const blob = new Blob([JSON.stringify(obj)], {type: 'application/json'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'TIKR_' + obj.ticker + '.json';
  document.body.appendChild(a); a.click(); a.remove();
  return a.download + ' ' + blob.size + ' bytes';
};

// Precio de cierre más reciente de cada empresa (lastquote_v3) -> TIKR_precios_<fecha>.json
// importar_descargas.py lo guarda como 03_datos_tikr/_precios_actuales.json (lo usan el filtro y la plantilla).
window.tikrPrecios = async (tickers) => {
  const ids = [];
  for (const t of tickers) { const f = await window.tikrFind(t); if (f) ids.push({t: f.ticker, cid: f.cid, tid: f.tid}); }
  const r = await window.__tikrPost('lastquote_v3', {ids: ids.map(x => ({cid: x.cid, tid: x.tid}))});
  const porTid = Object.fromEntries(r.last.map(q => [q.tid, q]));
  const precios = {};
  let ultima = 0, divisa = null;
  for (const x of ids) {
    const q = porTid[x.tid];
    if (q) { precios[x.t] = q.latestPrice; ultima = Math.max(ultima, q.latestUpdate); divisa = divisa || q.currency; }
  }
  const f = new Date(ultima).toISOString();
  return window.tikrDownload({ticker: 'precios_' + f.slice(0, 10).replace(/-/g, ''), fuente: 'TIKR lastquote_v3',
    fecha: f.slice(0, 10), hora_utc: f.slice(11, 16), divisa, precios});
};

// Chrome bloquea la 2.ª descarga automática de una página, así que el lote se descarga en UN solo archivo:
// TIKR_lote_<fecha>.json  ->  luego scripts/importar_descargas.py lo reparte por empresa.
window.tikrBatch = async (tickers, {minDelayMs = 4000, maxDelayMs = 9000} = {}) => {
  const log = [], companies = [];
  for (const [i, t] of tickers.entries()) {
    try {
      const f = await window.tikrFind(t);
      if (!f) { log.push(t + ': no encontrado'); continue; }
      if (f.etf) { log.push(t + ': es ETF, sin estados financieros'); continue; }
      const data = await window.tikrExtract(f.cid, f.tid, f.ticker);
      data.meta = f;
      companies.push(data);
      log.push(t + ': ok ' + f.exchange + ' (' + data.periods.filter(p => !p.unauth).length + ' periodos con datos)');
    } catch (e) {
      log.push(t + ': ERROR ' + e.message);
    }
    if (i < tickers.length - 1) await new Promise(r => setTimeout(r, minDelayMs + Math.random() * (maxDelayMs - minDelayMs)));
  }
  window.__lote = {createdAt: new Date().toISOString(), log, companies};
  if (companies.length) {
    const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
    log.push(window.tikrDownload({ticker: 'lote_' + stamp, ...window.__lote}));
  }
  return log;
};

'extractor TIKR cargado';
