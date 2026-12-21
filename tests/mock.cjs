// A stand-in for Excel that records every property the add-in sets and every call it makes.
// It loads the real panel page (taskpane.html with core.js, bridge.js, panel.js, taskpane.js) in jsdom.
// It shows the add-in sends the right things to the right objects; it can't show what real Excel draws.
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');
const ADDIN = process.env.ADDIN || path.join(__dirname, '..');

function recorder(name, log, data) {
  const cache = {};
  data = data || {};
  return new Proxy(function () {}, {
    get(t, k) {
      if (k === 'then' || typeof k === 'symbol') return undefined;
      if (Object.prototype.hasOwnProperty.call(data, k)) return data[k];
      if (k === 'load') return () => {};
      if (!cache[k]) cache[k] = recorder(name + '.' + k, log, (data.__kids || {})[k]);
      return cache[k];
    },
    set(t, k, v) { log.push([name + '.' + k, v]); if (data.__refuse && data.__refuse.includes(k)) throw Object.assign(new Error('refused'), { code: 'InvalidArgument' }); data[k] = v; return true; },
    apply(t, self, args) { log.push([name + '()', args]); return recorder(name + '()', log, {}); }
  });
}

function makeExcel(spec, log, apiMax) {
  const settings = {};
  let shapeN = 0;
  const shapeItems = [];
  const mkShape = (kind) => { const sh = recorder('shape' + (++shapeN) + '[' + kind + ']', log, { delete() { log.push(['delete', this && this.name]); } }); shapeItems.push(sh); return sh; };
  const wsData = {
    name: 'Data sheet',
    shapes: { items: shapeItems, load() {},
      addLine: (...a) => { log.push(['addLine', a]); return mkShape('line'); },
      addTextBox: (t) => { log.push(['addTextBox', t]); return mkShape('text'); },
      addGeometricShape: (g) => { log.push(['addGeometricShape', g]); return mkShape('rect'); } }
  };
  const ws = recorder('sheet', log, wsData);
  const pts = (i) => ({ load() {}, items: (spec.categories || []).map((c, j) => recorder('series[' + i + '].point[' + j + ']', log)) });
  const seriesItems = spec.series.map((s, i) => recorder('series[' + i + ']', log, {
    name: s.name, chartType: s.chartType || spec.chartType, axisGroup: s.axisGroup || 'Primary', hasDataLabels: !!s.labels,
    getDimensionValues: (d) => ({ value: d === 'Values' || d === 'YValues' ? s.values.map(String) : d === 'XValues' ? (s.x || []).map(String) : d === 'BubbleSizes' ? (s.z || []).map(String) : spec.categories }),
    getDimensionDataSourceString: (d) => ({ value: d === 'Categories' ? "'Data sheet'!$A$2:$A$" + (1 + s.values.length) : "'Data sheet'!$" + 'BCDEFGHIJ'[i] + '$2:$' + 'BCDEFGHIJ'[i] + '$' + (1 + s.values.length) }),
    points: pts(i), __refuse: s.refuse,
    gapWidth: s.gapWidth, markerStyle: s.markerStyle,
    __kids: s.look ? { format: { __kids: { line: { color: s.look.line, weight: s.look.weight }, fill: { getSolidColor: () => ({ value: s.look.fill }) } } }, dataLabels: { numberFormat: s.look.numberFormat } } : undefined
  }));
  const added = [];
  const seriesColl = { items: seriesItems, load() {},
    add: (n) => { log.push(['series.add', n]); const r = recorder('series[new ' + n + ']', log, { name: n, points: pts(99) }); added.push(r); seriesItems.push(r); return r; },
    getItemAt: (k) => seriesItems[k] };
  const chart = recorder('chart', log, {
    isNullObject: false, id: spec.id || '{CHART-1}', name: spec.name, chartType: spec.chartType, left: 300, top: 40, width: 411, height: 283,
    worksheet: ws, title: recorder('chart.title', log, { visible: spec.title != null, text: spec.title || '' }), series: seriesColl,
    legend: recorder('chart.legend', log, Object.assign({}, spec.legendLook || {})),
    plotArea: recorder('chart.plotArea', log, { insideLeft: 30, insideTop: 40, insideWidth: 340, insideHeight: 200 }),
    axes: recorder('chart.axes', log, { valueAxis: recorder('chart.axes.valueAxis', log, Object.assign({ minimum: spec.lo || 0, maximum: spec.hi || 50 }, spec.axisLook ? { visible: spec.axisLook.visible, majorGridlines: recorder('grid', log, { visible: spec.axisLook.gridlines }) } : {})) })
  });
  wsData.charts = { add: (...a) => { log.push(['sheet.charts.add()', a]); return chart; } };
  const helper = recorder('helper', log, { isNullObject: false, getRangeByIndexes: (...a) => recorder('helper.range' + JSON.stringify(a), log) });
  const context = {
    sync: async () => {},
    workbook: {
      getActiveChartOrNullObject: () => chart,
      getSelectedRange: () => recorder('sel', log, { address: 'Data sheet!A1:D6', text: spec.selText || [['', 'a'], ['x', '1']], left: 0, top: 0, width: 200, rowCount: 6, columnCount: 4 }),
      worksheets: {
        getItem: () => ({ getRange: (a) => ({ load() {}, address: a, values: spec.series[0].values.map((v) => [v]), numberFormat: spec.series[0].values.map(() => [spec.formats || 'General']), text: /^\$A\$2:/.test(a) && spec.categories && !spec.namesText ? (spec.catText || spec.categories).map((c) => [c]) : spec.srcText || spec.namesText }), charts: { getItem: () => chart } }),
        getItemOrNullObject: () => helper, add: () => helper, getActiveWorksheet: () => ws
      }
    }
  };
  const Office = {
    onReady() {}, HostType: { Excel: 'Excel' },
    context: { requirements: { isSetSupported: (s, v) => { const [a, b] = String(v).split('.').map(Number), [c, d] = String(apiMax).split('.').map(Number); return a < c || (a === c && b <= d); } }, document: { settings: { get: (k) => settings[k], set: (k, v) => { settings[k] = JSON.parse(JSON.stringify(v)); }, saveAsync() {} } } }
  };
  const Excel = { ChartSeriesDimension: { values: 'Values', categories: 'Categories', xvalues: 'XValues', yvalues: 'YValues', bubbleSizes: 'BubbleSizes' }, run: async (fn) => fn(context) };
  return { chart, context, Office, Excel, settings };
}

function loadPane(spec, log, apiMax) {
  const html = fs.readFileSync(path.join(ADDIN, 'taskpane.html'), 'utf8').replace(/<script[^>]*><\/script>/g, '');
  const dom = new JSDOM(html, { runScripts: 'outside-only' });
  const w = dom.window;
  const xl = makeExcel(spec, log, apiMax);
  w.Office = xl.Office; w.Excel = xl.Excel;
  ['core.js', 'bridge.js', 'panel.js', 'taskpane.js'].forEach((f) => w.eval(fs.readFileSync(path.join(ADDIN, f), 'utf8')));
  return { w, xl, pane: w.__curator, B: w.CurBridge };
}

async function run(spec, s, apiMax = 1.16) {
  const log = [];
  const { w, xl, pane } = loadPane(spec, log, apiMax);
  const r = await pane.restyle(xl.context, xl.chart, s || null);
  const sets = {};
  for (const [k, v] of log) if (!/\(\)$/.test(k)) sets[k] = v;
  r.log = log;
  return { r, log, sets, w, xl, pane, calls: (name) => log.filter(([k]) => k === name).map(([, a]) => a) };
}
module.exports = { run, loadPane, makeExcel };
