/* Chart Curator for Excel: task pane. Reads the selected chart, asks the Curator's rules (bridge.js + core.js)
   what it should look like, and writes that back: the chart itself, helper series, and shapes laid over it.
   Each group of changes goes to Excel on its own, so one refused setting doesn't stop the rest. */
/* global Office, Excel, CurBridge */
(function () {
  'use strict';
  const B = CurBridge, C = B.C;
  const PREFS = 'chartCurator.excel.prefs.v2';
  const REG = 'chartCurator';               // per-workbook record, in the workbook's own settings
  const HELPER_SHEET = 'Curator data';
  /** @returns {any} */
  const $ = (id) => document.getElementById(id);
  const api = (v) => { try { return Office.context.requirements.isSetSupported('ExcelApi', v); } catch (e) { return false; } };

  /* ---------- state ---------- */
  let prefs = loadPrefs();
  let cur = null;          // { id, sheet, name, desc, type, s, t }
  function loadPrefs() { try { return JSON.parse(localStorage.getItem(PREFS) || '{}'); } catch (e) { return {}; } }
  function savePrefs() { try { localStorage.setItem(PREFS, JSON.stringify(prefs)); } catch (e) { /* private mode */ } }
  function reg() {
    let r = null;
    try { r = Office.context.document.settings.get(REG); } catch (e) { /* no settings */ }
    return r && r.charts ? r : { charts: {}, nextCol: 0, nextTag: 1 };
  }
  function saveReg(r) {
    try { Office.context.document.settings.set(REG, r); Office.context.document.settings.saveAsync(); } catch (e) { /* kept for this session only */ }
  }
  function regOf(id) { const r = reg(); return r.charts[id] || null; }
  function putReg(id, entry) {
    const r = reg();
    const e = r.charts[id] || { tag: r.nextTag++ };
    r.charts[id] = Object.assign(e, entry);
    saveReg(r);
    return r.charts[id];
  }

  function say(text, tone) { const el = $('msg'); el.textContent = text; el.dataset.tone = tone || ''; }

  /* ---------- Excel helpers ---------- */
  /** @param {Excel.RequestContext} context */
  async function attempt(context, fn) { try { const r = fn(); await context.sync(); return r; } catch (e) { return null; } }
  /** @param {Excel.RequestContext} context */
  async function step(context, warn, what, fn) {
    try { await fn(); await context.sync(); return true; } catch (e) { warn.push(what + (e && e.code ? ' (' + e.code + ')' : '')); return false; }
  }
  function splitAddress(a) {
    const m = String(a || '').match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
    return m ? { sheet: (m[1] || m[2]).replace(/''/g, "'"), range: m[3] } : null;
  }
  const quote = (sheet) => "'" + String(sheet).replace(/'/g, "''") + "'";
  const colName = (c) => { let s = ''; c += 1; while (c) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
  const cellName = (r, c) => '$' + colName(c) + '$' + (r + 1);
  // the j-th row name of a bubble chart built here, as a reference
  function namesCell(desc, j) {
    const at = splitAddress(desc.bubble.namesAddr), m = /^\$?([A-Z]+)\$?(\d+)/.exec(at.range.split(':')[0]);
    const tr = desc.reg && desc.reg.transposed;
    const c = m[1].split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 + (tr ? j : 0), r = +m[2] - 1 + (tr ? 0 : j);
    return quote(at.sheet) + '!' + cellName(r, c);
  }

  /** @param {Excel.RequestContext} context */
  async function helperSheet(context) {
    const ws = context.workbook.worksheets.getItemOrNullObject(HELPER_SHEET);
    ws.load('isNullObject');
    await context.sync();
    if (!ws.isNullObject) return ws;
    const made = context.workbook.worksheets.add(HELPER_SHEET);
    made.visibility = 'Hidden';
    made.getRange('A1').values = [['Helper cells for Chart Curator charts. Keep this sheet: totals and waterfall bars read from it.']];
    await context.sync();
    return made;
  }
  // one block of columns per chart on the helper sheet
  function helperCol(id) {
    const r = reg();
    const e = r.charts[id] || (r.charts[id] = { tag: r.nextTag++ });
    if (e.col == null) { e.col = 1 + (r.nextCol || 0) * 6; r.nextCol = (r.nextCol || 0) + 1; saveReg(r); }
    return e.col;
  }

  /* ---------- read the chart ---------- */
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function readChart(context, chart) {
    chart.load('id,name,chartType,left,top,width,height');
    chart.worksheet.load('name');
    chart.title.load('visible,text');
    chart.series.load('items/name,items/chartType,items/axisGroup,items/hasDataLabels');
    await context.sync();
    const entry = regOf(chart.id);
    const items = chart.series.items;
    const helperIdx = items.findIndex((x) => x.name === B.HELPER_TOTAL);
    const own = items.filter((x) => x.name !== B.HELPER_TOTAL);
    const desc = {
      id: chart.id, name: chart.name, sheet: chart.worksheet.name, chartType: chart.chartType,
      left: chart.left, top: chart.top, width: chart.width, height: chart.height,
      title: { visible: chart.title.visible, text: chart.title.text }, reg: entry, helperIdx,
      series: own.map((s) => ({ name: s.name, chartType: s.chartType, axisGroup: s.axisGroup, hasDataLabels: s.hasDataLabels }))
    };
    if (entry && entry.kind === 'waterfall' && entry.src) {
      // a waterfall built here: read its table again, so the bars follow the numbers
      const at = splitAddress(entry.src);
      const rg = at && await attempt(context, () => { const r = context.workbook.worksheets.getItem(at.sheet).getRange(at.range); r.load('text'); return r; });
      const t = rg && C.parse(rg.text, { raw: true, transpose: !!entry.transposed });
      if (t && !t.error) {
        desc.categories = t.categories;
        desc.series = [{ name: t.series[0].name, chartType: 'ColumnStacked', values: t.series[0].values, formats: t.series[0].pct ? ['0%'] : [t.decimals ? '0.' + '0'.repeat(t.decimals) : '0'] }];
        desc.chartType = 'ColumnStacked';
        return { desc, items: own };
      }
    }
    if (own.length === 1 && B.excelKind(own[0].chartType || chart.chartType) === 'bubble' && api('1.12')) {
      // a chart of bubbles: X, Y and size, and the row names when the panel built it
      const d = await attempt(context, () => [Excel.ChartSeriesDimension.xvalues, Excel.ChartSeriesDimension.yvalues, Excel.ChartSeriesDimension.bubbleSizes].map((k) => own[0].getDimensionValues(k)));
      if (d) {
        let names = null;
        const at = entry && entry.namesAddr && splitAddress(entry.namesAddr);
        if (at) { const rg = await attempt(context, () => { const r = context.workbook.worksheets.getItem(at.sheet).getRange(at.range); r.load('text'); return r; }); if (rg) names = [].concat.apply([], rg.text); }
        desc.bubble = { x: d[0].value, y: d[1].value, z: d[2].value, names, namesAddr: entry && entry.namesAddr, xName: entry && entry.xName, yName: entry && entry.yName, zName: entry && entry.zName };
        return { desc, items: own };
      }
    }
    if (api('1.12')) {
      const vals = await attempt(context, () => own.map((s) => s.getDimensionValues(Excel.ChartSeriesDimension.values)));
      if (vals) vals.forEach((r, i) => { desc.series[i].values = r.value; });
      // a sorted chart reads a copy on the hidden sheet: the numbers come from your own cells, in their own order
      if (entry && Array.isArray(entry.valSrc)) {
        for (let i = 0; i < own.length; i++) {
          const at = splitAddress(entry.valSrc[i]);
          const rg = at && await attempt(context, () => { const r = context.workbook.worksheets.getItem(at.sheet).getRange(at.range); r.load('values'); return r; });
          if (rg) desc.series[i].values = [].concat.apply([], rg.values);
        }
      }
      const cats = own[0] ? await attempt(context, () => own[0].getDimensionValues(Excel.ChartSeriesDimension.categories)) : null;
      if (cats) desc.categories = cats.value;
    }
    if (api('1.15') && own[0]) {
      // the label cells as they show (dates as typed, not serial numbers); once relabelled, the original cells
      const src = entry && entry.catSrc ? { value: entry.catSrc } : await attempt(context, () => own[0].getDimensionDataSourceString(Excel.ChartSeriesDimension.categories));
      const at = src && splitAddress(src.value);
      const rg = at && await attempt(context, () => { const r = context.workbook.worksheets.getItem(at.sheet).getRange(at.range); r.load('text'); return r; });
      const shown = rg && Array.isArray(rg.text) ? [].concat.apply([], rg.text) : [];
      if (shown.length) { desc.categories = shown; desc.catAddr = src.value; }
      desc.valAddrs = [];
      for (let i = 0; i < own.length; i++) {
        const src = entry && Array.isArray(entry.valSrc) && entry.valSrc[i] ? { value: entry.valSrc[i] } : await attempt(context, () => own[i].getDimensionDataSourceString(Excel.ChartSeriesDimension.values));
        const at = src && splitAddress(src.value);
        if (!at) continue;
        desc.valAddrs[i] = src.value;
        const rg = await attempt(context, () => { const r = context.workbook.worksheets.getItem(at.sheet).getRange(at.range); r.load('numberFormat'); return r; });
        if (rg) desc.series[i].formats = [].concat.apply([], rg.numberFormat);
      }
    }
    return { desc, items: own };
  }

  /* ---------- write the chart ---------- */
  /** @param {Excel.ChartFont} f */
  function font(f, spec) {
    if (!spec) return;
    if (spec.name) f.name = spec.name;
    if (spec.size) f.size = spec.size;
    if (spec.colour) f.color = B.css(spec.colour);
    if (spec.bold != null) f.bold = spec.bold;
  }
  const auto = (v) => (v == null || !isFinite(v) ? '' : v);   // '' puts an axis bound back to automatic
  const TEXT = { name: C.STYLE.font, size: C.STYLE.size, colour: C.STYLE.text };

  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart @param {Excel.ChartSeries[]} items */
  async function applyPlan(context, chart, items, desc, p) {
    const warn = [];
    if (!p.type) {
      await step(context, warn, 'chart text', () => font(chart.format.font, TEXT));
      return warn;
    }
    // chart type: the horizontal switch, 100% areas, a series turned into a line, stacking the bars
    if (p.target && p.target !== desc.chartType && p.type !== 'combo') await step(context, warn, 'chart type', () => { chart.chartType = p.target; });
    if (p.type === 'combo') {
      if (items.some((s, i) => p.series[i].kind === 'bar' && s.chartType !== p.target)) await step(context, warn, 'bar type', () => { chart.chartType = p.target; });
      await step(context, warn, 'lines in the combo', () => items.forEach((s, i) => { const q = p.series[i]; if (q.kind === 'line') s.chartType = 'Line'; s.axisGroup = q.axisGroup; }));
    }
    await step(context, warn, 'chart frame', () => {
      font(chart.format.font, p.chart.font);
      chart.format.fill.clear();
      chart.format.border.lineStyle = 'None';
      if (p.size) { chart.width = p.size.width; chart.height = p.size.height; }
    });
    await step(context, warn, 'plot area', () => { chart.plotArea.format.fill.clear(); chart.plotArea.format.border.lineStyle = 'None'; });
    await step(context, warn, 'title', () => {
      chart.title.visible = !!p.title;
      if (p.title) { chart.title.text = p.title.text; font(chart.title.format.font, p.title.font); }
    });
    await step(context, warn, 'legend', () => {
      chart.legend.visible = p.legend.visible;
      if (p.legend.visible) { chart.legend.position = p.legend.position; font(chart.legend.format.font, TEXT); chart.legend.format.fill.clear(); }
    });
    if (p.valueAxis) await step(context, warn, 'value axis', () => writeValueAxis(chart.axes.valueAxis, p.valueAxis));
    if (p.valueAxis2) await step(context, warn, 'right axis', () => writeValueAxis(chart.axes.getItem('Value', 'Secondary'), p.valueAxis2));
    if (p.categoryAxis) await step(context, warn, 'category axis', () => writeCategoryAxis(chart.axes.categoryAxis, p.categoryAxis));
    if (p.xAxis) await step(context, warn, 'across axis', () => {
      const ax = chart.axes.categoryAxis, v = p.valueAxis;
      ax.visible = p.xAxis.visible; ax.numberFormat = p.xAxis.numberFormat; ax.format.line.color = '#' + C.STYLE.axisLine; ax.majorTickMark = 'None';
      font(ax.format.font, TEXT);
      [[ax, p.xAxis.title], [chart.axes.valueAxis, v && v.title]].forEach(([a, tt]) => { a.title.visible = !!tt; if (tt) { a.title.text = tt; font(a.title.format.font, TEXT); } });
    });
    if (p.waterfall) await writeWaterfall(context, chart, items, desc, p, warn);
    else {
      for (let i = 0; i < items.length; i++) {
        const q = p.series[i], s = items[i];
        await step(context, warn, 'colours on "' + q.name + '"', () => writeSeries(s, q));
        await step(context, warn, 'labels on "' + q.name + '"', () => writeLabels(s, q));
        if (q.labels.show && q.labels.position) await step(context, warn, 'label position on "' + q.name + '"', () => { s.dataLabels.position = q.labels.position; });
        if (q.bubbleScale) await step(context, warn, 'bubble size', () => { s.bubbleScale = q.bubbleScale; });
        if (q.points || q.labels.pointInk || q.labels.hide) {
          s.points.load('items');
          await context.sync();
          await step(context, warn, 'bar and label colours on "' + q.name + '"', () => s.points.items.forEach((pt, j) => {
            if (q.points && q.points[j]) pt.format.fill.setSolidColor(B.css(q.points[j]));
            if (q.labels.show && q.labels.hide && q.labels.hide.includes(j)) pt.hasDataLabel = false;
            else if (q.labels.show && q.labels.pointInk && q.labels.pointInk[j]) pt.dataLabel.format.font.color = B.css(q.labels.pointInk[j]);
          }));
          if (q.labels.show && q.labels.pointPos) await step(context, warn, 'bubble label places', () => s.points.items.forEach((pt, j) => {
            if (!q.labels.pointPos[j]) return;
            pt.dataLabel.position = q.labels.pointPos[j];
            if (q.labels.names) pt.dataLabel.formula = '=' + namesCell(desc, j);
          }));
        }
      }
    }
    await writeTotals(context, chart, desc, p, warn);
    if (!p.waterfall && p.categoryAxis) await writeSorted(context, items, desc, p, warn);
    if (!p.waterfall && p.categoryAxis) await writeCatLabels(context, chart, items, desc, p, warn);
    if (p.series.some((q) => q.labels.moveOut)) await writeMovedLabels(context, chart, items, p, warn);
    if (p.ends) await writeEnds(context, items, p, warn);
    return warn;
  }

  /** @param {Excel.ChartAxis} ax */
  function writeValueAxis(ax, v) {
    ax.visible = v.visible;
    ax.majorGridlines.visible = !!v.gridlines;
    if (v.gridlines) { ax.majorGridlines.format.line.color = B.css(v.gridlines.colour); ax.majorGridlines.format.line.weight = v.gridlines.weight; }
    ax.minimum = auto(v.min); ax.maximum = auto(v.max); ax.majorUnit = auto(v.major);
    ax.numberFormat = v.numberFormat;
    ax.format.line.lineStyle = 'None';
    ax.majorTickMark = 'None';
    font(ax.format.font, TEXT);
  }
  /** @param {Excel.ChartAxis} ax */
  function writeCategoryAxis(ax, c) {
    ax.format.line.lineStyle = 'Continuous';
    ax.format.line.color = B.css(c.line.colour);
    ax.format.line.weight = c.line.weight;
    ax.majorTickMark = 'None';
    ax.majorGridlines.visible = false;
    ax.reversePlotOrder = !!c.reverse;
    ax.position = c.reverse ? 'Maximum' : 'Automatic';   // reversed bars keep the value axis at the bottom
    ax.tickLabelPosition = c.labels ? 'NextToAxis' : 'None';
    if (c.labels) { ax.tickLabelSpacing = c.skip || 1; ax.textOrientation = c.rot || 0; }
    if (c.numberFormat) ax.numberFormat = c.numberFormat;
    font(ax.format.font, TEXT);
  }
  /** @param {Excel.ChartSeries} s */
  function writeSeries(s, q) {
    if (q.fill) s.format.fill.setSolidColor(B.css(q.fill));
    if (q.outline) { s.format.line.lineStyle = 'Continuous'; s.format.line.color = B.css(q.outline.colour); s.format.line.weight = q.outline.weight; }
    if (q.gapWidth != null) s.gapWidth = q.gapWidth;
    if (q.overlap != null) s.overlap = q.overlap;
    if (q.line) {
      s.format.line.lineStyle = 'Continuous';
      if (q.line.colour) s.format.line.color = B.css(q.line.colour);
      s.format.line.weight = q.line.weight;
    }
    if (q.marker) {
      s.markerStyle = q.marker.style;
      if (q.marker.size) s.markerSize = q.marker.size;
      if (q.marker.background) s.markerBackgroundColor = B.css(q.marker.background);
      if (q.marker.foreground) s.markerForegroundColor = B.css(q.marker.foreground);
    }
  }
  /** @param {Excel.ChartSeries} s */
  function writeLabels(s, q) {
    s.hasDataLabels = q.labels.show;
    if (!q.labels.show) return;
    const d = s.dataLabels;
    d.showValue = true; d.showSeriesName = false; d.showCategoryName = false; d.showLegendKey = false;
    if (q.kind === 'pie') d.showPercentage = false;
    if (q.kind === 'bubble') d.showBubbleSize = false;
    d.numberFormat = q.labels.numberFormat;
    font(d.format.font, { name: C.STYLE.font, size: C.STYLE.size, colour: q.labels.ink || C.STYLE.text, bold: false });
  }

  // totals above the stacks: a hidden line series fed from the helper sheet, bold labels on top
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function writeTotals(context, chart, desc, p, warn) {
    const has = desc.helperIdx >= 0;
    if (!p.totals) {
      if (has) await step(context, warn, 'removing totals', () => { chart.series.getItemAt(desc.helperIdx).delete(); });
      return;
    }
    const col = helperCol(desc.id);
    const ws = await helperSheet(context);
    const n = p.totals.values.length;
    const rg = ws.getRangeByIndexes(1, col, n, 1);
    await step(context, warn, 'totals helper cells', () => { rg.values = p.totals.values.map((v) => [v == null ? '' : v]); });
    let tot = has ? chart.series.getItemAt(desc.helperIdx) : null;
    if (!tot) {
      const ok = await step(context, warn, 'totals series', () => { tot = chart.series.add(B.HELPER_TOTAL); tot.setValues(rg); });
      if (!ok) return;
    }
    const sideways = !!p.totals.horizontal;
    await step(context, warn, 'totals labels', () => {
      if (sideways) {
        // one more stacked bar, see-through, its number at its base: just past the end of each stack
        tot.chartType = p.totals.barType;
        tot.format.fill.clear();
        tot.format.line.lineStyle = 'None';
      } else {
        // a line with no line and no markers, its number above each stack
        tot.chartType = 'Line';
        tot.format.line.lineStyle = 'None';
        tot.markerStyle = 'None';
      }
      tot.hasDataLabels = true;
      const d = tot.dataLabels;
      d.showValue = true; d.showSeriesName = false; d.showCategoryName = false; d.showLegendKey = false;
      d.position = sideways ? 'InsideBase' : 'Top';
      d.numberFormat = p.totals.numberFormat;
      d.textOrientation = p.totals.rot ? 90 : 0;
      font(d.format.font, { name: C.STYLE.font, size: C.STYLE.size, colour: C.STYLE.text, bold: true });
    });
    if (api('1.14') && p.legend.visible) await step(context, warn, 'hiding the totals in the legend', async () => {
      chart.series.load('items/name');
      await context.sync();
      const k = chart.series.items.findIndex((x) => x.name === B.HELPER_TOTAL);
      if (k >= 0) chart.legend.legendEntries.getItemAt(k).visible = false;
    });
  }

  // largest first: the numbers in sorted order on the hidden sheet, the chart pointed at them; your cells stay as they are
  /** @param {Excel.RequestContext} context @param {Excel.ChartSeries[]} items */
  async function writeSorted(context, items, desc, p, warn) {
    const e = regOf(desc.id) || {};
    if (!p.sorted) {
      if (!Array.isArray(e.valSrc)) return;
      const ok = await step(context, warn, 'numbers back to your cells', () => items.forEach((s, i) => {
        const at = splitAddress(e.valSrc[i]);
        if (at) s.setValues(context.workbook.worksheets.getItem(at.sheet).getRange(at.range));
      }));
      if (ok) putReg(desc.id, { valSrc: null });
      return;
    }
    if (!Array.isArray(e.valSrc)) {
      if (!desc.valAddrs || !desc.valAddrs.length) { warn.push('sorting (this Excel can\u2019t say which cells hold the numbers)'); return; }
      putReg(desc.id, { valSrc: desc.valAddrs });
    }
    const col = helperCol(desc.id) + 1, n = p.sorted.values[0].length;
    const ws = await helperSheet(context);
    await step(context, warn, 'sorted copy', () => p.sorted.values.forEach((vals, i) => {
      const rg = ws.getRangeByIndexes(1, col + i, n, 1);
      rg.values = vals.map((v) => [v == null ? '' : v]);
      if (items[i]) items[i].setValues(rg);
    }));
  }

  // small labels moved outside: beside their bar (upright stacks) or above it (sideways), with Excel's leader line back
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart @param {Excel.ChartSeries[]} items */
  async function writeMovedLabels(context, chart, items, p, warn) {
    await step(context, warn, 'moving small labels outside', async () => {
      chart.plotArea.load('insideLeft,insideTop,insideWidth,insideHeight');
      const moves = [];
      items.forEach((s, i) => { const q = p.series[i]; if (q.labels.moveOut) { s.points.load('items'); moves.push([s, q]); } });
      await context.sync();
      const dls = [];
      moves.forEach(([s, q]) => {
        s.showLeaderLines = true;
        q.labels.moveOut.forEach((c) => { const pt = s.points.items[c]; if (!pt) return; pt.hasDataLabel = true; const d = pt.dataLabel; d.format.font.color = '#000000'; d.load('left,top,width,height'); dls.push({ d, c }); });
      });
      await context.sync();
      const pa = chart.plotArea, n = p.m.categories.length, sideways = C.horizOf(p.coreType, p.s);
      const band = (sideways ? pa.insideHeight : pa.insideWidth) / n, bw = band / (1 + C.gapOf(p.s) / 100);
      const byCat = {};
      dls.forEach((x) => { (byCat[x.c] = byCat[x.c] || []).push(x); });
      Object.keys(byCat).forEach((c) => {
        const list = byCat[c];
        if (!sideways) {
          const left = pa.insideLeft + (+c + 0.5) * band + bw / 2 + 6;
          const ys = list.map((x) => x.d.top + x.d.height / 2), h = Math.max(...list.map((x) => x.d.height));
          const to = C.spreadY(ys, h * 1.05, pa.insideTop, pa.insideTop + pa.insideHeight);
          list.forEach((x, k) => { x.d.left = left; x.d.top = to[k] - x.d.height / 2; });
        } else {
          const top = pa.insideTop + (+c + 0.5) * band - bw / 2 - 2;
          const xs = list.map((x) => x.d.left + x.d.width / 2), w = Math.max(...list.map((x) => x.d.width));
          const to = C.spreadY(xs, w * 1.1, pa.insideLeft, pa.insideLeft + pa.insideWidth);
          list.forEach((x, k) => { x.d.top = top - x.d.height; x.d.left = to[k] - x.d.width / 2; });
        }
      });
      if (api('1.19')) moves.forEach(([s]) => { const l = s.dataLabels.leaderLines.format.line; l.color = '#' + C.NOTE.line; l.weight = C.NOTE.pt; });
    });
  }

  // dates in another style: the labels go into the helper sheet as text and every series reads its categories from there.
  // The chart's own label cells are remembered, so "As in the cells" points it back at them.
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart @param {Excel.ChartSeries[]} items */
  async function writeCatLabels(context, chart, items, desc, p, warn) {
    const e = regOf(desc.id) || {};
    if (!p.catLabels) {
      const at = e.catSrc && splitAddress(e.catSrc);
      if (!at) return;
      const ok = await step(context, warn, 'labels back to your cells', () => {
        const rg = context.workbook.worksheets.getItem(at.sheet).getRange(at.range);
        items.forEach((s) => s.setXAxisValues(rg));
      });
      if (ok) putReg(desc.id, { catSrc: null });
      return;
    }
    if (!e.catSrc && desc.catAddr) putReg(desc.id, { catSrc: desc.catAddr });
    if (!e.catSrc && !desc.catAddr) { warn.push('date labels (this Excel can\u2019t say which cells hold them)'); return; }
    const col = helperCol(desc.id) + 5;
    const ws = await helperSheet(context);
    const rg = ws.getRangeByIndexes(1, col, p.catLabels.length, 1);
    await step(context, warn, 'date labels', () => {
      ws.getRangeByIndexes(0, col, 1, 1).values = [['Labels']];
      rg.numberFormat = p.catLabels.map(() => ['@']);
      rg.values = p.catLabels.map((c) => [c]);
      items.forEach((s) => s.setXAxisValues(rg));
    });
  }

  // waterfall: Base (no fill), Change (coloured bars, labels linked to helper text), Below zero (bars that cross zero)
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart @param {Excel.ChartSeries[]} items */
  async function writeWaterfall(context, chart, items, desc, p, warn) {
    const w = p.waterfall, n = w.categories.length, col = helperCol(desc.id);
    const ws = await helperSheet(context);
    const blank = (v) => (v == null ? '' : v);
    await step(context, warn, 'waterfall helper cells', () => {
      ws.getRangeByIndexes(0, col, 1, 5).values = [['Category', 'Base', 'Change', 'Below zero', 'Label']];
      ws.getRangeByIndexes(1, col + 4, n, 1).numberFormat = w.categories.map(() => ['@']);
      ws.getRangeByIndexes(1, col, n, 5).values = w.categories.map((c, i) => [c, blank(w.base[i]), blank(w.bar[i]), blank(w.below[i]), w.text[i]]);
    });
    const [base, bar, below] = items;
    if (!base || !bar) { warn.push('waterfall bars (the chart lost its helper series)'); return; }
    await step(context, warn, 'waterfall bars', () => {
      chart.legend.visible = false;
      items.forEach((s) => { s.gapWidth = C.gapOf(p.s); s.overlap = 100; s.hasDataLabels = false; });
      base.format.fill.clear(); base.format.line.lineStyle = 'None';
      [bar, below].forEach((s) => { if (s) { s.format.line.lineStyle = 'Continuous'; s.format.line.color = '#FFFFFF'; s.format.line.weight = C.STYLE.outlinePt; } });
      if (w.zoom && w.zoom.min != null) chart.axes.valueAxis.minimum = w.zoom.min;
    });
    [bar, below].forEach((s) => s && s.points.load('items'));
    await context.sync();
    await step(context, warn, 'waterfall colours and labels', () => {
      bar.hasDataLabels = !!p.s.labels;
      if (p.s.labels) font(bar.dataLabels.format.font, TEXT);
      bar.points.items.forEach((pt, i) => {
        pt.format.fill.setSolidColor(B.css(w.colours[i]));
        if (p.s.labels) {
          pt.dataLabel.formula = '=' + quote(HELPER_SHEET) + '!' + cellName(1 + i, col + 4);
          pt.dataLabel.format.font.color = B.css(w.inks[i]);
        }
      });
      if (below) below.points.items.forEach((pt, i) => pt.format.fill.setSolidColor(B.css(w.colours[i])));
    });
  }

  // a line chart's names at the end of each line, in its own colour, spread so none overlap
  /** @param {Excel.RequestContext} context @param {Excel.ChartSeries[]} items */
  async function writeEnds(context, items, p, warn) {
    const dls = [];
    await step(context, warn, 'end-of-line names', async () => {
      items.forEach((s) => s.points.load('items'));
      await context.sync();
      p.ends.forEach((e) => {
        const vals = p.t.series[e.i].values;
        let k = vals.length - 1; while (k > 0 && vals[k] == null) k--;
        const pt = items[e.i].points.items[k];
        if (!pt) return;
        pt.hasDataLabel = true;
        const d = pt.dataLabel;
        d.showSeriesName = true; d.showValue = e.withValue; d.showCategoryName = false; d.showLegendKey = false;
        d.position = 'Right';
        d.format.font.color = B.css(e.ink);
        dls.push(d);
      });
    });
    if (dls.length > 1) await step(context, warn, 'spacing the end names', async () => {
      dls.forEach((d) => d.load('top,height'));
      await context.sync();
      const ys = dls.map((d) => d.top + d.height / 2), gap = Math.max(...dls.map((d) => d.height)) * 1.05;
      const to = C.spreadY(ys, gap, Math.min(...ys) - gap * dls.length, Math.max(...ys) + gap * dls.length);
      dls.forEach((d, i) => { if (Math.abs(to[i] - ys[i]) > 0.5) d.top = to[i] - d.height / 2; });
    });
  }

  /* ---------- shapes over the chart ---------- */
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function writeOverlays(context, chart, desc, p, warn) {
    const e = putReg(desc.id, {});
    const pre = 'CC' + e.tag + ' ';
    const ws = chart.worksheet;
    ws.shapes.load('items/name,items/left,items/top,items/width,items/height');
    chart.load('left,top,width,height');
    chart.plotArea.load('insideLeft,insideTop,insideWidth,insideHeight');
    const va = p.coreType !== 'doughnut' ? chart.axes.valueAxis : null;
    if (va) va.load('minimum,maximum');
    await context.sync();
    const ch = { left: chart.left, top: chart.top, width: chart.width, height: chart.height };
    // keep what was moved by hand: the highlight box and the notes stay where they were dragged
    const mine = ws.shapes.items.filter((x) => x.name.indexOf(pre) === 0);
    mine.forEach((x) => {
      const nm = x.name.slice(pre.length);
      if (nm === 'Highlight box' && p.s.highlight3 && !p.s.boxReset) p.s.box = { x: (x.left - ch.left) / ch.width, y: (x.top - ch.top) / ch.height, w: x.width / ch.width, h: x.height / ch.height };
      const mm = /^Note (\d+)$/.exec(nm), n = mm && p.s.notes && p.s.notes[+mm[1] - 1];
      if (n && !n.reset) { n.nx = (x.left + x.width / 2 - ch.left) / ch.width; n.ny = (x.top + x.height / 2 - ch.top) / ch.height; }
    });
    delete p.s.boxReset;
    (p.s.notes || []).forEach((n) => { delete n.reset; });
    if (mine.length) await step(context, warn, 'clearing old shapes', () => mine.forEach((x) => x.delete()));
    const geo = {
      chart: ch,
      plot: { l: ch.left + chart.plotArea.insideLeft, t: ch.top + chart.plotArea.insideTop, w: chart.plotArea.insideWidth, h: chart.plotArea.insideHeight },
      lo: va ? +va.minimum : 0, hi: va ? +va.maximum : 1
    };
    const list = B.overlays(p, geo);
    if (!list.length) return 0;
    await step(context, warn, 'CAGR, notes, highlight and source shapes', () => {
      const backs = [];
      list.forEach((o) => {
        let sh;
        if (o.kind === 'line') {
          sh = ws.shapes.addLine(o.x1, o.y1, o.x2, o.y2, 'Straight');
          sh.lineFormat.color = B.css(o.colour); sh.lineFormat.weight = o.weight;
          if (o.arrow) { sh.line.endArrowheadStyle = 'Triangle'; sh.line.endArrowheadLength = 'Short'; sh.line.endArrowheadWidth = 'Narrow'; }
        } else if (o.kind === 'rect') {
          sh = ws.shapes.addGeometricShape('Rectangle');
          sh.left = o.left; sh.top = o.top; sh.width = o.width; sh.height = o.height;
          sh.fill.setSolidColor(B.css(o.fill));
          if (o.border) { sh.lineFormat.color = B.css(o.border.colour); sh.lineFormat.weight = o.border.weight; if (o.border.dash) sh.lineFormat.dashStyle = o.border.dash; }
          else sh.lineFormat.visible = false;
          backs.push([o.back, sh]);
        } else {
          const text = o.paras.map((pa) => pa.map((r) => r[0]).join('')).join('\n');
          sh = ws.shapes.addTextBox(text);
          sh.left = o.left; sh.top = o.top; sh.width = o.width; sh.height = o.height;
          const tf = sh.textFrame;
          tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0;
          tf.autoSizeSetting = 'AutoSizeNone';
          tf.horizontalAlignment = o.align || 'Left';
          tf.verticalAlignment = 'Middle';
          const f = o.font || {};
          tf.textRange.font.name = f.name || C.STYLE.font; tf.textRange.font.size = f.size || C.STYLE.size;
          tf.textRange.font.color = '#000000'; tf.textRange.font.italic = !!f.italic;
          let at = 0;
          o.paras.forEach((pa) => { pa.forEach((r) => { if (r[1] && r[0].length) tf.textRange.getSubstring(at, r[0].length).font.bold = true; at += r[0].length; }); at += 1; });
          if (o.fill) sh.fill.setSolidColor(B.css(o.fill)); else sh.fill.clear();
          if (o.border) { sh.lineFormat.color = B.css(o.border.colour); sh.lineFormat.weight = o.border.weight; } else sh.lineFormat.visible = false;
        }
        sh.name = pre + o.name;
      });
      // highlight shapes go behind the chart: the box first, then the panel behind it
      backs.sort((a, b) => a[0] - b[0]).forEach((x) => x[1].setZOrder('SendToBack'));
    });
    return list.length;
  }

  /* ---------- one restyle ---------- */
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function restyle(context, chart, sGiven) {
    const { desc, items } = await readChart(context, chart);
    const st = B.settings(desc, sGiven || (desc.reg && desc.reg.s), prefs);
    const p = B.plan(desc, st.s);
    const warn = await applyPlan(context, chart, items, desc, p);
    st.s.sizeSet = false;   // a size picked in the panel is applied once; after that the chart's own size counts
    let shapes = 0;
    if (p.type) {
      try { shapes = await writeOverlays(context, chart, desc, p, warn); } catch (e) { warn.push('shapes (' + (e.code || e.message) + ')'); }
    }
    putReg(desc.id, { s: st.s });
    if (cur && cur.id === desc.id) cur.s = st.s;
    return { desc, p, warn, shapes, st };
  }

  // the admission ticket, printed by Restyle and Insert (not by live redraws): the stub tears off after a few seconds, or on a click
  let tkTimers = [];
  function ticket(name, no) {
    const slot = $('ticketSlot');
    if (!slot) return;
    tkTimers.forEach(clearTimeout); tkTimers = [];
    const d = new Date(), date = d.getDate() + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][d.getMonth()] + ' ' + d.getFullYear();
    const mk = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
    const b = mk('button', 'ticket in'); b.type = 'button'; b.setAttribute('aria-label', 'Restyled ' + name + '. Dismiss');
    const body = mk('span', 'tk-body'), main = mk('span', 'tk-main'), stub = mk('span', 'tk-stub'), foot = mk('span', 'tk-foot');
    main.append(mk('span', 'tk-kick', 'The Chart Curator'), mk('span', 'tk-admit', 'Admit one chart'), mk('span', 'tk-ex', name), foot);
    foot.append(mk('span', '', 'No. ' + String(no || 1).padStart(4, '0')), mk('span', '', date));
    stub.append(mk('b', '', 'House style'), mk('span', '', 'in Excel'));
    body.append(main, stub); b.append(body);
    const away = () => { b.classList.add('torn'); tkTimers.push(setTimeout(() => { b.classList.add('gone'); tkTimers.push(setTimeout(() => b.remove(), 360)); }, 700)); };
    b.addEventListener('click', away);
    slot.replaceChildren(b);
    tkTimers.push(setTimeout(away, 4200));
  }

  function report(r, withTicket) {
    const t = r.p.type ? 'Restyled ' + r.desc.name + ' as a ' + String(C.TYPES[r.p.coreType] || r.p.type).toLowerCase() + ' chart.' : 'Restyled the text on ' + r.desc.name + '. Its chart type has no house style yet.';
    const extra = r.warn.length ? ' Excel refused: ' + r.warn.join('; ') + '.' : '';
    const notes = r.p.notes && r.p.notes.length ? ' ' + r.p.notes.join(' ') : '';
    say(t + extra + notes, r.warn.length ? 'warn' : 'ok');
    if (withTicket && !r.warn.length) { const g = regOf(r.desc.id); ticket(r.desc.name, g && g.tag); }
  }

  const OLD = 'This Excel is too old for the panel. It needs Microsoft 365 or Excel 2021 or later.';
  let busyNow = false, again = false;
  function busy(on) {
    busyNow = on;
    document.body.classList.toggle('busy', on);
    $('restyle').disabled = on; $('insert').disabled = on;
  }

  async function onRestyle() {
    if (!api('1.9')) return say(OLD, 'warn');
    if (busyNow) return;
    busy(true);
    try {
      await Excel.run(async (context) => {
        const chart = context.workbook.getActiveChartOrNullObject();
        chart.load('isNullObject');
        await context.sync();
        const target = !chart.isNullObject ? chart : cur ? context.workbook.worksheets.getItem(cur.sheet).charts.getItem(cur.name) : null;
        if (!target) return say('Click a chart in the sheet first, then press Restyle.', 'warn');
        report(await restyle(context, target, null), true);
        await select(context, target);
      });
    } catch (e) { say('Excel stopped the restyle: ' + (e.message || e), 'warn'); }
    busy(false);
  }

  // a setting changed in the panel: keep it on this chart and redraw the chart
  let timer = null;
  function changed(key) {
    if (!cur) return;
    if (B.PREF_KEYS.includes(key)) { prefs[key] = cur.s[key]; savePrefs(); }
    putReg(cur.id, { s: cur.s });
    clearTimeout(timer);
    timer = setTimeout(applyCurrent, 350);
    render();
  }
  async function applyCurrent() {
    if (!cur) return;
    if (busyNow) { again = true; return; }
    busy(true);
    try {
      await Excel.run(async (context) => {
        const chart = context.workbook.worksheets.getItem(cur.sheet).charts.getItem(cur.name);
        report(await restyle(context, chart, cur.s));
      });
    } catch (e) { say('Excel stopped the change: ' + (e.message || e), 'warn'); }
    busy(false);
    if (again) { again = false; applyCurrent(); }
  }

  /* ---------- new charts ---------- */
  async function onInsert() {
    if (!api('1.9')) return say(OLD, 'warn');
    if (busyNow) return;
    busy(true);
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load('address,left,top,width,rowCount,columnCount,text');
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        await context.sync();
        if (range.rowCount < 2 || range.columnCount < 2) return say('Select a table first: labels in the first row and column, numbers in the rest.', 'warn');
        const t = C.parse(range.text, { raw: true });
        if (t.error) return say(t.error, 'warn');
        let type = $('newType').value;
        if (type === 'best') type = (C.suggest(t).options[0] || { type: 'column' }).type;
        const [w, h] = B.sizePt($('newSize').value);
        let chart;
        const extra = {};
        if (type === 'waterfall') {
          const tmp = 'new' + Date.now();
          const col = helperCol(tmp);
          const hs = await helperSheet(context);
          const n = t.categories.length;
          const wf = B.waterfall(t, C.defaults(t, 'waterfall'));
          const blank = (v) => (v == null ? '' : v);
          hs.getRangeByIndexes(0, col, 1, 4).values = [['Category', 'Base', 'Change', 'Below zero']];
          hs.getRangeByIndexes(1, col, n, 4).values = wf.categories.map((c, i) => [c, blank(wf.base[i]), blank(wf.bar[i]), blank(wf.below[i])]);
          chart = sheet.charts.add('ColumnStacked', hs.getRangeByIndexes(0, col, n + 1, 4), 'Columns');
          chart.load('id');
          await context.sync();
          const r = reg();
          r.charts[chart.id] = Object.assign(r.charts[tmp], { kind: 'waterfall', src: range.address, transposed: !!t.transposed });
          delete r.charts[tmp];
          saveReg(r);
        } else if (type === 'bubble') {
          if (t.series.length < 3) return say('A bubble chart needs three number columns: across, up and bubble size.', 'warn');
          // one series: X, Y and size from the first three number columns (or rows), each row a bubble named by its label
          const n = t.categories.length, tr = !!t.transposed;
          const part = (k) => (tr ? range.getCell(1 + k, 1).getResizedRange(0, n - 1) : range.getCell(1, 1 + k).getResizedRange(n - 1, 0));
          const xs = part(0), ys = part(1), zs = part(2);
          const nm = tr ? range.getCell(0, 1).getResizedRange(0, n - 1) : range.getCell(1, 0).getResizedRange(n - 1, 0);
          nm.load('address');
          chart = sheet.charts.add('Bubble', ys, 'Columns');
          const s0 = chart.series.getItemAt(0);
          s0.setXAxisValues(xs); s0.setValues(ys); s0.setBubbleSizes(zs); s0.name = 'Bubbles';
          chart.load('id');
          await context.sync();
          putReg(chart.id, { namesAddr: nm.address, transposed: tr, xName: t.series[0].name, yName: t.series[1].name, zName: t.series[2].name });
        } else {
          chart = sheet.charts.add(B.NEW_TYPES[type] || 'ColumnClustered', range, t.transposed ? 'Rows' : 'Columns');
          if (type === 'combo') { const cd = C.comboDefault(t); extra.combo = {}; t.series.forEach((x, i) => { extra.combo[x.name] = cd[i]; }); }
        }
        chart.width = w; chart.height = h;
        chart.left = range.left + range.width + 18;
        chart.top = range.top;
        chart.activate();
        await context.sync();
        const s = Object.assign(C.defaults(t, type), extra);
        B.PREF_KEYS.forEach((k) => { if (prefs[k] != null) s[k] = prefs[k]; });
        s.width = w / B.PT_PER_CM; s.height = h / B.PT_PER_CM;
        report(await restyle(context, chart, s), true);
        await select(context, chart);
      });
    } catch (e) { say('Excel stopped the new chart: ' + (e.message || e), 'warn'); }
    busy(false);
  }

  /* ---------- what's selected ---------- */
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function select(context, chart) {
    const { desc } = await readChart(context, chart);
    const st = B.settings(desc, desc.reg && desc.reg.s, prefs);
    cur = { id: desc.id, sheet: desc.sheet, name: desc.name, desc, type: st.type, s: st.s, t: st.t };
    render();
  }
  let refreshing = false;
  async function refreshSelection() {
    if (refreshing || busyNow || !api('1.9')) return;
    refreshing = true;
    try {
      await Excel.run(async (context) => {
        const chart = context.workbook.getActiveChartOrNullObject();
        chart.load('isNullObject,id');
        const range = context.workbook.getSelectedRange();
        range.load('address,text');
        await context.sync();
        $('cells').textContent = range.address.split('!').pop();
        bestFit(range.text);
        if (!chart.isNullObject && (!cur || cur.id !== chart.id)) await select(context, chart);
      });
    } catch (e) { /* the selection can be mid-change; the next event refreshes it */ }
    refreshing = false;
  }
  function bestFit(text) {
    const o = $('newType').querySelector('option[value="best"]');
    let label = 'Best fit for the cells';
    try { const t = C.parse(text, { raw: true }); if (!t.error) { const b = C.suggest(t).options[0]; if (b) label = 'Best fit: ' + b.label.toLowerCase(); } } catch (e) { /* not a table */ }
    if (o) o.textContent = label;
  }
  async function watchSelection() {
    try {
      await Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.onSelectionChanged.add(refreshSelection);
        sheets.onActivated.add(refreshSelection);
        sheets.load('items');
        await context.sync();
        sheets.items.forEach((ws) => ws.charts.onActivated.add(refreshSelection));
        await context.sync();
      });
    } catch (e) { /* events are a nicety: the buttons still read the selection when pressed */ }
    window.addEventListener('focus', refreshSelection);
  }

  /* ---------- match another chart ---------- */
  /** @param {Excel.RequestContext} context @param {Excel.Chart} chart */
  async function readStyle(context, chart) {
    chart.load('name,chartType');
    chart.worksheet.load('name');
    chart.legend.load('visible,position');
    const va = chart.axes.valueAxis;
    va.load('visible');
    va.majorGridlines.load('visible');
    chart.series.load('items/name,items/chartType,items/hasDataLabels,items/gapWidth,items/markerStyle');
    await context.sync();
    const items = chart.series.items.filter((x) => x.name !== B.HELPER_TOTAL);
    const out = [];
    for (const s of items) {
      const kind = B.excelKind(s.chartType || chart.chartType);
      const r = { kind, labels: s.hasDataLabels, gap: kind === 'bar' ? s.gapWidth : null, marker: kind === 'line' ? s.markerStyle : null };
      const ln = await attempt(context, () => { s.format.line.load('color,weight'); return s.format.line; });
      if (ln) { r.line = ln.color; r.weight = ln.weight; }
      if (kind !== 'line' && api('1.16')) { const f = await attempt(context, () => s.format.fill.getSolidColor()); if (f && /^#?[0-9A-F]{6}$/i.test(f.value || '')) r.fill = f.value; }
      if (kind === 'line' && ln) r.fill = ln.color;
      if (s.hasDataLabels) { const d = await attempt(context, () => { s.dataLabels.load('numberFormat'); return s.dataLabels; }); if (d) r.numberFormat = d.numberFormat; }
      out.push(r);
    }
    return { name: chart.name, sheet: chart.worksheet.name, series: out, legend: { visible: chart.legend.visible, position: chart.legend.position }, axis: { visible: va.visible, gridlines: va.majorGridlines.visible } };
  }
  async function pickRef() {
    if (!cur) return;
    try {
      await Excel.run(async (context) => {
        const ref = await readStyle(context, context.workbook.worksheets.getItem(cur.sheet).charts.getItem(cur.name));
        prefs.ref = ref; savePrefs();
        say(ref.name + ' is now the reference. Click the chart to change and press Copy its look.', 'ok');
      });
    } catch (e) { say('Excel stopped reading that chart: ' + (e.message || e), 'warn'); }
    render();
  }
  function matchRef() {
    if (!cur || !prefs.ref) return;
    const r = B.referencePatch(prefs.ref, cur.desc, cur.s);
    Object.assign(cur.s, r.patch);
    changed('match');
    if (r.notes.length) setTimeout(() => say('Copied what could be read from ' + prefs.ref.name + '; ' + r.notes.join('; ') + '.', 'warn'), 1200);
  }

  /* ---------- the panel (panel.js draws the controls) ---------- */
  function render() { if (typeof window !== 'undefined' && window.CurPanel) window.CurPanel.render(cur); }

  if (typeof Office !== 'undefined' && Office.onReady) Office.onReady((info) => {
    if (window.CurPanel) window.CurPanel.bind({ changed, pickRef, matchRef, get ref() { return prefs.ref || null; }, get cur() { return cur; } });
    $('restyle').addEventListener('click', onRestyle);
    $('insert').addEventListener('click', onInsert);
    render();
    if (info.host !== Office.HostType.Excel) return say('Open this panel from Excel.', 'warn');
    if (!api('1.9')) say(OLD, 'warn');
    refreshSelection();
    watchSelection();
  });

  // for the tests
  if (typeof window !== 'undefined') window.__curator = { readChart, applyPlan, restyle, writeOverlays, onInsert, onRestyle, select, changed, pickRef, matchRef, readStyle, splitAddress, colName, cellName, get cur() { return cur; }, set cur(v) { cur = v; } };
})();
