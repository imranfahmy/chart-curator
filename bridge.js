/* Chart Curator for Excel: the bridge between an Excel chart and the Chart Curator's own rules (core.js).
   It turns what Excel says about a chart into the Curator's table and settings, asks core.js for the model,
   and returns plain data saying what to write back. No Office.js here, so Node tests can run it. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./core.js'));
  else root.CurBridge = factory(root.ChartCore);
})(this, function (C) {
  'use strict';

  const PT_PER_CM = 72 / 2.54;
  const FS = C.STYLE.size;                // the 10pt chart text, in points
  const HELPER_TOTAL = 'Stack total';     // name of the hidden series that carries totals above stacks
  const SIZES = { full: [30, 12], half: [14.5, 10], third: [9.5, 8], quarter: [14.5, 5.5] };
  // settings remembered across charts, as the Curator remembers them
  const PREF_KEYS = ['markers', 'lineWeight', 'legendPos', 'gap', 'axisMode', 'others', 'hiRest'];
  const POS = { outEnd: 'OutsideEnd', inEnd: 'InsideEnd', ctr: 'Center', inBase: 'InsideBase', t: 'Top', b: 'Bottom', r: 'Right', l: 'Left' };
  const INSIDE = { ctr: 1, inEnd: 1, inBase: 1 };
  // date formats Excel can write on a date axis (quarters and FY need text labels, so they stay as typed)
  const DATE_CODES = { 'mmm-yy': 'mmm-yy', 'mmm yyyy': 'mmm yyyy', 'mmmm yyyy': 'mmmm yyyy', 'mm/yyyy': 'mm/yyyy', 'd mmm yy': 'd mmm yy', 'dd/mm/yyyy': 'dd/mm/yyyy', yyyy: 'yyyy' };

  const css = (h) => '#' + String(h || '').replace(/^#/, '').toUpperCase();
  const num = (v) => (v === '' || v == null || (typeof v === 'string' && !v.trim()) || !isFinite(+v) ? null : +v);
  const isPctFmt = (f) => /%/.test(String(f || '').replace(/"[^"]*"/g, ''));

  /* ---------- what kind of Excel chart this is ---------- */
  function excelKind(t) {
    t = String(t || '');
    if (/^(Pie|PieExploded|Doughnut|DoughnutExploded)$/.test(t)) return 'pie';
    if (/^Line/.test(t)) return 'line';
    if (/^(Column|Bar)(Clustered|Stacked|Stacked100)$/.test(t)) return 'bar';
    if (/^Area/.test(t)) return 'area';
    if (/^XYScatter/.test(t)) return 'scatter';
    if (/^Bubble/.test(t)) return 'bubble';
    return 'other';
  }
  // the Curator's chart type for an Excel chart
  function curType(desc) {
    if (desc.reg && desc.reg.kind === 'waterfall') return 'waterfall';
    const ks = desc.series.map((x) => excelKind(x.chartType || desc.chartType));
    if (ks.includes('bubble')) return desc.bubble ? 'bubble' : 'bubbles';
    if (ks.includes('bar') && ks.includes('line')) return 'combo';
    const t = String(desc.chartType);
    if (/^(Column|Bar)Clustered$/.test(t)) return t[0] === 'B' ? 'bar' : 'column';
    if (/^(Column|Bar)Stacked$/.test(t)) return 'stacked';
    if (/^(Column|Bar)Stacked100$/.test(t)) return 'stacked100';
    const k = ks[0] || excelKind(t);
    return { line: 'line', area: 'area', scatter: 'scatter', pie: 'doughnut' }[k] || null;
  }
  // a horizontal switch turns a clustered column into the Curator's horizontal bar, and back
  function effType(type, s) {
    const lines = s.combo ? Object.keys(s.combo).filter((k) => s.combo[k] && s.combo[k].kind === 'line').length : 0;
    if ((type === 'column' || type === 'stacked' || type === 'bar') && lines) return 'combo';           // a series turned into a line
    if (type === 'combo' && !lines) return s.comboStack ? 'stacked' : 'column';
    return type === 'column' && s.horiz ? 'bar' : type === 'bar' && s.horiz === false ? 'column' : type;
  }
  const coreType = (type) => (type === 'bubbles' ? 'column' : type);   // several series of bubbles: house colours per series

  /* ---------- the Curator's table, from the chart's own series ---------- */
  function decimalsOf(formats) {
    const ds = (formats || []).map((f) => {
      f = String(f || '');
      if (!f || /^general$/i.test(f) || f === '@') return null;
      const m = f.split(';')[0].replace(/"[^"]*"|\[[^\]]*\]|\\./g, '').match(/\.([0#]+)/);
      return m ? m[1].length : 0;
    }).filter((d) => d != null);
    return ds.length ? Math.min(2, Math.max(...ds)) : null;
  }
  function table(desc) {
    if (desc.bubble) {
      const bb = desc.bubble, n = bb.y.length;
      const names = (bb.names && bb.names.length === n ? bb.names : Array.from({ length: n }, (_, i) => String(i + 1))).map(String);
      return { categories: names, series: [{ name: bb.xName || 'X', values: bb.x.map(num), pct: false }, { name: bb.yName || 'Y', values: bb.y.map(num), pct: false }, { name: bb.zName || 'Size', values: bb.z.map(num), pct: false }],
        decimals: 0, pct: false, title: desc.title && desc.title.visible ? String(desc.title.text || '') : '', corner: '' };
    }
    const series = desc.series.map((x) => {
      const fm = (x.formats || []).filter(Boolean);
      return { name: String(x.name == null ? '' : x.name), values: (x.values || []).map(num), pct: fm.length ? fm.some(isPctFmt) : false };
    });
    const n = Math.max(0, ...series.map((x) => x.values.length));
    const categories = (desc.categories && desc.categories.length ? desc.categories : Array.from({ length: n }, (_, i) => String(i + 1))).map((c) => String(c == null ? '' : c));
    let dec = decimalsOf([].concat(...desc.series.map((x) => x.formats || [])));
    if (dec == null) {
      const vals = [].concat(...series.map((x) => x.values)).filter((v) => v != null && v !== 0);
      const pct = series.some((x) => x.pct);
      const big = vals.length ? Math.max(...vals.map(Math.abs)) * (pct ? 100 : 1) : 0;
      dec = !vals.length || big >= 10 ? 0 : 1;
    }
    const title = desc.title && desc.title.visible ? String(desc.title.text || '') : '';
    return { categories, series, decimals: dec, pct: series.length > 0 && series.every((x) => x.pct), title, corner: '' };
  }

  /* ---------- settings: the Curator's defaults, then house preferences, then this chart's own ---------- */
  function settings(desc, saved, prefs) {
    const t = table(desc);
    let type = curType(desc);
    if (!type) return { t, type: null, s: {} };
    const s = C.defaults(t, coreType(type));
    s.horiz = /^Bar/.test(desc.chartType);
    s.area100 = desc.chartType === 'AreaStacked100';
    s.width = Math.round(desc.width / PT_PER_CM * 10) / 10;
    s.height = Math.round(desc.height / PT_PER_CM * 10) / 10;
    s.title = t.title;
    if (type === 'combo') {
      s.combo = {};
      desc.series.forEach((x) => { const k = excelKind(x.chartType || desc.chartType); s.combo[String(x.name)] = { kind: k === 'line' ? 'line' : 'bar', axis: x.axisGroup === 'Secondary' ? 2 : 1 }; });
      s.comboStack = desc.series.some((x) => /Stacked/.test(x.chartType || ''));
    }
    PREF_KEYS.forEach((k) => { if (prefs && prefs[k] != null) s[k] = prefs[k]; });
    Object.assign(s, saved || {});
    // the chart's own size wins, unless a size was just picked in the panel (a chart dragged bigger in Excel stays bigger)
    if (!s.sizeSet) { s.width = Math.round(desc.width / PT_PER_CM * 10) / 10; s.height = Math.round(desc.height / PT_PER_CM * 10) / 10; }
    // largest first, as the Curator sorts a one-series horizontal bar: the chart then reads a sorted copy on the hidden sheet
    if (!(type === 'bar' && t.series.length === 1)) s.sort = false;
    return { t, type, s };
  }

  /* ---------- the plan: everything the restyle writes ---------- */
  function excelTarget(type, s, desc) {
    switch (type) {
      case 'column': return 'ColumnClustered';
      case 'bar': return 'BarClustered';
      case 'stacked': return s.horiz ? 'BarStacked' : 'ColumnStacked';
      case 'stacked100': return s.horiz ? 'BarStacked100' : 'ColumnStacked100';
      case 'line': return /^Line/.test(desc.chartType) && !/Stacked/.test(desc.chartType) ? desc.chartType : 'Line';
      case 'area': return s.area100 ? 'AreaStacked100' : desc.chartType === 'AreaStacked100' ? 'AreaStacked' : desc.chartType;
      case 'combo': return s.comboStack ? 'ColumnStacked' : 'ColumnClustered';
      case 'waterfall': return 'ColumnStacked';
      default: return desc.chartType;
    }
  }

  // a chart of bubbles from the panel: one series, each row a bubble, sized by the third column (the Curator's bubble chart)
  const BUB_POS = { ctr: 'Center', r: 'Right', l: 'Left', t: 'Top', b: 'Bottom' };
  function bubblePlan(desc, t, s, m, notes) {
    const g = C.bubbleFrame(m, s);
    const byI = {};
    g.pts.forEach((p) => { byI[p.i] = p; });
    const cols = m.colours.list;
    const n = t.categories.length;
    // Excel can't make a fill see-through, so each bubble takes the colour it would show at 70% over white
    const seen = cols.map((c) => C.onWhite(c, C.BUBBLE.alpha));
    const q = { i: 0, name: String(desc.series[0].name), kind: 'bubble', points: seen, outline: { colour: C.STYLE.outline, weight: C.STYLE.outlinePt },
      bubbleScale: +s.bubbleScale > 0 ? +s.bubbleScale : C.BUBBLE.scale,
      labels: { show: !!s.labels, numberFormat: 'General', names: !!(desc.bubble && desc.bubble.namesAddr) } };
    if (s.labels) {
      q.labels.pointPos = Array.from({ length: n }, (_, i) => (byI[i] ? BUB_POS[byI[i].pos] || 'Right' : null));
      q.labels.pointInk = Array.from({ length: n }, (_, i) => (byI[i] && byI[i].pos === 'ctr' ? C.labelOn(seen[i]) : C.STYLE.text));
      q.labels.hide = Array.from({ length: n }, (_, i) => i).filter((i) => !byI[i]);
    }
    const P = g.parts;
    return {
      type: 'bubble', coreType: 'bubble', target: desc.chartType, t, s, m, notes,
      chart: { font: { name: C.STYLE.font, size: FS, colour: C.STYLE.text } },
      title: s.title ? { text: String(s.title), font: { name: C.STYLE.font, size: C.STYLE.titleSize, bold: true, colour: C.STYLE.text } } : null,
      size: s.sizeSet && s.width > 0 && s.height > 0 ? { width: s.width * PT_PER_CM, height: s.height * PT_PER_CM } : null,
      legend: { visible: false }, ends: null,
      valueAxis: { visible: !!s.axis, gridlines: s.gridlines && s.axis ? { colour: C.STYLE.grid, weight: 0.5 } : null, numberFormat: C.formatCode(Object.assign({}, s, { numFmt: '' }), P.ys.pct), min: null, max: null, major: null, title: P.yTitle },
      xAxis: { visible: !!s.axis, numberFormat: C.formatCode(Object.assign({}, s, { numFmt: '' }), P.xs.pct), title: P.xTitle },
      valueAxis2: null, categoryAxis: null, series: [q], totals: null, waterfall: null
    };
  }

  function plan(desc, s0) {
    const t = table(desc);
    const type0 = curType(desc);
    if (!type0) return { type: null, notes: ['This chart type has no house style yet, so only its text was restyled.'], t };
    const type = effType(type0, s0);
    const ct = coreType(type);
    const s = C.withAxis(t, ct, Object.assign({}, s0, ct === 'bar' && t.series.length === 1 ? {} : { sort: false }, type0 === 'stacked' && type === 'combo' && s0.comboStack == null ? { comboStack: true } : {}));
    const m = C.model(t, ct, s);
    const notes = [];
    const lp = ct === 'waterfall' ? null : C.labelPlan(m, ct, s, t);
    const stackedType = ct === 'stacked' || ct === 'stacked100';
    let moved = null;
    if (lp && stackedType && String(s.smallLabels) === 'out') {
      const fit = C.labelPlan(m, ct, Object.assign({}, s, { smallLabels: 'auto' }), t);
      moved = lp.map((row, i) => row.map((on, c) => (on && !fit[i][c] ? c : -1)).filter((c) => c >= 0));
    }
    const col = m.colours;
    const pos0 = C.labelPos(ct, s);
    const target = excelTarget(type, s, desc);
    const stackBars = type === 'stacked' || type === 'stacked100' || (type === 'combo' && m.stackBars);
    const wfd = type === 'waterfall' ? waterfall(t, s) : null;

    if (type === 'bubble') return bubblePlan(desc, t, s, m, notes);
    const series = desc.series.map((x, i) => {
      const k = type === 'combo' ? m.combo[i].kind : type === 'doughnut' ? 'pie' : type === 'line' ? 'line' : type === 'area' ? 'area' : type === 'scatter' ? 'scatter' : type === 'bubbles' ? 'bubble' : 'bar';
      const p = { i, name: String(x.name), kind: k };
      if (type === 'combo') { p.chartType = k === 'line' ? 'Line' : target; p.axisGroup = m.combo[i].axis === 2 ? 'Secondary' : 'Primary'; }
      const colour = col.perPoint ? null : col.list[i];
      if (col.perPoint && i === 0 && type !== 'waterfall') p.points = col.list.slice();
      if (k === 'bar' || k === 'area' || k === 'bubble') { if (colour) p.fill = k === 'bubble' ? C.onWhite(colour, C.BUBBLE.alpha) : colour; p.outline = { colour: C.STYLE.outline, weight: C.STYLE.outlinePt }; }
      if (k === 'pie') p.outline = { colour: C.STYLE.outline, weight: C.STYLE.outlinePt };
      if (k === 'bar') { p.gapWidth = C.gapOf(s); p.overlap = stackBars ? 100 : -10; }
      if (k === 'line') {
        p.line = { colour, weight: C.lineWeightOf(s) };
        p.marker = C.markerOf(s) === 'diamond' ? { style: 'Diamond', size: C.MARKER.size, background: C.MARKER.fill, foreground: colour } : { style: 'None' };
      }
      if (k === 'scatter') p.marker = { style: 'Circle', size: 7, background: colour || (col.list[0]), foreground: C.STYLE.outline };
      // labels: which points show, where, in what format and ink
      const show = lp ? lp[i] || [] : [];
      const on = show.some(Boolean);
      const code = k === 'bar' ? (stackBars ? 'ctr' : 'outEnd') : k === 'line' ? (type === 'combo' ? 't' : pos0) : k === 'scatter' ? pos0 : k === 'bubble' ? 'ctr' : k === 'pie' ? 'ctr' : null;
      const pos = type === 'combo' || type === 'line' || type === 'scatter' ? code : ['column', 'bar', 'stacked', 'stacked100'].includes(type) ? pos0 : code;
      const inside = !!INSIDE[pos] || k === 'pie' || k === 'bubble';
      const inkOf = (c) => (inside && c ? C.labelOn(c) : C.STYLE.text);
      p.labels = { show: on, numberFormat: C.formatCode(s, t.series[i] && t.series[i].pct) };
      if (on) {
        p.labels.position = desc.chartType === 'Doughnut' || k === 'area' ? null : POS[pos] || null;
        p.labels.ink = inkOf(colour || (p.points && p.points[0]));
        if (p.points) p.labels.pointInk = p.points.map(inkOf);
        const hide = show.map((v, c) => (!v && m.series[i] && m.series[i].values[c] != null ? c : -1)).filter((c) => c >= 0);
        if (hide.length) p.labels.hide = hide;
        // small labels moved outside, with a leader line: the ones the house rule would otherwise hide
        if (moved && moved[i] && moved[i].length) p.labels.moveOut = moved[i];
      }
      return p;
    });

    // totals above the stacks: a hidden line that carries bold labels (as the Curator draws them)
    // sideways stacks: one more stacked bar with no fill, its bold number at its base just past the stack; the fixed axis end cuts it off
    const horizTot = C.horizOf(ct, s);
    const totals = m.totals && !wfd ? { values: m.totals, numberFormat: C.formatCode(s, false), rot: !!s.totRot && !horizTot, horizontal: horizTot, barType: target } : null;

    const nSer = t.series.length;
    const showLegend = !!s.legend && (ct === 'doughnut' || (nSer > 1 && !(s.palette === 'highlight' && nSer === 1)));
    const lpos = C.legendPosOf(s, ct);
    const legend = { visible: showLegend && lpos !== 'ends', position: { top: 'Top', right: 'Right', bottom: 'Bottom' }[lpos] || 'Top' };
    const ends = showLegend && lpos === 'ends' && type === 'line' ? m.series.map((x, i) => ({ i, ink: C.endInk(col.list[i]), withValue: !!(lp && lp[i] && lp[i][lp[i].length - 1]) })) : null;

    const hasAxes = ct !== 'doughnut' && type !== 'bubbles';
    const ap = hasAxes ? C.axisPlan(t, ct, s, m) : null;
    const pct1 = ct === 'stacked100' || (m.combo ? !!m.series[Math.max(0, m.combo.findIndex((c) => c.axis === 1))].pct : t.series.length > 0 && t.series.every((x) => x.pct));
    const tk = s.ticks || {};
    const cl = hasAxes && ct !== 'scatter' ? C.catLabelPlan(t, ct, s, m, Math.max(4, (s.width || 16) * 0.85)) : null;
    const valueAxis = hasAxes ? {
      visible: !!s.axis, gridlines: !!s.gridlines && !!s.axis ? { colour: C.STYLE.grid, weight: 0.5 } : null,
      numberFormat: wfd ? C.formatCode(Object.assign({}, s, { numFmt: '', decimals: 0 }), false) : C.valueAxisFormat(s, pct1, ap.y1.major, m, ct),
      min: ap.y1.min, max: ap.y1.max, major: ap.y1.major
    } : null;
    const valueAxis2 = hasAxes && m.secondary && ap.y2 ? {
      visible: !!s.axis, numberFormat: C.axisFormat(s, !!m.series[m.combo.findIndex((c) => c.axis === 2)].pct, ap.y2.major), min: ap.y2.min, max: ap.y2.max, major: ap.y2.major
    } : null;
    const categoryAxis = hasAxes && ct !== 'scatter' ? {
      line: { colour: C.STYLE.axisLine, weight: 0.75 },
      reverse: C.horizOf(ct, s),
      labels: tk.cats !== false,
      skip: cl ? cl.skip : 1, rot: cl ? cl.rot : 0,
      numberFormat: null
    } : null;
    // dates in another style (1Q24, FY24, Jan-24 ...): the labels are written out as text and the axis reads them
    const sorted = m.categories.some((c, i) => c !== t.categories[i]);
    const shownCats = s.catDate ? C.formatCats(m.categories, s.catDate) : m.categories;
    const catLabels = (s.catDate || sorted) && hasAxes && !wfd ? shownCats : null;

    return {
      type, coreType: ct, target, t, s, m, notes,
      chart: { font: { name: C.STYLE.font, size: FS, colour: C.STYLE.text } },
      title: s.title ? { text: String(s.title), font: { name: C.STYLE.font, size: C.STYLE.titleSize, bold: true, colour: C.STYLE.text } } : null,
      size: s.sizeSet && s.width > 0 && s.height > 0 ? { width: s.width * PT_PER_CM, height: s.height * PT_PER_CM } : null,
      legend, ends, valueAxis, valueAxis2, categoryAxis, series, totals, waterfall: wfd,
      catLabels: catLabels && catLabels.some((c, i) => c !== t.categories[i]) ? catLabels : null,
      sorted: sorted && !wfd ? { values: m.series.map((x) => x.values.slice()) } : null
    };
  }

  /* ---------- waterfall: the helper columns behind the chart (base, bar, below zero, label) ---------- */
  function waterfall(t, s) {
    const t1 = { categories: t.categories, series: [t.series[0]], pct: t.pct, decimals: t.decimals, title: t.title };
    const m = C.model(t1, 'waterfall', s);
    const parts = C.waterfallParts(m.steps);
    const pct = !!t.series[0].pct;
    const lab = C.wfLabels(m, s, pct);
    const code = C.formatCode(s, pct);
    const text = m.steps.map((st, i) => {
      if (!s.labels) return '';
      if (lab[i]) return lab[i].lines.join('\n');
      const v = C.excelFormat(st.kind === 'total' ? st.end : st.value, code);
      return st.kind !== 'total' && st.value > 0 ? '+' + v : v;
    });
    return {
      categories: s.catDate ? C.formatCats(t.categories, s.catDate) : t.categories.slice(),
      base: parts.map((p) => p.base), bar: parts.map((p) => p.bar), below: parts.map((p) => p.below),
      colours: m.colours.list, inks: m.colours.list.map(C.wfInk), text, zoom: C.wfZoom(m, s)
    };
  }

  /* ---------- shapes over the chart: CAGR, highlight panel and box, notes, source ----------
     geo: { chart: {left, top, width, height}, plot: {l, t, w, h} (sheet points), lo, hi } after Excel has laid the chart out */
  function overlays(p, geo) {
    const out = [];
    if (!p || !p.type) return out;
    const { s, m, t } = p, ct = p.coreType;
    const ch = geo.chart, r = geo.plot;
    // CAGR: segment CAGRs beside the last column, and/or arrows over the bars
    const cp = ct === 'waterfall' || ct === 'doughnut' ? null : C.cagrPlan(t, ct, C.withAxis(t, ct, s), m);
    if (cp) {
      if (cp.mode === 'segments') {
        const g = C.cagrSegGeom(cp, m, r, geo.lo, geo.hi, FS);
        g.lines.forEach((l, k) => out.push({ kind: 'line', name: 'CAGR line ' + (k + 1), x1: l.x1, y1: l.y1, x2: l.x2, y2: l.y2, colour: C.SEG_LINE.color, weight: C.SEG_LINE.pt }));
        g.texts.forEach((b, k) => out.push({ kind: 'text', name: b.role === 'head' ? 'CAGR heading' : 'CAGR ' + k, left: b.x, top: b.y, width: b.w + FS, height: b.h, paras: b.paras, align: 'Left' }));
      }
      const pre = cp.mode === 'segments' ? 'Total ' : '';
      const gs = C.cagrGeoms(cp, r, geo.lo, geo.hi, FS);
      gs.forEach((g, j) => {
        const n = j ? ' (' + (j + 1) + ')' : '';
        const ln = { colour: C.CAGR_STYLE.line, weight: C.CAGR_STYLE.pt };
        out.push(Object.assign({ kind: 'line', name: pre + 'CAGR line 1' + n, x1: g.x0, y1: g.y0, x2: g.x0, y2: g.lev }, ln));
        out.push(Object.assign({ kind: 'line', name: pre + 'CAGR line 2' + n, x1: g.x0, y1: g.lev, x2: g.x1, y2: g.lev }, ln));
        out.push(Object.assign({ kind: 'line', name: pre + 'CAGR arrow' + n, x1: g.x1, y1: g.lev, x2: g.x1, y2: g.y1, arrow: true }, ln));
      });
      gs.forEach((g, j) => out.push({ kind: 'text', name: pre + 'CAGR label' + (j ? ' (' + (j + 1) + ')' : ''), left: g.lx, top: g.ly, width: g.lw, height: g.lh,
        paras: [[[g.label, false]]], align: 'Center', fill: 'FFFFFF', border: { colour: C.CAGR_STYLE.line, weight: 0.75 } }));
    }
    // highlight layout, behind the chart: grey panel, then the white box with a red round-dot outline
    if (s.highlight3) {
      const pn = C.panelOf(s);
      out.push({ kind: 'rect', name: 'Highlight panel', left: ch.left + pn.x * ch.width, top: ch.top + pn.y * ch.height, width: pn.w * ch.width, height: pn.h * ch.height, fill: C.HIGHLIGHT.panel, back: 2 });
      const b = s.noBox ? null : s.box || boxFor(p, geo, s.boxCat | 0);
      if (b) out.push({ kind: 'rect', name: 'Highlight box', left: ch.left + b.x * ch.width, top: ch.top + b.y * ch.height, width: b.w * ch.width, height: b.h * ch.height,
        fill: C.HIGHLIGHT.boxFill, border: { colour: C.HIGHLIGHT.line, weight: C.HIGHLIGHT.linePt, dash: 'RoundDot' }, back: 1, keep: 'box' });
    }
    // notes: text above the point it's about, with a hairline down to it
    (Array.isArray(s.notes) ? s.notes : []).forEach((n, k) => {
      const a = anchorOf(p, geo, n);
      if (!a) return;
      const w = Math.max(30, String(n.text).length * FS * 0.5 + 8), h = FS * 1.6;
      const cx = n.nx != null ? ch.left + n.nx * ch.width : a.x, cy = n.ny != null ? ch.top + n.ny * ch.height : Math.max(ch.top + h, a.y - 28);
      out.push({ kind: 'line', name: 'Note line ' + (k + 1), x1: cx, y1: cy + h / 2, x2: a.x, y2: a.y - 2, colour: C.NOTE.line, weight: C.NOTE.pt });
      out.push({ kind: 'text', name: 'Note ' + (k + 1), left: cx - w / 2, top: cy - h / 2, width: w, height: h, paras: [[[String(n.text), !!n.bold]]], align: 'Center', keep: 'note', index: k });
    });
    const src = C.sourceText(s);
    if (src) out.push({ kind: 'text', name: 'Source', left: ch.left, top: ch.top + ch.height + 3, width: ch.width, height: 14, paras: [[[src, false]]], align: 'Left', font: { name: 'Roboto', size: 9, italic: true } });
    return out;
  }
  // where a category's bar sits (the box goes round it), as fractions of the chart
  function boxFor(p, geo, c) {
    const n = p.m.categories.length;
    if (!n || p.coreType === 'doughnut') return null;
    const r = geo.plot, ch = geo.chart, band = r.w / n;
    const x = r.l + Math.max(0, Math.min(n - 1, c)) * band + band * 0.06, y = r.t - FS * 0.6;
    return { x: (x - ch.left) / ch.width, y: (y - ch.top) / ch.height, w: band * 0.88 / ch.width, h: (r.h + FS * 1.2) / ch.height };
  }
  // the top of a bar or a point, in sheet points
  function anchorOf(p, geo, n) {
    const { m, t } = p, r = geo.plot;
    const c = Math.max(0, m.categories.findIndex((x) => String(x) === String(n.cat)));
    const i = Math.max(0, m.series.findIndex((x) => x.name === n.ser));
    const nC = m.categories.length;
    if (!nC || p.coreType === 'doughnut') return null;
    const vy = (v) => r.t + r.h * (1 - (Math.min(geo.hi, Math.max(geo.lo, v)) - geo.lo) / ((geo.hi - geo.lo) || 1));
    const band = r.w / nC;
    const stacked = ['stacked', 'stacked100'].includes(p.coreType) || m.stackBars;
    let v = m.series[i].values[c] || 0;
    if (stacked) { let tot = 0; for (let k = 0; k <= i; k++) if (!m.combo || m.combo[k].kind === 'bar') tot += Math.max(0, m.series[k].values[c] || 0); v = tot; }
    let x = r.l + (c + 0.5) * band;
    if (!stacked && p.coreType !== 'line' && m.series.length > 1) {
      const nb = m.series.length, gw = C.gapOf(p.s) / 100, bw = band / (nb + gw);
      x = r.l + c * band + (band - nb * bw) / 2 + (i + 0.5) * bw;
    }
    return { x, y: vy(v) };
  }

  /* Match another chart (the nearest Excel route to the Curator's Match its style, which reads a picture with Claude):
     read a chart you pick in the workbook and carry its colours, labels, number format, legend, axis, gridlines, gap
     and line style over to this chart's settings. Fonts and text sizes stay in house style. */
  function referencePatch(ref, desc, s) {
    const out = {}, notes = [];
    const names = desc.series.map((x) => String(x.name));
    const cols = ref.series.map((x) => (x.fill || x.line || '').replace(/^#/, '').toUpperCase()).filter((c) => /^[0-9A-F]{6}$/.test(c));
    if (cols.length) {
      out.palette = 'distinct'; out.one = null; out.overrides = {};
      names.forEach((n, i) => { out.overrides[n] = cols[i % cols.length]; });
    } else notes.push('its colours couldn\u2019t be read');
    if (ref.series.length) out.labels = ref.series.some((x) => x.labels);
    const dec = decimalsOf(ref.series.map((x) => x.numberFormat));
    if (dec != null) { out.decimals = dec; out.numFmt = ''; }
    if (ref.legend) {
      out.legend = !!ref.legend.visible;
      const lp = { Top: 'top', Right: 'right', Bottom: 'bottom' }[ref.legend.position];
      if (lp) out.legendPos = lp;
    }
    if (ref.axis) { out.axisMode = ref.axis.visible ? 'show' : 'hide'; out.gridlines = !!ref.axis.gridlines; }
    const gap = ref.series.map((x) => x.gap).find((g) => g != null && isFinite(g));
    if (gap != null) out.gap = Math.round(gap);
    const lines = ref.series.filter((x) => x.kind === 'line');
    if (lines.length) {
      out.markers = lines.some((x) => x.marker && x.marker !== 'None') ? 'diamond' : 'none';
      const w = lines.map((x) => x.weight).find((v) => v > 0);
      if (w) out.lineWeight = w <= 1.25 ? 1 : 1.5;
    }
    return { patch: out, notes };
  }

  const sizePt = (key) => (SIZES[key] || SIZES.half).map((cm) => Math.round(cm * PT_PER_CM * 10) / 10);
  // Excel's chart type for a Curator type, for new charts
  const NEW_TYPES = { column: 'ColumnClustered', stacked: 'ColumnStacked', stacked100: 'ColumnStacked100', bar: 'BarClustered', line: 'Line', area: 'AreaStacked', scatter: 'XYScatter', doughnut: 'Doughnut', combo: 'ColumnClustered', waterfall: 'ColumnStacked', bubble: 'Bubble' };

  return { C, BUB_POS, referencePatch, PT_PER_CM, HELPER_TOTAL, SIZES, PREF_KEYS, DATE_CODES, POS, NEW_TYPES, css, excelKind, curType, effType, table, settings, plan, waterfall, overlays, boxFor, anchorOf, sizePt };
});
