const { run, loadPane } = require('./mock.cjs');
const assert = require('assert');
let pass = 0;
const J = (x) => JSON.parse(JSON.stringify(x === undefined ? null : x));
const ok = (c, m) => { assert.ok(c, m); pass++; };
const eq = (a, b, m) => { assert.deepStrictEqual(J(a), J(b), m + ' (got ' + JSON.stringify(a) + ')'); pass++; };
const fillOf = (r, who) => { const c = r.log.find(([k]) => k === who + '.format.fill.setSolidColor()'); return c && c[1][0]; };
const texts = (r) => r.log.filter(([k]) => k === 'addTextBox').map(([, a]) => a);
const names = (r) => r.log.filter(([k]) => /^shape\d+\[\w+\]\.name$/.test(k)).map(([, v]) => v);

const YEARS = ['FY21', 'FY22', 'FY23', 'FY24', 'FY25'];
const stacked = () => ({ name: 'Chart 3', chartType: 'ColumnStacked', categories: YEARS, formats: '#,##0.0', title: 'Revenue by segment',
  series: [{ name: 'Retail', values: [12.3, 14.1, 15, 16.2, 18], labels: true }, { name: 'Wholesale', values: [8, 9, 11.2, 12, 13.5], labels: true }, { name: 'Others', values: [1, 1.2, 1.1, 1.3, 1.4], labels: true }] });

(async () => {
  // 1. stacked column with segment CAGRs and totals above the stacks
  let x = await run(stacked(), { cagr: { on: true }, totals: 'add', legend: false });
  let r = x.r;
  eq(r.warn, [], 'stacked: no refusals');
  eq(['series[0]', 'series[1]', 'series[2]'].map((s) => fillOf(r, s)), ['#419243', '#FFD967', '#595959'], 'house colours, Others dark grey');
  eq(x.sets['series[0].overlap'], 100, 'stacked overlap');
  eq(x.sets['series[0].gapWidth'], 70, 'gap 70');
  eq(x.sets['series[0].dataLabels.numberFormat'], '#,##0.0', '1 dp from cells');
  eq(x.sets['series[0].dataLabels.position'], 'Center', 'centred in stacks');
  eq(x.calls('series.add'), ['Stack total'], 'totals series added');
  eq(x.sets['series[new Stack total].dataLabels.format.font.bold'], true, 'totals bold');
  eq(x.sets['series[new Stack total].chartType'], 'Line', 'totals ride on a hidden line');
  eq(x.sets['series[new Stack total].format.line.lineStyle'], 'None', 'hidden line');
  const helperVals = r.log.find(([k]) => /^helper\.range\[1,1,5,1\]\.values$/.test(k));
  ok(helperVals && Math.abs(helperVals[1][4][0] - 32.9) < 1e-9, 'helper cell holds the FY25 total 32.9');
  ok(texts(r).includes('CAGR FY21\u201325\nTotal +11.5%'), 'segment CAGR heading: ' + texts(r).join(' | '));
  ok(texts(r).includes('Retail\n+10.0%'), 'Retail CAGR +10.0%');
  ok(texts(r).includes('Wholesale\n+14.0%'), 'Wholesale CAGR +14.0%');
  ok(r.log.some(([k, v]) => /font\.bold$/.test(k) && v === true && /getSubstring/.test(k)), 'CAGR figures bold');
  eq(x.sets['chart.title.text'], 'Revenue by segment', 'title kept');
  eq(x.sets['chart.title.format.font.size'], 11, 'title 11pt');
  eq(x.sets['chart.legend.visible'], false, 'legend off with segment CAGRs');
  eq(x.sets['chart.axes.valueAxis.maximum'], r.p.valueAxis.max, 'axis fixed so the CAGR lines up');

  // 2. one CAGR arrow for the total plus a second period
  x = await run(stacked(), { cagr: { on: true, mode: 'arrow', extra: [{ from: 'FY23', to: 'FY25' }] } });
  r = x.r;
  const labs = texts(r).filter((t) => /CAGR:/.test(t));
  eq(labs, ['FY21\u2013FY25 CAGR: 11.5%', 'FY23\u2013FY25 CAGR: 9.8%'], 'two CAGR boxes');
  ok(x.log.filter(([k]) => k === 'addLine').length === 6, 'three lines per arrow');
  ok(r.log.some(([k, v]) => /line\.endArrowheadStyle$/.test(k) && v === 'Triangle'), 'arrowhead on the last leg');
  ok(names(r).includes('CC1 CAGR label (2)'), 'shapes named per chart');

  // 3. line chart with names at the line ends and diamonds
  const line = { name: 'Chart 5', chartType: 'Line', categories: ['2021', '2022', '2023'], formats: '0.0%',
    series: [{ name: 'Malaysia', values: [0.031, 0.045, 0.05] }, { name: 'Thailand', values: [0.02, 0.025, 0.051] }] };
  x = await run(line, { legend: true, legendPos: 'ends', markers: 'diamond', labels: false });
  r = x.r;
  eq(r.warn, [], 'line: no refusals');
  eq(x.sets['chart.legend.visible'], false, 'ends: legend off');
  eq(x.sets['series[0].point[2].dataLabel.showSeriesName'], true, 'name at the end');
  eq(x.sets['series[1].point[2].dataLabel.format.font.color'], '#' + r.p.ends[1].ink, 'end name in line colour');
  eq(x.sets['series[1].markerStyle'], 'Diamond', 'diamond');
  eq(x.sets['series[1].markerBackgroundColor'], '#FFFFFF', 'white inside');
  eq([x.sets['series[0].format.line.color'], x.sets['series[1].format.line.color']], ['#419243', '#2B3889'], 'line palette');

  // 4. a series turned into a line on the right axis -> column + line
  const col2 = { name: 'Chart 9', chartType: 'ColumnClustered', categories: YEARS, formats: '#,##0',
    series: [{ name: 'Revenue', values: [120, 140, 150, 170, 190] }, { name: 'Margin', values: [0.12, 0.14, 0.13, 0.15, 0.16] }] };
  x = await run(col2, { combo: { Revenue: { kind: 'bar', axis: 1 }, Margin: { kind: 'line', axis: 2 } } });
  r = x.r;
  eq(r.p.type, 'combo', 'became a combo');
  eq(x.sets['series[1].chartType'], 'Line', 'Margin as a line');
  eq(x.sets['series[1].axisGroup'], 'Secondary', 'on the right axis');
  ok(r.log.some(([k]) => k === 'chart.axes.getItem()'), 'right axis written');

  // 5. doughnut: slice colours and label ink, no axes
  const dn = { name: 'Chart 7', chartType: 'Doughnut', categories: ['Equity', 'Bonds', 'Cash', 'Property', 'Other'], formats: '0%',
    series: [{ name: 'Mix', values: [0.4, 0.3, 0.1, 0.15, 0.05], labels: true }] };
  x = await run(dn, null);
  r = x.r;
  eq([0, 1, 2, 3, 4].map((j) => fillOf(r, 'series[0].point[' + j + ']')), ['#419243', '#FFD967', '#509CD5', '#2B3889', '#595959'], 'slice colours');
  eq(x.sets['series[0].point[3].dataLabel.format.font.color'], '#FFFFFF', 'white on navy slice');
  ok(!Object.keys(x.sets).some((k) => k.startsWith('chart.axes')), 'no axis writes on a doughnut');
  eq(x.sets['chart.legend.position'], 'Right', 'doughnut legend on the right');

  // 6. highlight: picked series in colour, the rest grey; panel and red dotted box behind the chart
  x = await run(stacked(), { palette: 'highlight', hiNames: ['Wholesale'], hiRest: 'grey', highlight3: true, boxCat: 4 });
  r = x.r;
  eq(fillOf(r, 'series[1]'), '#2B3889', 'kept series in navy');
  eq(fillOf(r, 'series[0]'), '#BFBFBF', 'others in light grey');
  ok(r.log.some(([k, v]) => /lineFormat\.dashStyle$/.test(k) && v === 'RoundDot'), 'red round-dot box');
  eq(r.log.filter(([k]) => /setZOrder\(\)$/.test(k)).map(([, a]) => a[0]), ['SendToBack', 'SendToBack'], 'both sent behind the chart');
  const rects = names(r).filter((n) => /Highlight/.test(n));
  eq(rects, ['CC1 Highlight panel', 'CC1 Highlight box'], 'panel and box');

  // 7. notes and source
  x = await run(stacked(), { notes: [{ text: 'Record year', cat: 'FY25', ser: 'Retail', bold: true }], source: 'Company filings' });
  r = x.r;
  ok(texts(r).includes('Record year'), 'note text');
  ok(texts(r).includes('Source: Company filings'), 'source line');
  ok(r.log.some(([k, v]) => /textRange\.font\.italic$/.test(k) && v === true), 'source in italics');
  ok(names(r).includes('CC1 Note line 1'), 'note hairline');

  // 8. number formats: millions with a suffix and brackets; then a custom code
  const big = { name: 'Chart 8', chartType: 'ColumnClustered', categories: ['A', 'B'], series: [{ name: 'Sales', values: [1520000, -980000], labels: true }] };
  x = await run(big, { scale: 2, suffix: 'mn', brackets: true, decimals: 1 });
  eq(x.sets['series[0].dataLabels.numberFormat'], '#,##0.0,,"mn";(#,##0.0,,"mn")', 'millions, suffix, brackets');
  x = await run(big, { numFmt: '0.0"x"' });
  eq(x.sets['series[0].dataLabels.numberFormat'], '0.0"x"', 'custom code');

  // 9. horizontal switch: column -> horizontal bars, first category on top
  x = await run(col2, { horiz: true, combo: {} });
  eq(x.sets['chart.chartType'], 'BarClustered', 'now horizontal');
  eq(x.sets['chart.axes.categoryAxis.reversePlotOrder'], true, 'first category on top');
  eq(x.sets['chart.axes.categoryAxis.position'], 'Maximum', 'value axis stays at the bottom');

  // 10. small segments: labels hidden under 10% of the bar
  const thin = stacked(); thin.series[2].values = [0.2, 6, 0.2, 6, 6];
  x = await run(thin, { smallLabels: '10' });
  eq([0, 2].map((j) => x.sets['series[2].point[' + j + '].hasDataLabel']), [false, false], 'thin Others labels hidden');
  ok(x.sets['series[2].point[1].hasDataLabel'] === undefined, 'wide Others label kept');

  // 11. waterfall built by the panel: helper cells, labels linked to text cells, house waterfall colours
  const wf = { name: 'Chart 11', chartType: 'ColumnStacked', categories: ['FY24', 'Price', 'Volume', 'Costs', 'FY25'],
    series: [{ name: 'Base', values: [0, 0, 0, 0, 0] }, { name: 'Change', values: [0, 0, 0, 0, 0] }, { name: 'Below zero', values: [0, 0, 0, 0, 0] }],
    srcText: [['', 'EBITDA'], ['FY24', '100'], ['Price', '12'], ['Volume', '6'], ['Costs', '-9'], ['FY25', '109']] };
  const L = []; const lp = loadPane(wf, L, 1.16);
  lp.xl.Office.context.document.settings.set('chartCurator', { charts: { '{CHART-1}': { tag: 7, kind: 'waterfall', src: "'Data sheet'!A1:B6", col: 1 } }, nextCol: 1, nextTag: 8 });
  r = await lp.pane.restyle(lp.xl.context, lp.xl.chart, null);
  eq(r.warn, [], 'waterfall: no refusals');
  const rows = L.find(([k]) => /^helper\.range\[1,1,5,5\]\.values$/.test(k))[1];
  eq(rows.map((q) => q.slice(1, 4)), [['', 100, ''], [100, 12, ''], [112, 6, ''], [109, 9, ''], ['', 109, '']], 'base, change, below');
  eq(rows.map((q) => q[4]), ['100', '+12 (+12%)', '+6 (+6%)', '-9 (-9%)', '109'], 'labels with % of the start');
  eq(L.filter(([k]) => /^series\[1\]\.point\[\d\]\.dataLabel\.formula$/.test(k)).map(([, v]) => v)[1], "='Curator data'!$F$3", 'label linked to its helper cell');
  eq([0, 1, 3, 4].map((j) => L.find(([k]) => k === 'series[1].point[' + j + '].format.fill.setSolidColor()')[1][0]), ['#595959', '#C9E6C1', '#F6D0CB', '#595959'], 'total, up, down, total colours');
  eq(L.find(([k]) => k === 'series[1].point[0].dataLabel.format.font.color')[1], '#FFFFFF', 'white on dark total');
  eq(L.find(([k]) => k === 'series[0].format.fill.clear()') ? 1 : 0, 1, 'base bars invisible');

  // 12. a box dragged by hand stays where it was left
  const L2 = []; const lp2 = loadPane(stacked(), L2, 1.16);
  lp2.xl.Office.context.document.settings.set('chartCurator', { charts: { '{CHART-1}': { tag: 1, s: { highlight3: true, boxCat: 1 } } }, nextCol: 0, nextTag: 2 });
  const sh = lp2.xl.chart.worksheet.shapes.items;
  sh.push({ name: 'CC1 Highlight box', left: 500, top: 60, width: 50, height: 200, delete() { L2.push(['deleted box']); } });
  r = await lp2.pane.restyle(lp2.xl.context, lp2.xl.chart, null);
  const boxAdd = L2.filter(([k]) => /^shape\d+\[rect\]\.left$/.test(k)).map(([, v]) => v);
  ok(boxAdd.includes(500), 'redrawn at the dragged spot: ' + boxAdd);
  ok(L2.some(([k]) => k === 'deleted box'), 'old box replaced');

  // 13. the panel: tabs render for the selected chart and a tick turns CAGR on
  const L3 = []; const lp3 = loadPane(stacked(), L3, 1.16);
  await lp3.pane.select(lp3.xl.context, lp3.xl.chart);
  lp3.w.CurPanel.bind({ changed: lp3.pane.changed, get cur() { return lp3.pane.cur; } });
  lp3.w.CurPanel.render(lp3.pane.cur);
  const doc = lp3.w.document;
  eq([...doc.querySelectorAll('#tabs button')].map((b) => b.textContent), ['Chart', 'Colours', 'Labels', 'Axes', 'Layout'], 'five tabs');
  const cg = [...doc.querySelectorAll('#tabsBody label.check')].find((l) => /Show CAGR/.test(l.textContent));
  ok(cg, 'CAGR tick in the Chart tab');
  cg.querySelector('input').checked = true; cg.querySelector('input').dispatchEvent(new lp3.w.Event('change'));
  eq(lp3.pane.cur.s.cagr.on, true, 'tick turns CAGR on');
  ok(/Period 1/.test(doc.getElementById('tabsBody').textContent), 'period row appears');
  for (const t of ['colours', 'labels', 'axes', 'layout']) {
    [...doc.querySelectorAll('#tabs button')].find((b) => b.textContent.toLowerCase() === t).click();
    ok(doc.querySelectorAll('#tabsBody .grp').length > 0, t + ' tab draws');
  }
  // fs_write(doc);

  // 14. a new chart from cells: best fit for a year table is drawn and styled
  const L4 = []; const sel = [['', 'Retail', 'Wholesale'], ['FY21', '12', '8'], ['FY22', '14', '9'], ['FY23', '15', '11']];
  const lp4 = loadPane(Object.assign(stacked(), { selText: sel }), L4, 1.16);
  lp4.w.document.getElementById('newType').value = 'best';
  await lp4.pane.onInsert();
  const add = L4.find(([k]) => k === 'sheet.charts.add()');
  ok(add && /^Column/.test(add[1][0]), 'chart added from the cells: ' + (add && add[1][0]) + ' / ' + lp4.w.document.getElementById('msg').textContent);
  ok(/Restyled/.test(lp4.w.document.getElementById('msg').textContent), 'restyled after insert: ' + lp4.w.document.getElementById('msg').textContent);

  // 15. other types run clean: area to 100%, scatter, bubble (with its transparency note), a 3-D chart left as text only
  x = await run({ name: 'A', chartType: 'AreaStacked', categories: YEARS, series: [{ name: 'X', values: [1, 2, 3, 4, 5] }, { name: 'Y', values: [2, 2, 2, 2, 2] }] }, { area100: true });
  eq([x.r.warn, x.sets['chart.chartType']], [[], 'AreaStacked100'], 'area to 100%');
  x = await run({ name: 'S', chartType: 'XYScatter', categories: ['1', '2', '3'], series: [{ name: 'Pts', values: [3, 1, 2], labels: true }] }, null);
  eq(x.r.warn, [], 'scatter: no refusals');
  x = await run({ name: 'Bb', chartType: 'Bubble', categories: ['1', '2'], series: [{ name: 'One', values: [3, 1] }, { name: 'Two', values: [2, 4] }] }, null);
  ok(x.r.warn.length === 0, 'several bubble series: no refusals');
  eq(x.sets['series[0].format.line.color'], '#FFFFFF', 'bubble white outline');
  x = await run({ name: 'D3', chartType: '3DColumn', categories: ['a'], series: [{ name: 'Z', values: [1] }] }, null);
  eq([x.r.p.type, x.sets['chart.format.font.name']], [null, 'Roboto Condensed'], '3-D chart: text only');

  // 16. a new waterfall from cells: helper sheet columns, chart built from them, recorded as a waterfall
  const L5 = []; const wsel = [['', 'EBITDA'], ['FY24', '100'], ['Price', '12'], ['Costs', '-9'], ['FY25', '103']];
  const lp5 = loadPane(Object.assign(stacked(), { selText: wsel }), L5, 1.16);
  lp5.w.document.getElementById('newType').value = 'waterfall';
  await lp5.pane.onInsert();
  const add5 = L5.find(([k]) => k === 'sheet.charts.add()');
  ok(add5 && add5[1][0] === 'ColumnStacked', 'waterfall built as a stacked column');
  const reg5 = lp5.xl.Office.context.document.settings.get('chartCurator');
  ok(reg5.charts['{CHART-1}'] && reg5.charts['{CHART-1}'].kind === 'waterfall' && /A1:D6/.test(reg5.charts['{CHART-1}'].src), 'recorded as a waterfall with its source cells');

  // 17. size: a picked size is applied; otherwise a chart keeps the size it was dragged to
  x = await run(stacked(), { sizeSet: true, width: 30, height: 12 });
  ok(Math.abs(x.sets['chart.width'] - 30 * 72 / 2.54) < 0.01 && Math.abs(x.sets['chart.height'] - 12 * 72 / 2.54) < 0.01, 'full size applied');
  x = await run(stacked(), { width: 30, height: 12 });
  ok(!('chart.width' in x.sets), 'no size picked: chart keeps its own size');

  // 18. the Curator's bubble chart: one series, each row a bubble, one colour, names linked from the cells, white outlines
  const L6 = []; const bub = { name: 'Chart 12', chartType: 'Bubble', categories: ['1', '2', '3', '4'], namesText: [['Petronas'], ['Maybank'], ['Tenaga'], ['Axiata']],
    series: [{ name: 'Bubbles', x: [10, 20, 30, 40], values: [5, 8, 3, 9], z: [100, 50, 80, 30] }] };
  const lp6 = loadPane(bub, L6, 1.16);
  lp6.xl.Office.context.document.settings.set('chartCurator', { charts: { '{CHART-1}': { tag: 3, namesAddr: "'Data sheet'!A2:A5", xName: 'Revenue', yName: 'Margin', zName: 'Staff' } }, nextCol: 0, nextTag: 4 });
  r = await lp6.pane.restyle(lp6.xl.context, lp6.xl.chart, null);
  eq(r.p.type, 'bubble', 'single-series bubble uses the Curator bubble rules');
  eq([0, 1, 2, 3].map((j) => (L6.find(([k]) => k === 'series[0].point[' + j + '].format.fill.setSolidColor()') || [])[1][0]), ['#96C3E5', '#96C3E5', '#96C3E5', '#96C3E5'].map(() => '#' + lp6.B.C.onWhite('509CD5', 0.7)), 'one house colour for every bubble, as it shows at 70%');
  eq(L6.filter(([k]) => /^series\[0\]\.point\[\d\]\.dataLabel\.formula$/.test(k)).map(([, v]) => v), ["='Data sheet'!$A$2", "='Data sheet'!$A$3", "='Data sheet'!$A$4", "='Data sheet'!$A$5"], 'labels are the row names');
  ok(L6.filter(([k]) => /^series\[0\]\.point\[\d\]\.dataLabel\.position$/.test(k)).length === 4, 'each label placed by the tidy plan');
  eq(L6.find(([k]) => k === 'series[0].format.line.color')[1], '#FFFFFF', 'white outline');
  eq(L6.find(([k]) => k === 'chart.axes.valueAxis.title.text')[1], 'Margin', 'up axis titled');
  ok(/Revenue/.test(L6.find(([k]) => k === 'chart.axes.categoryAxis.title.text')[1]), 'across axis titled');

  // 19. totals on horizontal stacks: one more see-through stacked bar, bold numbers at its base, axis end fixed
  const hz = Object.assign(stacked(), { chartType: 'BarStacked' });
  x = await run(hz, { totals: 'add', legend: true });
  r = x.r;
  eq(r.warn, [], 'horizontal totals: no refusals');
  eq(x.calls('series.add'), ['Stack total'], 'totals bar added');
  eq(x.sets['series[new Stack total].chartType'], 'BarStacked', 'a stacked bar, not a line');
  ok(r.log.some(([k]) => k === 'series[new Stack total].format.fill.clear()'), 'no fill');
  eq(x.sets['series[new Stack total].format.line.lineStyle'], 'None', 'no outline');
  eq(x.sets['series[new Stack total].dataLabels.position'], 'InsideBase', 'number at the base, just past the stack');
  eq(x.sets['series[new Stack total].dataLabels.format.font.bold'], true, 'bold totals');
  ok(x.sets['chart.axes.valueAxis.maximum'] > 32.9 && x.sets['chart.axes.valueAxis.maximum'] < 32.9 * 2, 'axis end fixed past the longest stack: ' + x.sets['chart.axes.valueAxis.maximum']);
  ok(r.log.some(([k, v]) => /legendEntries\.getItemAt\(\)\.visible$/.test(k) && v === false), 'kept out of the legend');
  ok(!/horizontal/.test(r.p.notes.join(' ')), 'no "can\u2019t" note any more');

  // 20. dates as FY and quarters: labels written to the helper sheet as text, the axis pointed at them, and back again
  const fy = Object.assign(stacked(), { categories: ['2021', '2022', '2023', '2024', '2025'] });
  const L7 = []; const lp7 = loadPane(fy, L7, 1.16);
  r = await lp7.pane.restyle(lp7.xl.context, lp7.xl.chart, { catDate: 'fyyy' });
  eq(r.warn, [], 'FY labels: no refusals');
  eq(L7.find(([k]) => /^helper\.range\[1,6,5,1\]\.values$/.test(k))[1], [['FY21'], ['FY22'], ['FY23'], ['FY24'], ['FY25']], 'FY labels written as text');
  eq(L7.filter(([k]) => /^series\[\d\]\.setXAxisValues\(\)$/.test(k)).length, 3, 'every series reads the new labels');
  eq(lp7.xl.Office.context.document.settings.get('chartCurator').charts['{CHART-1}'].catSrc, "'Data sheet'!$A$2:$A$6", 'original label cells remembered');
  L7.length = 0;
  r = await lp7.pane.restyle(lp7.xl.context, lp7.xl.chart, { catDate: '' });
  eq(L7.filter(([k]) => /^series\[\d\]\.setXAxisValues\(\)$/.test(k)).length, 3, 'back to your own cells');
  eq(lp7.xl.Office.context.document.settings.get('chartCurator').charts['{CHART-1}'].catSrc, null, 'forgotten once restored');
  const qt = Object.assign(stacked(), { categories: ['Jan-24', 'Apr-24', 'Jul-24', 'Oct-24', 'Jan-25'] });
  x = await run(qt, { catDate: 'nqyy' });
  eq(x.log.find(([k]) => /^helper\.range\[1,6,5,1\]\.values$/.test(k))[1], [['1Q24'], ['2Q24'], ['3Q24'], ['4Q24'], ['1Q25']], 'quarter labels 1Q24');
  // the panel offers the styles the dates allow
  const L8 = []; const lp8 = loadPane(qt, L8, 1.16);
  await lp8.pane.select(lp8.xl.context, lp8.xl.chart);
  [...lp8.w.document.querySelectorAll('#tabs button')].find((b) => b.textContent === 'Axes').click();
  const opts = [...lp8.w.document.querySelectorAll('#tabsBody select option')].map((o) => o.textContent);
  ok(opts.includes('1Q24') && opts.includes('FY24') && opts.includes('Q1 24'), 'Dates as offers 1Q24, Q1 24 and FY24: ' + opts.filter((o) => /24/.test(o)).join(', '));

  // 21. sort largest first: a sorted copy on the hidden sheet, Others last, your cells untouched, and back again
  const one = { name: 'Chart 13', chartType: 'BarClustered', categories: ['Alpha', 'Beta', 'Others', 'Gamma'], series: [{ name: 'Sales', values: [5, 9, 20, 7], labels: true }] };
  const L9 = []; const lp9 = loadPane(one, L9, 1.16);
  r = await lp9.pane.restyle(lp9.xl.context, lp9.xl.chart, { sort: true });
  eq(r.warn, [], 'sort: no refusals');
  eq(L9.find(([k]) => /^helper\.range\[1,2,4,1\]\.values$/.test(k))[1], [[9], [7], [5], [20]], 'numbers largest first, Others last');
  eq(L9.find(([k]) => /^helper\.range\[1,6,4,1\]\.values$/.test(k))[1], [['Beta'], ['Gamma'], ['Alpha'], ['Others']], 'labels in the same order');
  ok(L9.some(([k]) => k === 'series[0].setValues()'), 'chart reads the sorted numbers');
  eq(lp9.xl.Office.context.document.settings.get('chartCurator').charts['{CHART-1}'].valSrc, ["'Data sheet'!$B$2:$B$5"], 'your number cells remembered');
  eq((L9.find(([k]) => k === 'series[0].point[3].format.fill.setSolidColor()') || [])[1][0], '#595959', 'Others bar (now last) in dark grey');
  L9.length = 0;
  r = await lp9.pane.restyle(lp9.xl.context, lp9.xl.chart, { sort: false });
  ok(L9.some(([k]) => k === 'series[0].setValues()') && L9.some(([k]) => k === 'series[0].setXAxisValues()'), 'unsorted: back to your own cells');
  eq(lp9.xl.Office.context.document.settings.get('chartCurator').charts['{CHART-1}'].valSrc, null, 'forgotten once restored');

  // 22. small labels moved outside, with Excel's leader lines
  const thin2 = stacked(); thin2.series[2].values = [0.2, 6, 0.2, 6, 6];
  x = await run(thin2, { smallLabels: 'out' });
  eq(x.r.warn, [], 'moved labels: no refusals');
  eq(x.sets['series[2].showLeaderLines'], true, 'leader lines on');
  eq([0, 2].map((j) => x.sets['series[2].point[' + j + '].hasDataLabel']), [true, true], 'thin labels kept, not hidden');
  ok(isFinite(x.sets['series[2].point[0].dataLabel.left']) && x.sets['series[2].point[0].dataLabel.left'] > 30 + 34, 'moved to the right of its bar: ' + x.sets['series[2].point[0].dataLabel.left']);
  eq(x.sets['series[2].point[0].dataLabel.format.font.color'], '#000000', 'black outside the bar');
  ok(x.sets['series[2].point[1].dataLabel.left'] === undefined, 'wide labels stay inside');

  // 23. match another chart: read a chart's look, then copy it into this chart's settings
  const refc = { name: 'Broker chart', chartType: 'ColumnClustered', categories: YEARS, legendLook: { visible: true, position: 'Right' }, axisLook: { visible: false, gridlines: true },
    series: [{ name: 'Revenue', values: [1, 2, 3, 4, 5], labels: true, gapWidth: 120, look: { fill: '#AA0000', line: '#FFFFFF', weight: 0.75, numberFormat: '#,##0.0' } },
      { name: 'Cost', values: [1, 1, 2, 2, 3], labels: true, gapWidth: 120, look: { fill: '#00AA00', line: '#FFFFFF', weight: 0.75, numberFormat: '#,##0.0' } }] };
  const L10 = []; const lp10 = loadPane(refc, L10, 1.16);
  await lp10.pane.select(lp10.xl.context, lp10.xl.chart);
  await lp10.pane.pickRef();
  lp10.pane.matchRef();
  const ms = lp10.pane.cur.s;
  eq([ms.overrides, ms.gap, ms.legend, ms.legendPos, ms.axisMode, ms.gridlines, ms.decimals, ms.labels], [{ Revenue: 'AA0000', Cost: '00AA00' }, 120, true, 'right', 'hide', true, 1, true], 'look copied into the settings');
  eq(lp10.B.referencePatch({ series: [{ kind: 'line', fill: '#123456', line: '#123456', weight: 1, marker: 'Diamond' }], legend: { visible: false } }, { series: [{ name: 'A' }] }, {}).patch.lineWeight, 1, 'line weight and markers carried over');

  // 24. the panel's look: Restyle prints the ticket, a live change doesn't; the plate shows the chart's wall label
  const L11 = []; const lp11 = loadPane(refc, L11, 1.16);
  const d11 = lp11.w.document;
  await lp11.pane.select(lp11.xl.context, lp11.xl.chart);
  ok(!d11.getElementById('plate').classList.contains('empty') && /Broker chart/.test(d11.getElementById('sel').textContent), 'plate shows the selected chart');
  await lp11.pane.onRestyle();
  ok(/Broker chart/.test((d11.querySelector('#ticketSlot .ticket') || {}).textContent || ''), 'Restyle prints the ticket');
  d11.getElementById('ticketSlot').replaceChildren();
  lp11.pane.changed('gap');
  await new Promise((r) => setTimeout(r, 500));
  ok(!d11.querySelector('#ticketSlot .ticket'), 'a live change prints no ticket');
  ok(/Claude \+ Imran/.test(d11.querySelector('.ci-credit').textContent), 'credit line present');

  console.log('stand-in Excel checks passed:', pass);
})().catch((e) => { console.error('FAIL', e.stack); process.exit(1); });

function fs_write(doc) {
  require('fs').writeFileSync(__dirname + '/panel-dump.html', '<!doctype html>' + doc.documentElement.outerHTML);
}
