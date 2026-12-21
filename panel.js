/* Chart Curator for Excel: the settings panel. Draws the Curator's settings for the selected chart in five tabs
   and hands every change to the task pane, which redraws the chart. Only what applies to the chart's type shows. */
/* global CurBridge */
(function () {
  'use strict';
  const B = CurBridge, C = B.C;
  let host = null, tab = 'chart';
  const TABS = [['chart', 'Chart'], ['colours', 'Colours'], ['labels', 'Labels'], ['axes', 'Axes'], ['layout', 'Layout']];

  /* ---------- tiny DOM helpers ---------- */
  function el(tag, attrs, kids) {
    const e = document.createElement(tag);
    Object.keys(attrs || {}).forEach((k) => {
      const v = attrs[k];
      if (v == null || v === false) return;
      if (k === 'text') e.textContent = v;
      else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), v);
      else e.setAttribute(k, v === true ? '' : v);
    });
    (kids || []).forEach((k) => { if (k) e.appendChild(typeof k === 'string' ? document.createTextNode(k) : k); });
    return e;
  }
  const get = (o, path) => path.split('.').reduce((a, k) => (a == null ? undefined : a[k]), o);
  function set(o, path, v) {
    const ks = path.split('.'), last = ks.pop();
    const at = ks.reduce((a, k) => (a[k] && typeof a[k] === 'object' ? a[k] : (a[k] = {})), o);
    at[last] = v;
  }
  let current = null;
  const cur = () => current || (host && host.cur);
  function change(path, v) { set(cur().s, path, v); host.changed(path.split('.')[0]); }

  // a labelled row
  const row = (label, ctl, hint) => el('div', { class: 'row' + (hint ? ' has-hint' : '') }, [el('span', { class: 'k', text: label }), ctl, hint ? el('p', { class: 'hint', text: hint }) : null]);
  const DEFAULTS = { axisMode: 'auto', markers: 'none', lineWeight: 1.5, gap: 70 };
  function seg(path, opts, conv) {
    const v0 = get(cur().s, path), v = v0 == null || v0 === '' ? DEFAULTS[path] : v0;
    return el('div', { class: 'seg', role: 'group' }, opts.map(([val, lab, tip]) => el('button', {
      type: 'button', 'aria-pressed': String(String(v) === String(val)), title: tip,
      onclick: () => change(path, conv ? conv(val) : val), text: lab
    })));
  }
  function check(path, label, onv, offv) {
    const v = get(cur().s, path);
    const on = onv === undefined ? !!v : v === onv;
    const id = 'c-' + path.replace(/\W/g, '-');
    return el('label', { class: 'check', for: id }, [
      el('input', { type: 'checkbox', id, checked: on, onchange: (e) => change(path, e.target.checked ? (onv === undefined ? true : onv) : (offv === undefined ? false : offv)) }),
      el('span', { text: label })]);
  }
  function select(path, opts, conv, value) {
    const v = value !== undefined ? value : get(cur().s, path);
    return el('select', { onchange: (e) => change(path, conv ? conv(e.target.value) : e.target.value) },
      opts.map(([val, lab]) => el('option', { value: String(val), selected: String(v == null ? '' : v) === String(val), text: lab })));
  }
  function numBox(path, ph) {
    const v = get(cur().s, path);
    return el('input', { class: 'num', inputmode: 'decimal', placeholder: ph || 'Auto', value: v == null ? '' : String(v),
      onchange: (e) => { const t = e.target.value.trim().replace(/,/g, ''); change(path, t === '' ? '' : isFinite(+t) ? +t : t); } });
  }
  function textBox(path, ph) {
    const v = get(cur().s, path);
    return el('input', { class: 'text-in', placeholder: ph || '', value: v == null ? '' : String(v), onchange: (e) => change(path, e.target.value) });
  }
  // links: adds carry a drawn plus, resets a drawn arrow, removals stay quiet
  const linkKind = (t) => (/^Add /.test(t) ? ' addl' : /^(Reset|Back to)/.test(t) ? ' reset' : /^Remove/.test(t) ? ' quiet' : '');
  const link = (text, fn) => el('button', { type: 'button', class: 'text' + linkKind(text), onclick: fn, text });
  const group = (title, kids) => el('div', { class: 'grp', role: 'group', 'aria-label': title }, [el('h3', { text: title })].concat(kids));

  /* ---------- what the chart is ---------- */
  function ctx() {
    const c = cur(), s = c.s, t = c.t;
    const type = B.effType(c.type, s), ct = type === 'bubble' ? 'scatter' : type;
    let m = null;
    try { m = C.model(t, ct, Object.assign({}, s, { sort: false })); } catch (e) { m = null; }
    const nSer = t.series.length;
    const barTypes = ['column', 'bar', 'stacked', 'stacked100'];
    const bars = m && m.combo ? m.combo.filter((x) => x.kind === 'bar').length : barTypes.includes(type) ? nSer : 0;
    const lines = type === 'line' || (m && m.combo && m.combo.some((x) => x.kind === 'line'));
    const stacked = type === 'stacked' || type === 'stacked100' || (type === 'combo' && !!s.comboStack);
    let years = null;
    try { years = C.cagrCats(t, ct, s, m); } catch (e) { years = null; }
    return { c, s, t, type, ct, m, nSer, bars, lines, stacked, years, barTypes };
  }

  /* ---------- the tabs ---------- */
  function chartTab(x) {
    const { s, t, type, nSer, bars, lines } = x, out = [];
    // series as bars or lines (turns a column chart into column + line)
    if ((x.barTypes.includes(type) || type === 'combo') && nSer > 1) {
      const kinds = t.series.map((ser, i) => (x.m && x.m.combo ? x.m.combo[i] : { kind: 'bar', axis: 1 }));
      out.push(group('Bars and lines', t.series.map((ser, i) => {
        const k = kinds[i], val = k.kind === 'line' ? (k.axis === 2 ? 'line2' : 'line') : 'bar';
        return row(ser.name, el('select', { onchange: (e) => {
          const combo = {};
          t.series.forEach((y, j) => { combo[y.name] = Object.assign({}, kinds[j]); });
          combo[ser.name] = e.target.value === 'bar' ? { kind: 'bar', axis: 1 } : { kind: 'line', axis: e.target.value === 'line2' ? 2 : 1 };
          change('combo', combo);
        } }, [['bar', 'Bars'], ['line', 'Line'], ['line2', 'Line, right axis']].map(([v, l]) => el('option', { value: v, selected: v === val, text: l }))));
      }).concat(type === 'combo' && bars > 1 ? [check('comboStack', 'Stack the bars')] : [], type === 'combo' ? [el('p', { class: 'hint', text: 'A line on the right axis gets its own scale, for a margin or a growth rate.' })] : [])));
    }
    if (bars || type === 'waterfall') {
      const kids = [row('Gap width', el('div', { class: 'pair' }, [seg('gap', [[50, '50'], [70, '70'], [100, '100']], Number), numBox('gap', '70')]), 'Gap between bars, as % of a bar.')];
      if (x.barTypes.includes(type)) kids.push(check('horiz', 'Horizontal bars'));
      if (type === 'bar' && nSer === 1) kids.push(check('sort', 'Sort largest first'), el('p', { class: 'hint', text: 'The chart reads a sorted copy on the hidden Curator data sheet; your cells keep their order.' }));
      out.push(group('Bars', kids));
    }
    if (lines) out.push(group('Lines', [
      row('Markers', seg('markers', [['none', 'None'], ['diamond', 'Diamond']])),
      row('Thickness', seg('lineWeight', [[1.5, '1.5 pt'], [1, '1 pt']], Number))]));
    if (type === 'area') out.push(group('Areas', [check('area100', '100% (shares of each period)')]));
    if (type === 'bubble') out.push(group('Bubbles', [row('Bubble size', numBox('bubbleScale', '100'), 'As % of Excel\u2019s size. Each bubble\u2019s area follows the third column.')]));
    if (type === 'waterfall') out.push(group('Waterfall', [
      row('Totals', select('wfTotals', [['firstlast', 'First and last bar'], ['first', 'First bar'], ['none', 'None']])),
      check('wfPct', 'Changes as % of the start', true, false),
      el('label', { class: 'check' }, [el('input', { type: 'checkbox', checked: s.wfZoom !== false, onchange: (e) => change('wfZoom', e.target.checked ? undefined : false) }), el('span', { text: 'Zoom in (axis starts above zero)' })]),
      el('p', { class: 'hint', text: 'Rows named \u201ctotal\u201d are always totals. Press Restyle after changing the numbers.' })]));
    if (x.years) out.push(cagrGroup(x));
    if (!out.length) out.push(el('p', { class: 'hint', text: 'Nothing to set here for this chart type.' }));
    return out;
  }

  function cagrGroup(x) {
    const { s, t } = x, c = s.cagr || {};
    const yrs = x.years.map((i) => [t.categories[i], t.categories[i]]);
    const kids = [check('cagr.on', 'Show CAGR')];
    if (c.on) {
      const from = c.from || yrs[0][0], to = c.to || yrs[yrs.length - 1][0];
      kids.push(row('Period 1', el('div', { class: 'pair' }, [select('cagr.from', yrs, null, from), select('cagr.to', yrs, null, to)])));
      if (x.stacked && x.bars > 1) kids.push(row('Show as', select('cagr.mode', [['segments', 'Per segment, beside the last bar'], ['arrow', 'One arrow, for the total']], null, c.mode || 'segments')));
      else if (x.bars > 1) kids.push(row('Measured on', select('cagr.series', t.series.map((ser, i) => [i, ser.name]).filter((_, i) => !x.m.combo || x.m.combo[i].kind === 'bar'), Number, c.series | 0)));
      (c.extra || []).forEach((e, k) => {
        kids.push(row('Period ' + (k + 2), el('div', { class: 'pair' }, [
          select('cagr.extra.' + k + '.from', yrs, null, e.from || yrs[0][0]), select('cagr.extra.' + k + '.to', yrs, null, e.to || yrs[yrs.length - 1][0]),
          link('Remove', () => { const ex = (s.cagr.extra || []).slice(); ex.splice(k, 1); change('cagr.extra', ex); })])));
      });
      if ((c.extra || []).length < C.CAGR_MAX - 1) kids.push(link('Add a period', () => {
        const n = yrs.length, ex = (c.extra || []).slice();
        ex.push({ from: yrs[Math.max(0, Math.floor(n / 2))][0], to: yrs[n - 1][0] });
        change('cagr.extra', ex);
      }));
    }
    return group('Growth', kids);
  }

  function coloursTab(x) {
    const { s, t, type } = x, out = [];
    const pal = s.palette === 'distinct' && s.one ? 'one:' + s.one : s.palette || 'distinct';
    out.push(group('Colour set', [row('Use', el('select', { onchange: (e) => {
      const v = e.target.value;
      if (v.indexOf('one:') === 0) {
        const hex = v.slice(4), ov = {};
        (x.m ? x.m.colours.names : t.series.map((y) => y.name)).forEach((n) => { if (!C.otherOf(s, n)) ov[n] = hex; });
        s.one = hex; s.overrides = ov; change('palette', 'distinct');
      } else { if (s.one) { s.one = null; s.overrides = {}; } change('palette', v); }
    } }, [['distinct', 'House colours'], ['sequential', 'Shades of one colour'], ['highlight', 'Highlight'], ['one:595959', 'Single colour: dark grey'], ['one:96C3E5', 'Single colour: light blue'], ['one:ACDAAD', 'Single colour: light green']]
      .map(([v, l]) => el('option', { value: v, selected: v === pal, text: l }))))]));
    if (s.palette === 'sequential') {
      const names = x.m ? x.m.colours.names : [];
      out.push(group('Shades', [
        el('div', { class: 'swatches', role: 'group' }, Object.keys(C.RAMPS).map((k) => el('button', { type: 'button', class: 'sw', title: k, 'aria-pressed': String(s.ramp === k), style: 'background:#' + C.RAMPS[k][2], onclick: () => change('ramp', k) }))),
        row('Shades go to', select('rampCount', [['', 'Every item']].concat(names.map((_, i) => [i + 1, 'The first ' + (i + 1)])), (v) => (v === '' ? 0 : Number(v)), s.rampCount || '')),
        check('reverse', 'Light first')]));
    }
    if (s.palette === 'highlight' && x.m) {
      const names = x.m.colours.names;
      const hi = Array.isArray(s.hiNames) ? s.hiNames : [names[Math.min(s.highlight || 0, names.length - 1)]];
      out.push(group('Highlight', [
        el('p', { class: 'hint', text: 'Keep in colour' }),
        el('div', { class: 'chips' }, names.map((n) => el('label', { class: 'check' }, [el('input', { type: 'checkbox', checked: hi.includes(n), onchange: (e) => {
          const next = names.filter((k) => (k === n ? e.target.checked : hi.includes(k)));
          change('hiNames', next);
        } }), el('span', { text: n })]))),
        row('Everything else', select('hiRest', [['greys', 'Greys, light to dark'], ['grey', 'One light grey'], ['black', 'Black']], null, s.hiRest || 'greys'))]));
    }
    out.push(group('\u201cOthers\u201d', [row('Others in', select('others', [['grey', 'Dark grey'], ['black', 'Black'], ['off', 'Palette colour']], null, s.others || 'grey'))]));
    if (x.m && type !== 'waterfall') {
      const names = x.m.colours.names, list = x.m.colours.list;
      out.push(group('Change a colour', names.map((n, i) => {
        const own = s.overrides && s.overrides[n];
        return row(n, el('div', { class: 'pair' }, [
          el('input', { type: 'color', value: '#' + String(own || list[i] || '000000').toLowerCase(), onchange: (e) => { const ov = Object.assign({}, s.overrides); ov[n] = e.target.value.slice(1).toUpperCase(); change('overrides', ov); } }),
          own ? link('Reset', () => { const ov = Object.assign({}, s.overrides); delete ov[n]; change('overrides', ov); }) : null]));
      })));
    }
    const ref = host && host.ref, same = ref && ref.name === x.c.name && ref.sheet === x.c.sheet;
    out.push(group('Match another chart', [
      el('p', { class: 'hint', text: 'Copies another chart\u2019s colours, labels, number format, legend, axis, gridlines, gap and lines. Text stays in house style.' }),
      ref && !same ? row('Reference', el('span', { class: 'refname', text: ref.name + ', ' + ref.sheet })) : null,
      ref && !same ? el('button', { type: 'button', class: 'btn small', onclick: () => host.matchRef(), text: 'Copy its look to this chart' }) : null,
      link(same ? 'This chart is the reference' : 'Use this chart as the reference', () => { if (!same) host.pickRef(); })]));
    return out;
  }

  function labelsTab(x) {
    const { s, t, type, ct } = x, out = [];
    const kids = [check('labels', 'Data labels')];
    if (s.labels) {
      const code = s.numFmt ? 'custom' : String(s.decimals | 0);
      kids.push(row('Format', el('select', { onchange: (e) => { const v = e.target.value; if (v === 'custom') change('numFmt', s.numFmt || '#,##0.0'); else { s.numFmt = ''; change('decimals', Number(v)); } } },
        [['0', '392 \u00b7 34%'], ['1', '392.0 \u00b7 34.2%'], ['2', '392.00 \u00b7 34.25%'], ['custom', 'Custom\u2026']].map(([v, l]) => el('option', { value: v, selected: v === code, text: l })))));
      if (s.numFmt) kids.push(row('Excel code', textBox('numFmt', '#,##0.0,,"mn"'), 'e.g. #,##0.0,,"mn" or 0.0"x" or +0.0%;-0.0%'));
      const pos = C.LABEL_POS[ct] || [];
      if (pos.length > 1) kids.push(row('Position', select('labelPos', pos.map((p) => [p, C.POS_NAMES[p] || p]), null, C.labelPos(ct, s))));
      if (x.stacked && type !== 'stacked100' && x.bars > 1) {
        kids.push(row('Stack totals', select('totals', [['off', 'Off'], ['add', 'Totals and segment labels'], ['only', 'Totals only']], null, s.totals || 'off')));
        if (s.totals && s.totals !== 'off') kids.push(check('totRot', 'Turn totals 90\u00b0'));
      }
      if (x.nSer > 1 && type !== 'waterfall') kids.push(el('p', { class: 'hint', text: 'Label these series' }), el('div', { class: 'chips' }, t.series.map((ser) => el('label', { class: 'check' }, [
        el('input', { type: 'checkbox', checked: !(s.labelSeries && s.labelSeries[ser.name] === false), onchange: (e) => { const ls = Object.assign({}, s.labelSeries); if (e.target.checked) delete ls[ser.name]; else ls[ser.name] = false; change('labelSeries', ls); } }),
        el('span', { text: ser.name })]))));
      if (x.stacked || type === 'doughnut') kids.push(row('Labels that don\u2019t fit', select('smallLabels', [['auto', 'Hide'], ['3', 'Hide under 3% of the bar'], ['5', 'Hide under 5% of the bar'], ['10', 'Hide under 10% of the bar'], ['all', 'Show all']].concat(x.stacked && type !== 'combo' ? [['out', 'Move outside, with a line']] : []), null, s.smallLabels || 'auto')));
    }
    out.push(group('Data labels', kids));
    out.push(group('Numbers', [
      row('Units', select('scale', [[0, 'As in the cells'], [1, 'Thousands (k)'], [2, 'Millions (mn)'], [3, 'Billions (bn)']], Number, s.scale | 0)),
      row('Suffix', textBox('suffix', 'e.g. x')),
      check('brackets', 'Negatives in brackets')]));
    return out;
  }

  function axesTab(x) {
    const { s, type, ct } = x, out = [];
    if (ct === 'doughnut') return [el('p', { class: 'hint', text: 'A doughnut has no axes.' })];
    const tk = s.ticks || {};
    out.push(group('Value axis', [
      row('Axis labels', seg('axisMode', [['auto', 'Auto', 'Shown when some values have no label'], ['show', 'Show'], ['hide', 'Hide']])),
      check('gridlines', 'Gridlines'),
      row('From, to, step', el('div', { class: 'trio' }, [numBox('ticks.min'), numBox('ticks.max'), numBox('ticks.major')]), 'In the units the labels show.')].concat(
      x.m && x.m.secondary ? [row('Right axis', el('div', { class: 'trio' }, [numBox('ticks.min2'), numBox('ticks.max2'), numBox('ticks.major2')]))] : [],
      [link('Back to automatic', () => { const t2 = Object.assign({}, s.ticks); ['min', 'max', 'major', 'min2', 'max2', 'major2'].forEach((k) => delete t2[k]); change('ticks', t2); })])));
    if (type !== 'scatter' && type !== 'bubble') {
      const skip = tk.cats === false ? 'none' : tk.skip == null ? '' : String(tk.skip);
      out.push(group('Category axis', [
        row('Labels', el('select', { onchange: (e) => { const v = e.target.value; const t2 = Object.assign({}, s.ticks); if (v === 'none') t2.cats = false; else { delete t2.cats; t2.skip = v; } change('ticks', t2); } },
          [['', 'Auto'], ['1', 'Every one'], ['2', 'Every 2nd'], ['3', 'Every 3rd'], ['4', 'Every 4th'], ['6', 'Every 6th'], ['12', 'Every 12th'], ['none', 'None']].map(([v, l]) => el('option', { value: v, selected: v === skip, text: l })))),
        row('Label angle', select('ticks.rot', [['', 'Auto'], ['0', 'Flat'], ['45', '45\u00b0'], ['90', '90\u00b0']], null, tk.rot == null ? '' : String(tk.rot))),
        (() => {
          const di = C.dateInfo(x.t.categories), first = x.t.categories[0];
          if (!di) return null;
          return row('Dates as', select('catDate', [['', 'As in the cells (' + first + ')']].concat(di.fmts.map((f) => [f.k, C.formatCats([first], f.k)[0]])), null, s.catDate || ''), 'Written into the hidden Curator data sheet. Press Restyle after changing the dates.');
        })()]));
    }
    return out;
  }

  function layoutTab(x) {
    const { s, t, type } = x, out = [];
    out.push(group('Title and source', [row('Chart title', textBox('title', 'Leave blank for none')), row('Source', textBox('source', 'Leave blank for none'))]));
    const lp = [['top', 'The top'], ['right', 'The right'], ['bottom', 'The bottom']].concat(type === 'line' ? [['ends', 'End of each line']] : []);
    out.push(group('Legend', [check('legend', 'Show a legend')].concat(s.legend ? [row('Legend at', select('legendPos', lp, null, s.legendPos || 'top'))] : [])));
    const sz = Object.keys(B.SIZES).find((k) => Math.abs(B.SIZES[k][0] - s.width) < 0.15 && Math.abs(B.SIZES[k][1] - s.height) < 0.15) || '';
    out.push(group('Size', [
      el('div', { class: 'seg' }, Object.keys(B.SIZES).map((k) => el('button', { type: 'button', 'aria-pressed': String(sz === k), title: B.SIZES[k].join(' \u00d7 ') + ' cm',
        onclick: () => { s.width = B.SIZES[k][0]; s.sizeSet = true; change('height', B.SIZES[k][1]); }, text: k[0].toUpperCase() + k.slice(1) }))),
      row('Width, height', el('div', { class: 'pair', onchange: () => { s.sizeSet = true; } }, [numBox('width', 'cm'), numBox('height', 'cm')]), 'In cm.')]));
    if (type !== 'doughnut') {
      const hl = !s.highlight3 ? 'none' : s.noBox ? 'panel' : 'box';
      const kids = [row('Layout', el('select', { onchange: (e) => { const v = e.target.value; s.noBox = v === 'panel'; change('highlight3', v !== 'none'); } },
        [['none', 'None'], ['panel', 'Grey panel'], ['box', 'Grey panel + red dotted box']].map(([v, l]) => el('option', { value: v, selected: v === hl, text: l }))))];
      if (hl === 'box') kids.push(row('Box around', select('boxCat', t.categories.map((c, i) => [i, c]), (v) => { s.box = null; s.boxReset = true; return Number(v); }, s.boxCat | 0), 'Drag the box in Excel to fine-tune it; it stays where you leave it.'));
      out.push(group('Highlight', kids));
      const notes = Array.isArray(s.notes) ? s.notes : [];
      out.push(group('Notes', notes.map((n, k) => el('div', { class: 'note' }, [
        textBox('notes.' + k + '.text', 'Note text'),
        el('div', { class: 'pair' }, [
          select('notes.' + k + '.cat', t.categories.map((c) => [c, c]), (v) => { n.reset = true; n.nx = null; n.ny = null; return v; }),
          t.series.length > 1 ? select('notes.' + k + '.ser', t.series.map((y) => [y.name, y.name]), (v) => { n.reset = true; n.nx = null; n.ny = null; return v; }) : null]),
        el('div', { class: 'pair' }, [check('notes.' + k + '.bold', 'Bold'), link('Remove', () => { const ns = notes.slice(); ns.splice(k, 1); change('notes', ns); })])])).concat([
        link('Add a note', () => change('notes', notes.concat([{ text: 'Note', cat: t.categories[t.categories.length - 1], ser: t.series[0] && t.series[0].name }]))),
        el('p', { class: 'hint', text: 'Notes sit above the bar or point they\u2019re about. Drag one in Excel and it stays put.' })])));
    }
    out.push(link('Reset this chart\u2019s settings', () => { const c = cur(); Object.keys(c.s).forEach((k) => delete c.s[k]); host.changed('reset'); }));
    return out;
  }

  /* ---------- draw ---------- */
  function render(c) {
    current = c;
    const sel = document.getElementById('sel'), meta = document.getElementById('selMeta'), body = document.getElementById('tabsBody'), bar = document.getElementById('tabs');
    const no = document.getElementById('selNo'), plate = document.getElementById('plate');
    if (!body) return;
    if (plate) plate.classList.toggle('empty', !c);
    if (no) no.textContent = c ? (c.sheet || 'Selected chart') : 'Selected chart';
    body.innerHTML = '';
    bar.innerHTML = '';
    if (!c) { sel.textContent = 'No chart selected'; meta.textContent = 'Click a chart in the sheet.'; bar.hidden = true; return; }
    const type = B.effType(c.type, c.s);
    sel.textContent = c.name;
    meta.textContent = (type ? (C.TYPES[type] || (type === 'bubble' ? 'Bubble' : type)) : 'A chart type with no house style') + ', ' + c.t.series.length + ' series';
    if (!c.type) { bar.hidden = true; return; }
    bar.hidden = false;
    TABS.forEach(([k, l]) => bar.appendChild(el('button', { type: 'button', role: 'tab', 'aria-selected': String(tab === k), onclick: () => { tab = k; render(cur()); }, text: l })));
    const x = ctx();
    const kids = { chart: chartTab, colours: coloursTab, labels: labelsTab, axes: axesTab, layout: layoutTab }[tab](x);
    kids.forEach((k) => body.appendChild(k));
  }

  window.CurPanel = { bind(h) { host = h; }, render };
})();
