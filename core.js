/* Chart Curator core: parse pasted data, profile it, suggest charts, build a styled native PowerPoint chart.
   Runs in the browser (window.ChartCore) and in Node (module.exports) so it can be tested. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ChartCore = factory();
})(this, function () {
  'use strict';

  /* ---------- House style ---------- */
  // Sampled from Imran's template Theme Colors screenshot (11 Dec 2026). Confirm against PowerPoint's exact values.
  const THEME = {
    bg1: 'FFFFFF', tx1: '000000', bg2: 'E2EDD7', tx2: '2B3889',
    accents: ['419243', 'FFD967', '509CD5', '2B3889', 'CCC6E2', '9F7FBA']
  };
  // Each theme column, darkest to lightest: darker 50%, darker 25%, base, lighter 40%, lighter 60%, lighter 80%
  const RAMPS = {
    green:  ['204921', '306D32', '419243', '82C784', 'ACDAAD', 'D5ECD6'],
    yellow: ['B38600', 'FFC20D', 'FFD967', 'FFE8A3', 'FFEFC2', 'FFF7E0'],
    blue:   ['1C4F76', '2A77B1', '509CD5', '96C3E5', 'B9D7EE', 'DCEBF6'],
    navy:   ['151C44', '202A66', '2B3889', '6876CF', '9AA4DF', 'CCD1EF'],
    purple: ['503665', '785298', '9F7FBA', 'C5B2D5', 'D8CBE3', 'EBE5F1'],
    grey:   ['262626', '3F3F3F', '595959', '7F7F7F', 'A5A5A5', 'D8D8D8']
  };
  // Distinct: the six accents in theme order, then their darker 25% and lighter 40% shades
  const DISTINCT = THEME.accents
    .concat(['306D32', 'FFC20D', '2A77B1', '202A66', '8D7FBE', '785298'])
    .concat(['82C784', 'FFE8A3', '96C3E5', '6876CF', 'D8CBE3', 'C5B2D5']);
  // Lines need stronger contrast on white, so the pale accents (yellow, lavender) move later
  // line markers (Imran, 14 Dec): none, or a diamond a couple of sizes up from PowerPoint's 5, white inside, outlined in the line's own colour
  const LINE_SAFE = { '509CD5': '2A77B1', 'FFD967': 'B38600', 'FFC20D': 'B38600', 'CCC6E2': '8D7FBE' };
  const MARKER = { size: 7, pt: 1.5, fill: 'FFFFFF' };
  const MARKERS = ['none', 'diamond'];
  const markerOf = (s) => (s && s.markers === 'diamond' ? 'diamond' : 'none');
  // line thickness (Imran, 14 Dec): 1.5pt, or 1pt; a diamond's outline matches its line
  const LINE_WEIGHTS = [1.5, 1];
  const lineWeightOf = (s) => (s && +s.lineWeight === 1 ? 1 : 1.5);
  const markOpts = (s) => (markerOf(s) === 'diamond' ? { lineDataSymbol: 'diamond', lineDataSymbolSize: MARKER.size, lineDataSymbolLineSize: lineWeightOf(s) } : { lineDataSymbol: 'none' });
  const LINE_DISTINCT = ['419243', '2B3889', '9F7FBA', 'B38600', '2A77B1', '306D32', '8D7FBE', '1C4F76', '785298', '204921'];
  const MUTED = 'BFBFBF';
  const STYLE = { font: 'Roboto Condensed', size: 10, titleSize: 11, text: '000000', axisLine: 'BFBFBF', grid: 'E5E5E5', outline: 'FFFFFF', outlinePt: 0.75 };
  // Waterfall: increases, decreases and total bars
  const WF = { up: 'C9E6C1', down: 'F6D0CB', total: '595959' };   // pale green, pale rose, dark grey (Imran, 13 Dec)
  // Highlight layout, bottom to top: light grey panel, white box with a red round-dot outline (as SlideTidy's Cherry Box), then the chart
  const CAGR_STYLE = { line: '595959', pt: 1 };                    // the elbow and its box: dark grey, 1pt
  const HIGHLIGHT = { panel: 'F2F2F2', boxFill: 'FFFFFF', line: 'FF0000', linePt: 1.5 };

  /* ---------- Parsing ---------- */
  const YEARISH = /^(?:(?:fy|cy)\s?'?\d{2,4}[a-z]?|[1-4]\s?[qh]\s?'?\d{2,4}[a-z]?|[qh][1-4]\s?(?:fy|cy)?'?\d{2,4}[a-z]?|(?:19|20)\d{2}\s?[aefpb]?|(?:19|20)\d{2}\s?[-\/]\s?\d{2,4}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s\-\/']*\d{2,4}|\d{1,2}[\/\-]\d{4}|\d{4}[\/\-]\d{1,2}(?:[\/\-]\d{1,2})?|\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})$/i;
  const isTimeLabel = (s) => YEARISH.test(String(s).trim());

  /* ---------- Dates on the category axis (Imran, 17 Dec) ----------
     Reads the date labels as pasted (Excel copies what the cell shows) and writes them in one chosen style.
     Day-first for slashes (as in Malaysia and the UK) unless the day can only be the second number.
     A label too coarse for a style (a quarter asked to show a month) keeps its own text. */
  const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const MON_FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const monOf = (w) => { const i = MON.indexOf(String(w).slice(0, 3).toLowerCase()); return i < 0 ? null : i + 1; };
  const yr = (y) => { y = +y; return y < 100 ? 2000 + y : y; };
  const okDate = (o) => (o.y >= 1900 && o.y <= 2100 && (o.m == null || (o.m >= 1 && o.m <= 12)) && (o.d == null || (o.d >= 1 && o.d <= 31)) ? o : null);
  function readDate(label) {
    const v = String(label == null ? '' : label).trim();
    if (!v) return null;
    let m;
    if ((m = /^((?:19|20)\d{2})\s*([AEFPB]?)$/i.exec(v))) return okDate({ y: +m[1], m: null, d: null, q: null, prec: 'year', tail: m[2] || '' });
    if ((m = /^(?:fy|cy)\s*['’]?\s*(\d{4}|\d{2})\s*([AEFPB]?)$/i.exec(v))) return okDate({ y: yr(m[1]), m: null, d: null, q: null, prec: 'year', tail: m[2] || '' });
    if ((m = /^((?:19|20)\d{2})[-\/.](\d{1,2})[-\/.](\d{1,2})(?:[T\s].*)?$/.exec(v))) return okDate({ y: +m[1], m: +m[2], d: +m[3], prec: 'day' });
    if ((m = /^((?:19|20)\d{2})[-\/.](\d{1,2})$/.exec(v))) return okDate({ y: +m[1], m: +m[2], d: null, prec: 'month' });
    if ((m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2}|\d{4})$/.exec(v))) {
      let a = +m[1], b = +m[2]; if (b > 12 && a <= 12) [a, b] = [b, a];
      return okDate({ y: yr(m[3]), m: b, d: a, prec: 'day' });
    }
    if ((m = /^(\d{1,2})[-\/.]((?:19|20)\d{2})$/.exec(v))) return okDate({ y: +m[2], m: +m[1], d: null, prec: 'month' });
    if ((m = /^(\d{1,2})[\s\-\/.]*([a-z]{3,9})\.?[\s\-\/.,']*(\d{2}|\d{4})$/i.exec(v)) && monOf(m[2])) return okDate({ y: yr(m[3]), m: monOf(m[2]), d: +m[1], prec: 'day' });
    if ((m = /^([a-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/i.exec(v)) && monOf(m[1])) return okDate({ y: +m[3], m: monOf(m[1]), d: +m[2], prec: 'day' });
    if ((m = /^([a-z]{3,9})\.?[\s\-\/.,']*(\d{2}|\d{4})$/i.exec(v)) && monOf(m[1])) return okDate({ y: yr(m[2]), m: monOf(m[1]), d: null, prec: 'month' });
    if ((m = /^q([1-4])\s*(?:fy|cy)?\s*['’]?\s*(\d{2}|\d{4})$/i.exec(v)) || (m = /^([1-4])\s*q\s*['’]?\s*(\d{2}|\d{4})$/i.exec(v))) return okDate({ y: yr(m[2]), q: +m[1], m: null, d: null, prec: 'quarter' });
    if ((m = /^((?:19|20)\d{2})\s*[-\s]?\s*q([1-4])$/i.exec(v))) return okDate({ y: +m[1], q: +m[2], m: null, d: null, prec: 'quarter' });
    return null;
  }
  const PREC = { year: 0, quarter: 1, month: 2, day: 3 };
  // the styles on offer, each with how fine a date it needs
  const DATE_FMTS = [
    { k: 'mmm-yy', ex: 'Jan-24', need: 'month' }, { k: 'mmm yyyy', ex: 'Jan 2024', need: 'month' }, { k: 'mmmm yyyy', ex: 'January 2024', need: 'month' },
    { k: 'mm/yyyy', ex: '01/2024', need: 'month' }, { k: 'd mmm yy', ex: '31 Jan 24', need: 'day' }, { k: 'dd/mm/yyyy', ex: '31/01/2024', need: 'day' },
    { k: 'q yy', ex: 'Q1 24', need: 'quarter' }, { k: 'q yyyy', ex: 'Q1 2024', need: 'quarter' }, { k: 'nqyy', ex: '1Q24', need: 'quarter' },
    { k: 'yyyy', ex: '2024', need: 'year' }, { k: 'fyyy', ex: 'FY24', need: 'year' }];
  const p2 = (n) => String(n).padStart(2, '0');
  function writeDate(o, k) {
    const f = DATE_FMTS.find((x) => x.k === k); if (!o || !f || PREC[o.prec] < PREC[f.need]) return null;
    const q = o.q || (o.m ? Math.ceil(o.m / 3) : null), yy = p2(o.y % 100), M = o.m ? MON_FULL[o.m - 1] : '';
    switch (k) {
      case 'mmm-yy': return M.slice(0, 3) + '-' + yy;
      case 'mmm yyyy': return M.slice(0, 3) + ' ' + o.y;
      case 'mmmm yyyy': return M + ' ' + o.y;
      case 'mm/yyyy': return p2(o.m) + '/' + o.y;
      case 'd mmm yy': return o.d + ' ' + M.slice(0, 3) + ' ' + yy;
      case 'dd/mm/yyyy': return p2(o.d) + '/' + p2(o.m) + '/' + o.y;
      case 'q yy': return 'Q' + q + ' ' + yy;
      case 'q yyyy': return 'Q' + q + ' ' + o.y;
      case 'nqyy': return q + 'Q' + yy;
      case 'yyyy': return o.y + (o.tail || '');
      case 'fyyy': return 'FY' + yy + (o.tail || '');
    }
    return null;
  }
  // how the categories read as dates: null when fewer than 60% are dates; else the finest level most of them reach and the styles that suit it
  function dateInfo(cats) {
    const ds = (cats || []).map(readDate), n = ds.filter(Boolean).length;
    if (!cats || !cats.length || n < Math.max(2, cats.length * 0.6)) return null;
    const lv = Math.min(...ds.filter(Boolean).map((o) => PREC[o.prec]));
    const prec = Object.keys(PREC).find((k) => PREC[k] === lv);
    return { prec, fmts: DATE_FMTS.filter((f) => PREC[f.need] <= lv) };
  }
  // the labels in a chosen style; one that isn't a date, or is too coarse, keeps its own text
  function formatCats(cats, k) {
    if (!k) return cats.slice();
    return cats.map((c) => { const w = writeDate(readDate(c), k); return w == null ? c : w; });
  }

  function splitLine(line, d) {
    if (d === '\t') return line.split('\t');
    const out = []; let cur = ''; let q = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (q) {
        if (c === '"' && line[i + 1] === '"') { cur += '"'; i++; }
        else if (c === '"') q = false;
        else cur += c;
      } else if (c === '"') q = true;
      else if (c === d) { out.push(cur); cur = ''; }
      else cur += c;
    }
    out.push(cur);
    return out;
  }

  function toGrid(text) {
    const lines = String(text).replace(/\r\n?/g, '\n').split('\n');
    const sample = lines.slice(0, 20).join('\n');
    const d = sample.includes('\t') ? '\t'
      : (sample.split(';').length > sample.split(',').length ? ';' : ',');
    let grid = lines.map((l) => splitLine(l, d).map((c) => c.trim()));
    grid = grid.filter((r) => r.some((c) => c !== ''));
    if (!grid.length) return [];
    const w = Math.max(...grid.map((r) => r.length));
    grid = grid.map((r) => { const x = r.slice(); while (x.length < w) x.push(''); return x; });
    // drop fully empty columns
    const keep = [];
    for (let j = 0; j < w; j++) if (grid.some((r) => r[j] !== '')) keep.push(j);
    return grid.map((r) => keep.map((j) => r[j]));
  }

  // Returns {v:number|null, pct:boolean, ok:boolean}. ok=false means it is text.
  // Copes with brackets for negatives, unicode minus, currency signs and codes, units (mn, bn, %, x, pp, bps),
  // thousands separators, footnote marks (*, †, ¹, (a), [1]), "c." or "~" in front, and Excel errors (treated as blank).
  const BLANK_RE = /^(?:-|–|—|n\/?a|na|nm|n\.m\.|n\.a\.|\.\.|x|nil|#n\/a|#div\/0!|#value!|#ref!|#num!|#name\?|#null!|#calc!|#spill!)$/i;
  function parseNum(raw) {
    let s = String(raw == null ? '' : raw).replace(/[   ]/g, ' ').trim();
    if (s === '' || BLANK_RE.test(s)) return { v: null, pct: false, ok: true, blank: true };
    let neg = false, pct = false;
    s = s.replace(/[*†‡§¹²³⁴⁵⁶⁷⁸⁹⁰]+$/, '').replace(/\s*(?:\([a-z]\)|\[\d{1,2}\])$/i, '').trim();
    s = s.replace(/^(?:~|≈|c\.|ca\.|approx\.?)\s*/i, '');
    s = s.replace(/^[−–—]/, '-').replace(/^\+/, '');
    let m = s.match(/^\((.*)\)\s*(%?)$/);
    if (m) { neg = true; s = m[1] + m[2]; }
    if (/^-/.test(s)) { neg = !neg; s = s.slice(1).trim(); }
    s = s.replace(/^(?:[a-z]{0,3}\$|[£€¥₹]|(?:usd|sgd|eur|gbp|myr|rm|aud|hkd|jpy|cny|rmb|inr|idr|thb|php|krw|twd)\b)\s*/i, '');
    if (/%$/.test(s)) { pct = true; s = s.slice(0, -1).trim(); }
    let suffix = '';
    s = s.replace(/\s*(mn|m|bn|b|k|x|tn|pp|ppt|bps|bp)$/i, (all, u) => { suffix = u.toLowerCase(); return ''; });
    if (/^\((.*)\)$/.test(s)) { neg = !neg; s = s.slice(1, -1); }
    if (/^-/.test(s)) { neg = !neg; s = s.slice(1); }
    s = s.replace(/[\s,']/g, '');
    if (!/^\d*\.?\d+(e[-+]?\d+)?$/i.test(s)) return { v: null, pct: false, ok: false };
    let v = parseFloat(s);
    if (neg) v = -v;
    if (pct) v = v / 100;
    return { v, pct, ok: true, suffix };
  }

  function decimalsOf(raw) {
    const s = String(raw).replace(/[,%\s()]/g, '');
    const m = s.match(/\.(\d+)/);
    return m ? m[1].length : 0;
  }

  /* ---------- Cleaning messy pastes ---------- */
  // Finds the table inside a paste: skips titles, notes and section rows, joins two-row headers,
  // merges label columns, drops unit and comment columns and totals that add up the others.
  const NOTE_RE = /^(?:sources?|notes?|nb|n\.b\.|\*|†|‡|\(\w\)|\[\d+\]|\d\)|e\s*=|f\s*=|estimates?|figures|data|all figures|unaudited|excl|incl)\b|^\*|^(?:source|note)\s*:/i;
  const UNIT_CELL = /^\(?(?:[a-z]{0,3}\$|rm|us\$|s\$|£|€)?\s?(?:mn|m|bn|b|k|tn|%|x|pp|bps|units?|times)\)?$/i;
  const TOTALISH = /^(?:grand\s+)?total\b|^sum$|^all$/i;
  function plainYear(c) { return /^(?:19|20)\d{2}$/.test(String(c).trim()); }
  function kindOf(c) {
    if (c === '') return 'blank';
    if (isTimeLabel(c) && !plainYear(c)) return 'time';
    const p = parseNum(c);
    if (p.blank) return 'dash';
    return p.ok ? 'num' : 'text';
  }
  function unitFrom(text) {
    const m = String(text || '').match(/(?:^|[\s(\/,])(?:[a-z]{0,3}\$|rm|£|€)?\s?(mn|m|bn|b|k|tn|million|billion|thousand)\)?(?:$|[\s),])/i);
    if (!m) return '';
    const u = m[1].toLowerCase();
    return { m: 'mn', million: 'mn', b: 'bn', billion: 'bn', thousand: 'k' }[u] || u;
  }

  function cleanGrid(grid) {
    const notes = [];
    let title = '', unit = '';
    if (!grid.length) return { grid, notes, title, unit };
    const W = grid[0].length;
    const kinds = grid.map((r) => r.map(kindOf));
    const filled = (r) => r.filter((c) => c !== '').length;
    // a row of periods (2021, 2022, 2025E, FY24, 1Q25 ...) is a header even though years look like numbers
    const isTimeRow = (i) => {
      const r = grid[i], cells = r.map((c, j) => ({ c, j })).filter((x) => x.c !== '');
      const tm = cells.filter((x) => isTimeLabel(x.c));
      if (tm.length < 2) return false;
      const rest = cells.filter((x) => !isTimeLabel(x.c));
      if (rest.some((x) => kindOf(x.c) === 'num') || rest.length > tm.length) return false;
      const yrs = tm.filter((x) => plainYear(x.c)).map((x) => +x.c);
      if (yrs.length === tm.length) {   // plain years only: they must step evenly (repeats allowed, as under a merged header)
        const u = Array.from(new Set(yrs)).sort((a, b) => a - b);
        const d = u.slice(1).map((y, k) => y - u[k]);
        if (u.length < 2 || !d.every((x) => x === d[0] && x <= 5)) return false;
        if (yrs.length % u.length || u.some((y) => yrs.filter((z) => z === y).length !== yrs.length / u.length)) return false;
      }
      return true;
    };
    const numCount = (i) => kinds[i].filter((k) => k === 'num').length;
    const isData = (i) => {
      if (isTimeRow(i)) return false;
      const n = numCount(i), f = filled(grid[i]), d = kinds[i].filter((k) => k === 'dash').length;
      if (n === 0) return false;
      if (n === 1 && f === 1 && grid.length > 2) return false;      // a lone number: page numbers, a stray figure
      return n + d >= (f - Math.min(2, f - n - d)) * 0.6;
    };
    const dataRows = grid.map((_, i) => i).filter(isData);
    if (!dataRows.length) return { grid, notes, title, unit };
    // the main block: from the first data row to the last one before the trailing notes
    let first = dataRows[0], last = dataRows[dataRows.length - 1];
    // header: the nearest row above the block with at least two cells, or a row of periods
    let h = -1;
    for (let i = first - 1; i >= 0; i--) { if (isTimeRow(i) || filled(grid[i]) >= 2) { h = i; break; } }
    let headerRow;
    if (h >= 0) {
      headerRow = grid[h].slice();
      // two-row header: a sparse row just above (merged cells come through as one label then blanks)
      const up = h - 1;
      if (up >= 0 && filled(grid[up]) >= 1 && filled(grid[up]) < filled(grid[h]) && !NOTE_RE.test(grid[up].find((c) => c) || '')) {
        const top = grid[up].slice(); let carry = '';
        const startCol = grid[up].findIndex((c) => c !== '');
        if (startCol > 0 || filled(grid[up]) >= 2) {
          for (let j = 0; j < W; j++) { if (top[j]) carry = top[j]; else if (j > startCol && startCol >= 0) top[j] = carry; }
          headerRow = headerRow.map((c, j) => (top[j] && j >= Math.max(1, startCol) ? (top[j] + ' ' + c).trim() : c));
          notes.push('Joined a two-row header into one.');
          grid[up].__used = true;
        }
      }
    }
    // title and other lines above the table
    const above = grid.slice(0, h >= 0 ? h : first).filter((r) => !r.__used);
    above.forEach((r) => {
      const t = r.filter((c) => c !== '').join(' ').trim();
      if (!t) return;
      if (!title && !NOTE_RE.test(t) && t.length <= 120) title = t;
      if (!unit) unit = unitFrom(t);
    });
    if (above.length) notes.push(above.length === 1 && title ? `Took “${title}” as the title.` : `Skipped ${above.length} line${above.length > 1 ? 's' : ''} above the table${title ? ` and used “${title}” as the title` : ''}.`);
    // rows inside the block that aren't data: section labels or a repeated header
    const body = [];
    let skippedInside = 0;
    for (let i = first; i <= last; i++) { if (isData(i)) body.push(grid[i]); else skippedInside++; }
    if (skippedInside) notes.push(`Left out ${skippedInside} section or label row${skippedInside > 1 ? 's' : ''} inside the table.`);
    const after = grid.length - 1 - last;
    if (after > 0) notes.push(`Left out ${after} note${after > 1 ? 's' : ''} under the table.`);
    // columns: leading label columns, number columns, then trailing unit or comment columns
    const colKinds = Array.from({ length: W }, (_, j) => {
      let n = 0, tx = 0, b = 0;
      body.forEach((r) => { const k = kindOf(r[j]); if (k === 'num' || k === 'dash') n++; else if (k === 'blank') b++; else tx++; });
      return { n, tx, b };
    });
    const isNumCol = (j) => colKinds[j].n > 0 && colKinds[j].n >= (colKinds[j].n + colKinds[j].tx) * 0.6;
    let labelCols = [], numCols = [], dropped = [];
    let seenNum = false;
    for (let j = 0; j < W; j++) {
      const timeCol = j === 0 && body.every((r) => isTimeLabel(r[0]) || r[0] === '');
      if (isNumCol(j) && !timeCol) { seenNum = true; numCols.push(j); }
      else if (!seenNum) { if (timeCol || colKinds[j].tx > 0 || (headerRow && headerRow[j])) labelCols.push(j); }
      else dropped.push(j);
    }
    // a column of the same unit for every row ("US$mn", "%") gives the unit and goes
    dropped.forEach((j) => {
      const vals = body.map((r) => r[j]).filter((c) => c);
      if (vals.length && vals.every((c) => UNIT_CELL.test(c) && c.toLowerCase() === vals[0].toLowerCase()) && !unit) unit = unitFrom(vals[0]) || (vals[0].includes('%') ? '%' : '');
    });
    if (dropped.length) notes.push(`Left out ${dropped.length} column${dropped.length > 1 ? 's' : ''} of text after the numbers.`);
    // blank number columns (a header with no figures under it)
    const emptyNum = numCols.filter((j) => body.every((r) => kindOf(r[j]) === 'blank' || kindOf(r[j]) === 'dash'));
    if (emptyNum.length) { numCols = numCols.filter((j) => !emptyNum.includes(j)); notes.push(`Left out ${emptyNum.length} empty column${emptyNum.length > 1 ? 's' : ''}.`); }
    if (!numCols.length) return { grid, notes: [], title: '', unit: '' };
    // label: merge several label columns, filling a parent label down over the rows it spans
    let labels;
    if (!labelCols.length) {
      labels = body.map((_, i) => String(i + 1));
    } else {
      const carry = labelCols.map(() => '');
      labels = body.map((r) => labelCols.map((j, k) => {
        if (r[j]) carry[k] = r[j];
        else if (k < labelCols.length - 1) return carry[k];
        return r[j];
      }).filter((x) => x).join(' – '));
      if (labelCols.length > 1) notes.push(`Joined ${labelCols.length} label columns into one.`);
    }
    let corner = headerRow ? labelCols.map((j) => headerRow[j]).filter((x) => x).join(' ') : '';
    let names = numCols.map((j, k) => (headerRow && headerRow[j]) || ('Series ' + (k + 1)));
    let rows = body.map((r, i) => [labels[i]].concat(numCols.map((j) => r[j])));
    if (!unit) unit = unitFrom(corner) || unitFrom(title);
    // totals that only add up the other rows or columns
    const val = (c) => parseNum(c).v || 0;
    const near = (a, b) => Math.abs(a - b) <= Math.max(1e-9, Math.abs(b) * 0.01 + 0.01);
    let totalCol = '', totalRowName = '';
    if (names.length >= 3) {
      const tc = names.findIndex((n) => TOTALISH.test(String(n).trim()));
      if (tc >= 0 && rows.every((r) => near(val(r[tc + 1]), r.slice(1).reduce((a, c, k) => (k === tc ? a : a + val(c)), 0)))) {
        notes.push(`Left out the “${names[tc]}” column, which adds up the others.`);
        totalCol = names[tc]; names.splice(tc, 1); rows = rows.map((r) => r.filter((_, k) => k !== tc + 1));
      }
    }
    if (rows.length >= 3 && names.length >= 2) {
      const tr = rows.findIndex((r) => TOTALISH.test(String(r[0]).trim()));
      if (tr >= 0 && names.every((_, k) => near(val(rows[tr][k + 1]), rows.reduce((a, r, i) => (i === tr ? a : a + val(r[k + 1])), 0)))) {
        notes.push(`Left out the “${rows[tr][0]}” row, which adds up the others.`);
        totalRowName = String(rows[tr][0]); rows.splice(tr, 1);
      }
    }
    // a check row with no label at the foot ("1  1" under a table of shares) that adds up the rows above
    if (rows.length >= 3) {
      const L = rows.length - 1, last = rows[L];
      const filled = last.slice(1).filter((c) => kindOf(c) === 'num');
      if (!String(last[0] || '').trim() && filled.length && names.every((_, k) => kindOf(last[k + 1]) !== 'num' || near(val(last[k + 1]), rows.reduce((a, r, i) => (i === L ? a : a + val(r[k + 1])), 0)))) {
        notes.push('Left out the unlabelled row at the foot, which adds up the rows above it.');
        rows.splice(L, 1);
      }
    }
    const blanks = rows.reduce((a, r) => a + r.slice(1).filter((c) => kindOf(c) === 'blank' || kindOf(c) === 'dash').length, 0);
    if (blanks) notes.push(`${blanks} cell${blanks > 1 ? 's are' : ' is'} blank or a dash and show${blanks > 1 ? '' : 's'} as a gap.`);
    return { grid: [[corner].concat(names)].concat(rows), notes, title, unit, totalCol, totalRow: totalRowName };
  }

  /* Grid -> table. transpose: undefined = auto, true/false = forced */
  function parse(text, opts) {
    opts = opts || {};
    let grid = Array.isArray(text) ? text : toGrid(text);
    let clean = { notes: [], title: '', unit: '' };
    if (!opts.raw) { clean = cleanGrid(grid.map((r) => r.slice())); grid = clean.grid; }
    if (grid.length < 2 || grid[0].length < 2) {
      return { error: 'Paste at least two rows and two columns: labels in the first row and first column, numbers in the rest.' };
    }
    const rows = grid.length, cols = grid[0].length;
    const body = grid.slice(1).map((r) => r.slice(1));
    const header = grid[0].slice(1);
    const side = grid.slice(1).map((r) => r[0]);
    // check the body is numeric
    let bad = 0, total = 0;
    body.forEach((r) => r.forEach((c) => { total++; if (!parseNum(c).ok) bad++; }));
    if (bad > total * 0.2) {
      return { error: 'Some cells in the body aren’t numbers. Keep labels only in the first row and first column.' };
    }
    const headerTime = header.filter(isTimeLabel).length >= Math.max(1, header.length * 0.6);
    const sideTime = side.filter(isTimeLabel).length >= Math.max(1, side.length * 0.6);
    let transpose;
    if (typeof opts.transpose === 'boolean') transpose = opts.transpose;
    else if (headerTime && !sideTime) transpose = true;      // years across the top: they are the categories
    else if (sideTime && !headerTime) transpose = false;
    else transpose = (cols - 1) > (rows - 1);                 // Excel's rule: series along the shorter side

    const cats = transpose ? header : side;
    const names = transpose ? side : header;
    const cell = (ci, si) => transpose ? body[si][ci] : body[ci][si];
    let pctCount = 0, numCount = 0, dec = 0; const sfx = {}; const pctNote = [];
    const series = names.map((name, si) => {
      let sp = 0, sn = 0;
      const values = cats.map((_, ci) => {
        const raw = cell(ci, si);
        const p = parseNum(raw);
        if (p.v != null) { if (p.suffix) sfx[p.suffix] = (sfx[p.suffix] || 0) + 1; sn++; numCount++; if (p.pct) { sp++; pctCount++; } dec = Math.max(dec, decimalsOf(raw)); }
        return p.v;
      });
      let isPct = sn > 0 && sp >= sn * 0.6;
      // a header that says % over plain numbers ("Margin (%)", "NIM %"): read them as percentages
      if (!opts.raw && !isPct && sp === 0 && sn > 0 && /(?:\(%\)|%\s*$|\bin %|\(% of [^)]*\))/i.test(String(name)) && values.every((v) => v == null || Math.abs(v) <= 100)) {
        // already fractions (0.32 for 32%, as Excel stores a % cell): keep them; else 32 means 32%
        const fr = values.every((v) => v == null || Math.abs(v) <= 1) && values.some((v) => v != null && v !== Math.round(v));
        if (!fr) values.forEach((v, k) => { if (v != null) values[k] = v / 100; });
        isPct = true; sp = sn; pctCount += sn; pctNote.push(name);
      }
      return { name: name || ('Series ' + (si + 1)), values, pct: isPct };
    });
    if (pctNote.length) clean.notes.push(`Read ${pctNote.map((n) => '“' + n + '”').join(' and ')} as percentages, from the header.`);
    let pct = numCount > 0 && pctCount >= numCount * 0.6;
    // shares stored as fractions with no % sign (0.46, 0.13 … adding up to 1): read as %
    if (!pct && !opts.raw && numCount >= 3) {
      const all = [].concat(...series.map((x) => x.values)).filter((v) => v != null);
      const inUnit = all.every((v) => v >= 0 && v <= 1) && all.some((v) => v > 0 && v < 1);
      const sumsCat = cats.every((_, ci) => { const c = series.map((x) => x.values[ci]).filter((v) => v != null); return c.length < 2 || Math.abs(c.reduce((a, v) => a + v, 0) - 1) <= 0.02; }) && series.length >= 2;
      const sumsSer = series.every((x) => { const c = x.values.filter((v) => v != null); return Math.abs(c.reduce((a, v) => a + v, 0) - 1) <= 0.02; }) && cats.length >= 2;
      if (inUnit && (sumsCat || sumsSer)) { pct = true; series.forEach((x) => { x.pct = true; }); clean.notes.push('Read the figures as shares, since they add up to 100%.'); }
    }
    return {
      categories: cats.map((c, i) => c || String(i + 1)),
      series,
      pct,
      decimals: Math.min(dec, 2),
      transposed: transpose,
      suffix: (Object.entries(sfx).find(([, n]) => n >= numCount * 0.6) || [''])[0],
      corner: grid[0][0] || '',
      notes: clean.notes, title: clean.title, unit: clean.unit,
      totalSeries: (transpose ? clean.totalRow : clean.totalCol) || ''   // a total of the series, left out by the tidy-up
    };
  }

  /* ---------- Profiling ---------- */
  function profile(t) {
    const vals = [].concat(...t.series.map((s) => s.values)).filter((v) => v != null);
    const nCat = t.categories.length, nSer = t.series.length;
    const time = t.categories.filter(isTimeLabel).length >= nCat * 0.6;
    const hasNeg = vals.some((v) => v < 0);
    const allPos = !hasNeg;
    const sums = t.categories.map((_, i) => t.series.reduce((a, s) => a + (s.values[i] || 0), 0));
    const target = t.pct ? 1 : 100;
    const shares = nSer >= 2 && allPos && sums.every((x) => Math.abs(x - target) <= target * 0.03);
    const single = nSer === 1 ? t.series[0].values.reduce((a, v) => a + (v || 0), 0) : 0;
    const singleShares = nSer === 1 && allPos && Math.abs(single - target) <= target * 0.03;
    const maxAbs = t.series.map((s) => Math.max(0, ...s.values.filter((v) => v != null).map(Math.abs)));
    const scaleRatio = nSer === 2 && Math.min(...maxAbs) > 0 ? Math.max(...maxAbs) / Math.min(...maxAbs) : 1;
    const mixedUnits = nSer === 2 && t.series[0].pct !== t.series[1].pct;
    const longLabels = Math.max(...t.categories.map((c) => String(c).length)) > 12;
    const bridge = nSer === 1 && nCat >= 3 && bridges(t.series[0].values);
    const totalLabels = nSer === 1 && t.categories.some((c) => TOTAL_RE.test(String(c)));
    // three or more series, exactly one of them a % (a growth rate beside the amounts): the % goes on its own axis as a line
    const pcts = t.series.filter((x) => x.pct).length, onePct = nSer >= 3 && pcts === 1;
    return { nCat, nSer, time, hasNeg, allPos, shares, singleShares, scaleRatio, mixedUnits, longLabels, bridge, totalLabels, onePct };
  }

  /* a row (series) that is the total of the others: by its name, and by its values adding up. Its index, or -1 */
  function totalRow(t) {
    if (!t || t.series.length < 3) return -1;
    const tol = Math.pow(10, -Math.max(0, Math.min(3, t.decimals | 0)));
    for (let i = 0; i < t.series.length; i++) {
      const x = t.series[i];
      if (x.pct || !(TOTALISH.test(String(x.name).trim()) || /\btotal\b/i.test(String(x.name)))) continue;
      const rest = t.series.filter((y, k) => k !== i && !y.pct && !/\btotal\b/i.test(String(y.name)));
      if (rest.length < 2) continue;
      let n = 0, ok = 0;
      x.values.forEach((v, c) => {
        if (v == null) return; n++;
        const sum = rest.reduce((a, y) => a + (y.values[c] || 0), 0);
        if (Math.abs(sum - v) <= Math.max(Math.abs(v) * 0.01, tol * rest.length * 0.51)) ok++;
      });
      if (n && ok >= n * 0.8) return i;
    }
    return -1;
  }
  /* the table with some rows (series) left out, by name; at least one row always stays */
  function keepSeries(t, off) {
    if (!t || !off || !off.length) return t;
    const series = t.series.filter((x) => !off.includes(x.name));
    if (!series.length) return t;
    let n = 0, np = 0;
    series.forEach((x) => x.values.forEach((v) => { if (v != null) { n++; if (x.pct) np++; } }));
    return Object.assign({}, t, { series, pct: n > 0 && np >= n * 0.6 });
  }

  /* ---------- Waterfall ---------- */
  const TOTAL_RE = /\b(?:sub-?\s?)?totals?\b/i;
  // the last value equals the first plus everything in between: a start-to-end bridge
  function bridges(v) {
    if (v.length < 3 || v[0] == null || v[v.length - 1] == null) return false;
    const mid = v.slice(1, -1).reduce((a, x) => a + (x || 0), 0);
    const scale = Math.max(...v.filter((x) => x != null).map(Math.abs)) || 1;
    return Math.abs(v[0] + mid - v[v.length - 1]) <= scale * 0.01 + 1e-9;
  }
  function wfTotalsMode(t) {
    const v = t.series[0].values, c = t.categories;
    if (bridges(v)) return 'firstlast';
    const first = String(c[0]).trim(), restTime = c.slice(1).filter(isTimeLabel).length;
    // a starting point: "Opening cash", "Base", or a period label ahead of items that aren't periods ("FY23" then drivers)
    if (/^(?:start|starting|open|opening|begin|beginning|base|baseline)\b/i.test(first)) return 'first';
    if ((isTimeLabel(first) || /^(?:fy|cy|[1-4][qh])\s?'?\d{2}/i.test(first)) && restTime === 0) return 'first';
    // items that build up to labelled totals start from the first line
    if (c.some((x) => TOTAL_RE.test(String(x)))) return 'first';
    return 'none';
  }
  // steps: each bar's kind, the running level it starts and ends at, and the number it stands for
  function waterfallSteps(cats, values, mode) {
    const n = values.length;
    let level = 0;
    return values.map((raw, i) => {
      const v = raw || 0;
      const isTotal = TOTAL_RE.test(String(cats[i])) || ((mode === 'firstlast' || mode === 'first') && i === 0) || (mode === 'firstlast' && i === n - 1);
      if (isTotal) { level = v; return { kind: 'total', start: 0, end: v, value: v }; }
      const start = level; level += v;
      return { kind: v >= 0 ? 'up' : 'down', start, end: level, value: v };
    });
  }
  // split each step into stacked parts: an invisible base, the visible bar and, when a bar crosses zero, its part below zero
  function waterfallParts(steps) {
    return steps.map((st) => {
      const lo = Math.min(st.start, st.end), hi = Math.max(st.start, st.end);
      if (st.kind === 'total') return { base: null, bar: st.end, below: null };
      if (lo >= 0) return { base: lo || null, bar: hi - lo, below: null };
      if (hi <= 0) return { base: hi || null, bar: lo - hi, below: null };
      return { base: null, bar: hi, below: lo, crosses: true };
    });
  }

  // waterfall labels: the change, signed, and its share of the starting total, e.g. "+12.4 (+5.2%)". Totals keep the plain number.
  // null means "use the number format"; lines splits the label in two when one line would spill past its bar's slot
  function wfLabels(m, s, pct) {
    const steps = m.steps || [], first = steps[0];
    const base = s.wfPct !== false && !pct && first && first.kind === 'total' && first.value ? Math.abs(first.value) : null;
    const band = Math.max(4, (s.width || 16) - 2) / Math.max(1, steps.length);
    return steps.map((st) => {
      if (base == null || st.kind === 'total') return null;
      const v = (st.value > 0 ? '+' : '') + formatValue(st.value, s, pct);
      const dp = labelDp(s), r = st.value / base * 100, p = '(' + (r > 0 ? '+' : r < 0 && Math.abs(r).toFixed(dp) !== (0).toFixed(dp) ? '-' : '') + grouped(r, dp) + '%)';
      const one = v + ' ' + p;
      return { one, lines: one.length * 0.17 <= band * 0.95 ? [one] : [v, p] };
    });
  }
  // dark bars (the grey totals) take white labels so they stay readable; the rest stay black
  const wfInk = (c) => labelOn(c);

  /* ---------- Suggestions ---------- */
  // bars run sideways: the horizontal bar chart, or a stacked or 100% stacked chart set to horizontal (Imran, 17 Dec)
  const horizOf = (type, s) => type === 'bar' || ((type === 'stacked' || type === 'stacked100') && !!(s && s.horiz));
  const TYPES = {
    column: 'Clustered column', stacked: 'Stacked column', stacked100: '100% stacked column',
    bar: 'Horizontal bar', line: 'Line', area: 'Area', scatter: 'Scatter', bubble: 'Bubble', doughnut: 'Doughnut', combo: 'Column + line', waterfall: 'Waterfall'
  };

  function lineSeriesIndex(t) {
    if (t.series[1].pct && !t.series[0].pct) return 1;
    if (t.series[0].pct && !t.series[1].pct) return 0;
    const m = t.series.map((s) => Math.max(...s.values.filter((v) => v != null).map(Math.abs)));
    return m[1] <= m[0] ? 1 : 0;
  }

  // combo: which series are bars and which a line, and which lines go on the right-hand axis
  function comboDefault(t) {
    const n = t.series.length;
    let li;
    if (n === 2) li = lineSeriesIndex(t);
    else { const pc = t.series.map((x, i) => (x.pct ? i : -1)).filter((i) => i >= 0); li = pc.length === 1 ? pc[0] : n - 1; }
    const mx = (x) => Math.max(0, ...x.values.filter((v) => v != null).map(Math.abs));
    const lm = mx(t.series[li]), om = Math.max(0, ...t.series.filter((_, i) => i !== li).map(mx));
    const diff = t.series.some((x, i) => i !== li && !!x.pct !== !!t.series[li].pct) || (lm > 0 && om > 0 && (om / lm >= 8 || lm / om >= 8));
    return t.series.map((x, i) => ({ kind: i === li ? 'line' : 'bar', axis: i === li && diff ? 2 : 1 }));
  }
  function comboOf(t, s) {
    const base = comboDefault(t), own = (s && s.combo) || {};
    return t.series.map((x, i) => {
      const o = own[x.name], kind = o && (o.kind === 'line' || o.kind === 'bar') ? o.kind : base[i].kind;
      const axis = kind === 'bar' ? 1 : o && (o.axis === 1 || o.axis === 2) ? o.axis : base[i].kind === 'line' ? base[i].axis : 1;
      return { kind, axis };
    }).map((c, i, all) => (all.some((x) => x.axis === 1) ? c : Object.assign({}, c, { axis: 1 })));
  }

  function suggest(t) {
    const p = profile(t);
    const unit = p.time ? 'period' : 'item';
    const c = [];
    const add = (type, score, why) => { if (score > 0) c.push({ type, label: TYPES[type], score, why }); };
    if (p.nSer === 2 && (p.mixedUnits || p.scaleRatio >= 8)) {
      const li = lineSeriesIndex(t);
      add('combo', 96, `${t.series[li].name} is on a different scale${p.mixedUnits ? ' (a %)' : ''} from ${t.series[1 - li].name}, so it sits on its own axis as a line.`);
    } else if (p.onePct && p.nCat >= 2) {
      const li = t.series.findIndex((x) => x.pct), rest = p.nSer - 1;
      add('combo', 95, `${t.series[li].name} is a %, so it sits on its own axis as a line, with the other ${rest} series ${rest >= 3 ? 'stacked as columns' : 'as columns'}.`);
    } else if (p.nSer >= 2 && p.nCat >= 2) {
      add('combo', 20, 'Columns with one or more series drawn as a line, on the same axis or a second one.');
    }
    if (p.nSer === 1 && p.nCat >= 3) {
      if (p.bridge) add('waterfall', 97, `${t.categories[p.nCat - 1]} equals ${t.categories[0]} plus the items in between, so a waterfall shows what moved it.`);
      else if (p.totalLabels) add('waterfall', 94, 'The items build up to totals, so a waterfall shows each step and the running total.');
      else if (p.hasNeg && !p.time) add('waterfall', 76, 'A mix of gains and losses: a waterfall shows how each one moves the running total.');
      else if (p.hasNeg) add('waterfall', 40, 'A waterfall shows how each period’s gain or loss moves the running total.');
      else add('waterfall', 14, 'A waterfall, if the items add up to a running total.');
    }
    if (p.time) {
      add('line', p.nCat >= 7 ? 90 : p.nCat >= 5 ? 62 : 30,
        `${p.nCat} periods: a line shows the trend and turning points more clearly than bars.`);
      add('column', p.nCat <= 8 && p.nSer <= 3 ? 86 : p.nCat <= 12 ? 55 : 25,
        p.nSer === 1 ? `With ${p.nCat} periods, columns make each period’s value easy to read off.`
          : `Side-by-side columns compare ${p.nSer} series within each period.`);
      if (p.nSer >= 2 && p.allPos) {
        add('stacked', p.shares ? 60 : 78, `Shows the total for each period and how it splits across ${p.nSer} parts.`);
        add('stacked100', p.shares ? 92 : 46, p.shares ? 'Each period adds up to 100%, so this shows how the mix shifts over time.'
          : 'Shows each part’s share of the total, so the mix is comparable across periods of different size.');
      }
      if (p.allPos) add('area', p.nSer >= 2 ? (p.nCat >= 8 ? 66 : 36) : (p.nCat >= 8 ? 40 : 18),
        p.nSer >= 2 ? `Stacked areas show the total over ${p.nCat} periods and how its parts build it up.` : 'An area shows the trend with the volume under it.');
      add('bar', 12, 'Horizontal bars, if the period labels need more room.');
    } else {
      add('bar', p.nSer === 1 ? 90 : p.longLabels ? 80 : 50,
        p.nSer === 1 ? `Sorted bars rank the ${p.nCat} items and leave room for long names.`
          : `Horizontal bars leave room for the item names while comparing ${p.nSer} series.`);
      add('column', p.nSer >= 2 && p.nSer <= 4 ? 82 : p.nSer === 1 && p.nCat <= 8 ? 72 : 45,
        p.nSer === 1 ? `Columns compare ${p.nCat} items side by side.` : `Side-by-side columns compare ${p.nSer} series across each item.`);
      if (p.nSer === 1 && p.singleShares && p.nCat >= 2 && p.nCat <= 7) {
        add('doughnut', 93, `${p.nCat} parts of one whole: a doughnut shows the split at a glance.`);
      }
      if (p.nSer >= 2 && p.allPos) {
        add('stacked', p.shares ? 58 : 70, `Shows each item’s total and how it splits across ${p.nSer} parts.`);
        add('stacked100', p.shares ? 90 : 48, p.shares ? 'Each item adds up to 100%, so this compares the mix directly.'
          : 'Shows each part’s share, so items of different size are comparable.');
      }
      if (p.nSer === 2 && p.nCat >= 4) add('scatter', 66, `Places each of the ${p.nCat} items by ${t.series[0].name} (across) and ${t.series[1].name} (up), so the outliers stand out.`);
      else if (p.nSer > 2 && p.nCat >= 4) add('scatter', 20, `A scatter of the first two columns: ${t.series[0].name} across, ${t.series[1].name} up.`);
      if (p.nCat >= 3 && bubbleOk(t)) add('bubble', p.nSer === 3 ? (t.series.some((x) => x.pct) && t.series.some((x) => !x.pct) ? 86 : 74) : 22, `Places each of the ${p.nCat} items by ${t.series[0].name} (across) and ${t.series[1].name} (up), with each bubble sized by ${t.series[2].name}.`);
      add('line', 10, 'A line, if the items have a natural order.');
    }
    c.sort((a, b) => b.score - a.score);
    const strong = c.filter((o) => o.score >= 25);
    return { profile: p, options: (strong.length >= 2 ? strong : c).slice(0, 3), all: c };
  }

  /* ---------- Colour ---------- */
  const hex2rgb = (h) => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
  const rgb2hex = (r) => r.map((x) => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, '0')).join('').toUpperCase();
  function luminance(h) {
    const [r, g, b] = hex2rgb(h).map((x) => { x /= 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); });
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }
  // a label on a fill is black or white, whichever stands out more (Imran, 14 Dec: "make labels white if the background is considered dark").
  // The two give equal contrast at a luminance of 0.179; below it white wins
  const DARK_FILL = 0.179;
  const labelOn = (c) => (c && /^[0-9a-f]{6}$/i.test(c) && luminance(c) < DARK_FILL ? 'FFFFFF' : STYLE.text);
  // a series name written in its line's colour: darkened, keeping the hue, until it reads at 4.5:1 on white
  function endInk(c) {
    if (!/^[0-9a-f]{6}$/i.test(c || '')) return STYLE.text;
    let rgb = hex2rgb(c);
    for (let k = 0; k < 40 && 1.05 / (luminance(rgb.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('')) + 0.05) < 4.5; k++) rgb = rgb.map((v) => v * 0.93);
    return rgb.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  /* legend (Imran, 14 Dec): on top by default, or on the right; a line chart can name each line at its right end instead */
  const LEGEND_POS = ['top', 'right', 'bottom', 'ends'];
  function legendPosOf(s, type) {
    if (type === 'doughnut') return 'right';
    const p = s && s.legendPos;
    if (p === 'ends') return type === 'line' ? 'ends' : 'top';
    return p === 'right' || p === 'bottom' ? p : 'top';
  }
  // a stack is drawn bottom up, so a legend at the side lists it top down: last series first
  const stackedLegend = (type, m) => type === 'stacked' || type === 'stacked100' || !!(m && m.stackBars);
  // room each side legend or end label takes, in units of the text size
  const sideRoom = (names, cwk) => Math.max(...names.map((n) => String(n).length)) * cwk;
  /* labels beside each other on one side: keep their order, move them apart to at least gap, and keep them within lo..hi
     (y grows downwards). When they cannot all fit they are spread evenly from lo to hi */
  function spreadY(ys, gap, lo, hi) {
    const ord = ys.map((y, i) => i).sort((a, b) => ys[a] - ys[b] || a - b), out = ys.slice();
    if (!ys.length) return out;
    if ((ys.length - 1) * gap > hi - lo) { ord.forEach((i, k) => { out[i] = ys.length === 1 ? (lo + hi) / 2 : lo + (hi - lo) * k / (ys.length - 1); }); return out; }
    let prev = -Infinity;
    ord.forEach((i) => { out[i] = Math.max(ys[i], lo, prev + gap); prev = out[i]; });
    let next = Infinity;
    for (let k = ord.length - 1; k >= 0; k--) { const i = ord[k]; out[i] = Math.min(out[i], hi, next - gap); next = out[i]; }
    return out;
  }

  function sequential(ramp, n, reverse) {
    const r = RAMPS[ramp] || RAMPS.navy;
    let out;
    if (n === 1) out = [r[2]];
    // the lighter-60% shade sits too close to its neighbours to tell apart (more so with colour blindness), so it is the one left out
    else if (n <= 5) out = { 2: [0, 5], 3: [0, 2, 5], 4: [0, 2, 3, 5], 5: [0, 1, 2, 3, 5] }[n].map((i) => r[i]);
    else if (n === 6) out = r.slice();
    else {
      out = Array.from({ length: n }, (_, i) => {
        const pos = i * 5 / (n - 1), a = Math.floor(pos), b = Math.min(5, a + 1), f = pos - a;
        const A = hex2rgb(r[a]), B = hex2rgb(r[b]);
        return rgb2hex(A.map((x, k) => x + (B[k] - x) * f));
      });
    }
    return reverse ? out.reverse() : out;
  }

  // "Others", "Other", "Rest of world", "All other", "Misc": shown in dark grey (or black) unless you pick a colour
  // also "Others (4)", "Others*", "Other countries", "Rest of World", "RoW", "Remainder", "Long tail"
  const OTHERS_RE = /^(?:others?|other\s.+|all\s+others?|rest(?:\s+of\s.+)?|remaining|remainder|misc\.?|miscellaneous|long\s+tail|unspecified|not\s+specified|unallocated|unknown|n\/?a|ro[wa])(?:\s*[([*].*|\s+\d.*|\s*[:\-\u2013]\s*.*)?$/i;
  const OTHERS = { grey: '595959', black: '000000' };
  const RAMP_ACCENT = { green: '419243', yellow: 'FFD967', blue: '509CD5', navy: '2B3889', purple: '9F7FBA' };
  // highlight: the picked items keep colour; the rest go grey, in shades from light to dark, one light grey, or black
  const HI_GREYS = ['D9D9D9', 'BFBFBF', 'A6A6A6', '8C8C8C', '737373'];
  function hiList(names, s) {
    const pick = Array.isArray(s.hiNames) ? names.map((n) => s.hiNames.includes(n)) : names.map((_, i) => i === Math.min(s.highlight || 0, names.length - 1));
    const lead = [String(s.hiColour || THEME.tx2).toUpperCase()].concat(DISTINCT.map((c) => c.toUpperCase()).filter((c) => c !== String(s.hiColour || THEME.tx2).toUpperCase()));
    const rest = names.map((_, i) => i).filter((i) => !pick[i]);
    const mode = s.hiRest || 'greys';
    const greys = mode === 'black' ? rest.map(() => '000000') : mode === 'grey' || rest.length < 2 ? rest.map(() => MUTED)
      : rest.map((_, j) => { const pos = j * (HI_GREYS.length - 1) / (rest.length - 1), a = Math.floor(pos), b = Math.min(HI_GREYS.length - 1, a + 1), f = pos - a;
        const A = hex2rgb(HI_GREYS[a]), B = hex2rgb(HI_GREYS[b]); return rgb2hex(A.map((x, k) => x + (B[k] - x) * f)); });
    const list = new Array(names.length); let k = 0;
    pick.forEach((p, i) => { if (p) list[i] = lead[k++ % lead.length]; });
    rest.forEach((i, j) => { list[i] = greys[j]; });
    return list;
  }
  const isOthers = (name) => OTHERS_RE.test(String(name == null ? '' : name).trim());
  // your own say wins: s.asOthers[name] true marks any item as Others, false unmarks one the label caught
  const otherOf = (s, name) => (s && s.asOthers && Object.prototype.hasOwnProperty.call(s.asOthers, name) ? !!s.asOthers[name] : isOthers(name));

  /* settings: {palette:'distinct'|'sequential'|'highlight', ramp, reverse, highlight:index, rampCount, others:'grey'|'black'|'off', overrides:{name:hex}} */
  function colours(t, type, s, steps) {
    const nSer = t.series.length, nCat = t.categories.length;
    const ov = s.overrides || {};
    const apply = (names, list) => list.map((c, i) => (ov[names[i]] && /^[0-9A-F]{6}$/i.test(ov[names[i]]) ? ov[names[i]].toUpperCase() : c));
    if (type === 'waterfall' && steps) {
      const kinds = steps.map((st) => st.kind);
      let map;
      if (s.palette === 'sequential') { const r = RAMPS[s.ramp] || RAMPS.navy; map = s.reverse ? { total: r[4], up: r[2], down: r[0] } : { total: r[0], up: r[2], down: r[4] }; }
      else map = WF;
      let list = kinds.map((k) => map[k]);
      if (s.palette === 'highlight') list = hiList(t.categories, s);
      return { perPoint: true, list: apply(t.categories, list), names: t.categories.slice() };
    }
    // scatter: every dot in one colour (each can have its own), or the highlight keeps chosen dots in colour (Imran, 17 Dec)
    if (type === 'scatter' || type === 'bubble') {
      const names = t.categories.slice();
      if (s.palette === 'highlight') return { perPoint: true, names, list: apply(names, hiList(names, Object.assign({}, s, { hiRest: s.hiRest || 'grey' }))) };
      const one = s.palette === 'sequential' ? sequential(s.ramp, 1, s.reverse)[0] : DISTINCT[2];
      return { perPoint: true, names, list: apply(names, names.map(() => one)) };
    }
    // one series of bars: colour bar by bar when one of them is Others or has a colour of its own
    const oneBars = nSer === 1 && type !== 'line' && type !== 'doughnut';
    const perPoint = type === 'doughnut' || (s.palette === 'highlight' && oneBars) ||
      (oneBars && s.palette !== 'highlight' && s.others !== 'off' && nCat > 1 && t.categories.some((c) => otherOf(s, c) || (ov[c] && /^[0-9A-F]{6}$/i.test(ov[c]))));
    const n = perPoint ? nCat : nSer;
    const names = perPoint ? t.categories.slice() : t.series.map((x) => x.name);
    if (s.palette === 'highlight') {
      return { perPoint, names, list: apply(names, hiList(names, s)) };
    }
    const othersOn = s.others !== 'off';
    const other = names.map((nm) => othersOn && n > 1 && otherOf(s, nm));
    const idx = names.map((_, i) => i).filter((i) => !other[i]);
    const list = new Array(n);
    if (perPoint && oneBars) {
      // the bars of one series keep one colour, as they would without an Others bar
      const one = s.palette === 'sequential' ? sequential(s.ramp, 1, s.reverse)[0] : (ov[t.series[0].name] || (type === 'line' || type === 'combo' ? LINE_DISTINCT : DISTINCT)[0]);
      idx.forEach((i) => { list[i] = String(one).toUpperCase(); });
    } else if (s.palette === 'sequential') {
      // shade the first k items in the ramp; any after that take the other palette colours, so one ramp can sit beside accents
      const k = s.rampCount ? Math.max(1, Math.min(idx.length, s.rampCount | 0)) : idx.length;
      const shades = sequential(s.ramp, k, s.reverse);
      const own = RAMP_ACCENT[s.ramp];
      const pool = (type === 'line' || type === 'combo' ? LINE_DISTINCT : DISTINCT).filter((c) => c !== own && !(RAMPS[s.ramp] || []).includes(c));
      idx.forEach((i, j) => { list[i] = j < k ? shades[j] : pool[(j - k) % pool.length]; });
    } else {
      const pool = type === 'line' || type === 'combo' ? LINE_DISTINCT : DISTINCT;
      // a series keeps its colour when another is left out: t.slots gives each its place in the full table
      const slot = (i, j) => (!perPoint && t.slots && t.slots[names[i]] != null ? t.slots[names[i]] : j);
      idx.forEach((i, j) => { list[i] = pool[slot(i, j) % pool.length]; });
    }
    other.forEach((o, i) => { if (o) list[i] = OTHERS[s.others] || OTHERS.grey; });
    return { perPoint, names, list: apply(names, list) };
  }

  /* ---------- Number format ---------- */
  // how many decimals labels show (Imran, 14 Dec: nearest unit or 1 dp, for values and percentages alike; 2 only where the table has them)
  const labelDp = (s) => Math.max(0, Math.min(3, s.decimals | 0));
  // a number with commas between thousands (1,234,567.8), the same in every browser
  const grouped = (x, d) => { const [a, b] = Math.abs(x).toFixed(d).split('.'); return a.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (b ? '.' + b : ''); };
  // scale: how many times to divide by 1,000 for display (1 = thousands, 2 = millions, 3 = billions). The data itself is unchanged.
  const scaleOf = (s) => Math.max(0, Math.min(3, s.scale | 0));
  const sfxCode = (s) => (s.suffix ? '"' + String(s.suffix).replace(/"/g, '') + '"' : '');
  /* a custom Excel number format for the labels (Imran, 19 Dec): the code goes to PowerPoint, Excel and Paste chart as typed,
     and the preview draws it with excelFormat below. Axes keep the preset formats */
  const plainOf = (s) => (s && s.numFmt ? Object.assign({}, s, { numFmt: '' }) : s);
  function splitSections(code) {
    const out = []; let cur = '', q = false;
    for (let i = 0; i < code.length; i++) {
      const ch = code[i];
      if (ch === '"') q = !q;
      if (ch === '\\' && !q && i + 1 < code.length) { cur += ch + code[++i]; continue; }
      if (ch === ';' && !q) { out.push(cur); cur = ''; continue; }
      cur += ch;
    }
    out.push(cur);
    return out;
  }
  // the common parts of Excel's number codes: sections (positive;negative;zero), 0 # ? digits, thousands commas, scaling commas, %, "text", \x, _x, [colour]
  function excelFormat(v, code) {
    if (v == null || !isFinite(v)) return '';
    const secs = splitSections(String(code));
    let sec = secs[0], neg = false;
    if (v < 0) { if (secs.length > 1 && secs[1] !== '') sec = secs[1]; else neg = true; v = -v; }
    else if (v === 0 && secs.length > 2 && secs[2] !== '') sec = secs[2];
    sec = sec.replace(/\[[^\]]*\]/g, '');
    // split into literal pieces and the one number pattern
    const parts = []; let i = 0, numAt = -1, pat = '';
    while (i < sec.length) {
      const ch = sec[i];
      if (ch === '"') { const j = sec.indexOf('"', i + 1); parts.push(sec.slice(i + 1, j < 0 ? sec.length : j)); i = j < 0 ? sec.length : j + 1; continue; }
      if (ch === '\\') { parts.push(sec[i + 1] || ''); i += 2; continue; }
      if (ch === '_') { parts.push(' '); i += 2; continue; }
      if (ch === '*') { i += 2; continue; }
      if (numAt < 0 && /[0#?.]/.test(ch)) {
        const m = /^[0#?,]*(?:\.[0#?]*)?,*/.exec(sec.slice(i));
        pat = m[0]; numAt = parts.length; parts.push(''); i += pat.length; continue;
      }
      parts.push(ch); i++;
    }
    if (numAt < 0) return parts.join('');
    if (/%/.test(parts.join(''))) v *= 100;
    const scale = (/(,+)$/.exec(pat) || ['', ''])[1].length;
    const core = pat.replace(/,+$/, '');
    v /= Math.pow(1000, scale);
    const [ip, dp = ''] = core.split('.');
    const dMin = (dp.match(/0/g) || []).length, dMax = (dp.match(/[0#?]/g) || []).length;
    let txt = v.toFixed(dMax);
    let [a, b = ''] = txt.split('.');
    while (b.length > dMin && b.endsWith('0')) b = b.slice(0, -1);
    const iMin = (ip.match(/0/g) || []).length;
    if (a === '0' && iMin === 0) a = '';
    while (a.length < iMin) a = '0' + a;
    if (/[0#?],[0#?]/.test(ip)) a = a.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    parts[numAt] = (a || (b ? '' : '0')) + (core.includes('.') ? '.' + b : '');
    if (!core.includes('.') && !a) parts[numAt] = '0';
    const outS = parts.join('');
    return neg && Number(txt) !== 0 ? '-' + outS : outS;
  }
  function formatCode(s, pct) {
    if (s && s.numFmt) return s.numFmt;
    const d = Math.max(0, Math.min(3, s.decimals | 0));
    const z = d ? '.' + '0'.repeat(d) : '';
    if (pct) return '#,##0' + z + '%';
    const pos = '#,##0' + z + ','.repeat(scaleOf(s)) + sfxCode(s);
    return s.brackets ? pos + ';(' + pos + ')' : pos;
  }
  // an axis whose ticks fall on whole numbers needs no decimals: 50% rather than 50.0%
  function tickDecimals(s, pct, major) {
    if (!(major > 0)) return s.decimals | 0;
    const x = pct ? major * 100 : major / Math.pow(1000, scaleOf(s));
    let d = 0; while (d < 3 && Math.abs(x * Math.pow(10, d) - Math.round(x * Math.pow(10, d))) > 1e-6) d++;
    return Math.min(s.decimals | 0, d);
  }
  const axisFormat = (s, pct, major) => formatCode(Object.assign({}, s, { numFmt: '', decimals: tickDecimals(s, pct, major) }), pct);
  // the main value axis: whole ticks need no decimals even when the labels show 1 dp (1,000 rather than 1,000.0).
  // With no step set by hand, PowerPoint picks one; over a span of 10 or more (10 points for %) that step is a whole number.
  function valueAxisFormat(s, pct, major, m, type) {
    s = plainOf(s);
    if (major > 0) return axisFormat(s, pct, major);
    if (!(s.decimals | 0) || !m) return formatCode(s, pct);
    let hi = 0, lo = 0;
    const stack = type === 'stacked' || !!m.stackBars;
    if (stack) m.categories.forEach((_, j) => { let p = 0, n = 0; m.series.forEach((x) => { const v = x.values[j]; if (v > 0) p += v; else if (v < 0) n += v; }); hi = Math.max(hi, p); lo = Math.min(lo, n); });
    else m.series.forEach((x) => x.values.forEach((v) => { if (v != null && isFinite(v)) { hi = Math.max(hi, v); lo = Math.min(lo, v); } }));
    const span = (hi - lo) / (pct ? 0.01 : Math.pow(1000, scaleOf(s)));
    return span >= 10 ? formatCode(Object.assign({}, s, { decimals: 0 }), pct) : formatCode(s, pct);
  }
  function formatValue(v, s, pct) {
    if (v == null) return '';
    if (s && s.numFmt) return excelFormat(v, s.numFmt);
    const d = Math.max(0, Math.min(3, s.decimals | 0));
    if (pct) return (v < 0 && Number((v * 100).toFixed(d)) !== 0 ? '-' : '') + grouped(v * 100, d) + '%';
    const x = Math.abs(v) / Math.pow(1000, scaleOf(s));
    const a = grouped(x, d) + (s.suffix || '');
    const isZero = Number(x.toFixed(d)) === 0;
    return v < 0 && !isZero ? (s.brackets ? '(' + a + ')' : '-' + a) : a;
  }

  /* ---------- Chart model (shared by preview and export) ---------- */
  function model(t, type, s) {
    let cats = t.categories.slice();
    let series = t.series.map((x) => ({ name: x.name, values: x.values.slice(), pct: x.pct }));
    let hi = s.highlight || 0;
    if (type === 'bar' && s.sort && series.length === 1) {
      const oth = (i) => (s.others !== 'off' && otherOf(s, cats[i]) ? 1 : 0);
      const idx = cats.map((_, i) => i).sort((a, b) => oth(a) - oth(b) || (series[0].values[b] || 0) - (series[0].values[a] || 0));
      cats = idx.map((i) => cats[i]);
      series[0].values = idx.map((i) => series[0].values[i]);
      hi = idx.indexOf(hi);
    }
    const tm = { categories: cats, series, pct: t.pct, slots: t.slots };
    const steps = type === 'waterfall' ? waterfallSteps(cats, series[0].values, s.wfTotals || wfTotalsMode(tm)) : null;
    const col = colours(tm, type, Object.assign({}, s, { highlight: hi }), steps);
    const combo = type === 'combo' ? comboOf(tm, s) : null;
    const li = combo ? combo.findIndex((c) => c.kind === 'line') : -1;
    // a line needs 3:1 against the white slide: the light accents give way to a darker shade of the same hue
    if (!col.perPoint && (type === 'line' || combo)) {
      col.list = col.list.map((c, i) => (type === 'line' || (combo[i] && combo[i].kind === 'line') ? LINE_SAFE[c] || c : c));
    }
    const stackBars = !!(combo && s.comboStack && combo.filter((c) => c.kind === 'bar').length > 1);
    // totals above stacked columns: the net of each stack's bars
    let totals = null;
    if ((type === 'stacked' || stackBars) && (type === 'stacked' || !horizOf(type, s)) && s.labels && s.totals && s.totals !== 'off') {
      const mixed = series.some((x) => x.pct) && series.some((x) => !x.pct);
      totals = cats.map((_, c) => { let n = 0, any = false; series.forEach((x, i) => { if ((combo && combo[i].kind !== 'bar') || (mixed && x.pct)) return; const v = x.values[c]; if (v != null) { n += v; any = true; } }); return any ? n : null; });
      if (!totals.some((v) => v != null)) totals = null;
    }
    return { categories: cats, series, colours: col, lineIndex: li, type, steps, combo, totals, totalsOnly: !!(totals && s.totals === 'only'),
      stackBars, secondary: !!(combo && combo.some((c) => c.axis === 2)) };
  }

  /* ---------- Data labels ---------- */
  // where labels can go for each chart type, as PowerPoint allows; the first is the default
  const LABEL_POS = {
    column: ['outEnd', 'inEnd', 'ctr', 'inBase'], bar: ['outEnd', 'inEnd', 'ctr', 'inBase'],
    stacked: ['ctr', 'inEnd', 'inBase'], stacked100: ['ctr', 'inEnd', 'inBase'],
    line: ['t', 'r', 'b', 'ctr'], area: [], scatter: ['r', 't', 'b', 'l'], bubble: ['auto', 'ctr', 'r', 'l', 't', 'b'], combo: [], doughnut: [], waterfall: []
  };
  const POS_NAMES = { outEnd: 'Outside end', inEnd: 'Inside end', ctr: 'Centre', inBase: 'Inside base', t: 'Above', b: 'Below', r: 'Right', l: 'Left', auto: 'Tidy: inside if it fits, else beside' };
  function labelPos(type, s) {
    const L = LABEL_POS[type] || [];
    return L.includes(s.labelPos) ? s.labelPos : (L[0] || 'ctr');
  }
  const seriesLabelOn = (s, name) => !!s.labels && !(s.labelSeries && s.labelSeries[name] === false);
  const textCm = (str) => String(str).length * STYLE.size * 0.47 / 28.35 + 0.1;   // rough width of a 10pt condensed label
  const LABEL_H = STYLE.size * 1.2 / 28.35;                                         // about 0.42 cm

  /* Which labels show: plan[series][category] = true/false. Labels on segments too small to hold them are hidden,
     by size ('auto'), by share of the bar ('3', '5', '10' %) or never ('all'). Used by the preview and both exports. */
  function labelPlan(m, type, s, t) {
    const nS = m.series.length, nC = m.categories.length;
    const isBar = (i) => type === 'stacked' || !!(m.combo && m.combo[i].kind === 'bar');
    // totals only: the stacks' own segments carry no labels
    const plan = m.series.map((x, i) => m.categories.map((_, c) => seriesLabelOn(s, x.name) && x.values[c] != null && !(m.totalsOnly && isBar(i))));
    const mode = s.smallLabels == null ? 'auto' : String(s.smallLabels);
    const stacked = type === 'stacked' || type === 'stacked100';
    // moved outside (18 Dec): every label shows; the preview decides which move and which, with no room anywhere, are left out
    if (mode === 'out' && stacked) {
      (Array.isArray(s.labelHide) ? s.labelHide : []).forEach((k) => { const [i, c] = String(k).split(':').map(Number); if (plan[i] && c in plan[i]) plan[i][c] = false; });
      return plan;
    }
    if (type === 'combo' && m.stackBars && mode !== 'all') {
      const bars = m.combo.map((c, i) => (c.kind === 'bar' ? i : -1)).filter((i) => i >= 0);
      // the bars only fill the lower part of the plot when a right-hand line floats above them
      const sc = m.secondary ? comboScales(m, s) : null;
      const sub = labelPlan(Object.assign({}, m, { series: bars.map((i) => m.series[i]), combo: null, stackBars: false, spanHint: sc ? sc.barMax - sc.barMin : null }), 'stacked', s, t);
      bars.forEach((i, k) => { plan[i] = plan[i].map((on, c) => on && sub[k][c]); });
      return plan;
    }
    if (mode === 'all' || !(stacked || type === 'doughnut')) return plan;
    const W = s.width || 16, H = s.height || 9;
    const title = String(s.title || '').trim() ? 0.75 : 0;
    const legend = s.legend && (nS > 1 || type === 'doughnut') ? 0.7 : 0;
    const fmt = (v, i) => formatValue(v, s, type === 'stacked100' && !t.pct ? true : m.series[i].pct);
    if (type === 'doughnut') {
      const vals = m.series[0].values.map((v) => Math.max(0, v || 0)), sum = vals.reduce((a, b) => a + b, 0) || 1;
      const R = Math.min(W - (legend ? W * 0.3 : 0) - 0.4, H - title - 0.4) / 2, mid = R * 0.8;
      vals.forEach((v, c) => {
        if (!plan[0][c]) return;
        const share = v / sum;
        const hide = mode === 'auto' ? share * 2 * Math.PI * mid < textCm(fmt(m.series[0].values[c], 0)) || share * 2 * Math.PI < 0.18 : share * 100 < +mode;
        if (hide) plan[0][c] = false;
      });
      return plan;
    }
    const horiz = horizOf(type, s);
    // sideways stacks: a segment's length runs across the plot, and the room for its label is the bar's thickness
    const plotH0 = Math.max(1, H - 0.4 - title - legend - 0.6), plotW0 = Math.max(1, W - 0.6 - (s.axis ? 1 : 0));
    const plotH = horiz ? plotW0 * 0.75 : plotH0, plotW = horiz ? plotH0 : plotW0;
    let hi = 0, lo = 0;
    const tot = m.categories.map((_, c) => { let p = 0, n = 0; m.series.forEach((x) => { const v = x.values[c] || 0; v >= 0 ? p += v : n += v; }); hi = Math.max(hi, p); lo = Math.min(lo, n); return p - n; });
    let span = type === 'stacked100' ? 1 : m.spanHint || (hi - lo) * (m.totals ? 1.2 : 1.12) || 1;
    const band = plotW / nC, bar = band / 1.6;
    m.series.forEach((x, i) => m.categories.forEach((_, c) => {
      if (!plan[i][c]) return;
      const v = x.values[c] || 0, share = tot[c] ? Math.abs(v) / tot[c] : 0;
      const segCm = (type === 'stacked100' ? share : Math.abs(v) / span) * plotH;
      let hide;
      if (mode === 'auto') hide = segCm < LABEL_H || textCm(fmt(x.values[c], i)) > band * 0.98;
      else hide = share * 100 < +mode;
      if (hide) plan[i][c] = false;
    }));
    return plan;
  }

  /* Combo: bars in the lower ~60%, line floating in the top third, so labels don't collide */
  function niceCeil(x) {
    if (x <= 0) return 0;
    const e = Math.pow(10, Math.floor(Math.log10(x))), f = x / e;
    return (f <= 1 ? 1 : f <= 1.2 ? 1.2 : f <= 1.5 ? 1.5 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 3 ? 3 : f <= 4 ? 4 : f <= 5 ? 5 : f <= 6 ? 6 : f <= 8 ? 8 : 10) * e;
  }
  // with a second axis, bars sit in the lower part and the right-hand lines float above them; with one axis, PowerPoint scales it
  // a tidy step for an axis: 1, 2, 2.5 or 5 times a power of ten
  function niceStep(x) {
    if (!(x > 0)) return 1;
    const e = Math.pow(10, Math.floor(Math.log10(x))), f = x / e;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * e;
  }
  function comboScales(m, s) {
    const cb = m.combo || [], bv = [], lv = [];
    if (m.stackBars) m.categories.forEach((_, c) => { let p = 0, n = 0; m.series.forEach((x, i) => { if (cb[i].kind !== 'bar') return; const v = x.values[c] || 0; v >= 0 ? p += v : n += v; }); bv.push(p, n); });
    m.series.forEach((x, i) => { const v = x.values.filter((y) => y != null); if (cb[i].axis === 2) lv.push(...v); else if (!(m.stackBars && cb[i].kind === 'bar')) bv.push(...v); });
    if (!lv.length || !bv.length) return null;
    const bMax = Math.max(0, ...bv), bMin = Math.min(0, ...bv);
    const lMax = Math.max(...lv), lMin = Math.min(...lv);
    const r = Math.max(lMax - lMin, Math.abs(lMax) * 0.1, 1e-9);
    const out = { barMin: bMin < 0 ? -niceCeil(-bMin * 1.75) : 0, barMax: niceCeil(bMax * 1.75), lineMin: lMin - 2.85 * r, lineMax: lMax + 0.35 * r };
    // with the axes showing, the right-hand axis gets round ticks: from 0 when the line never goes below it
    if (s && s.axis) {
      if (lMin >= 0) { out.lineMin = 0; out.lineMax = lMax > 0 ? niceCeil(lMax * 1.3) : 1; }
      const st = niceStep((out.lineMax - out.lineMin) / 4);
      out.lineMin = Math.floor(out.lineMin / st + 1e-9) * st; out.lineMax = Math.ceil(out.lineMax / st - 1e-9) * st;
      if (out.lineMax <= out.lineMin) out.lineMax = out.lineMin + st;
      out.lineMajor = st;
      const sb = niceStep((out.barMax - out.barMin) / 5);
      out.barMajor = sb;
    }
    return out;
  }

  /* Waterfall: when every bar sits well above zero and the moves are small next to the totals, the axis starts above zero
     so the moves are tall enough to read. The totals' bars are then cut at the axis. null = start at zero */
  function wfZoom(m, s) {
    if (!m.steps || s.wfZoom === false) return null;
    const moves = m.steps.filter((st) => st.kind !== 'total');
    if (!moves.length) return null;
    const lo = Math.min(...moves.map((st) => Math.min(st.start, st.end))), hi = Math.max(...m.steps.map((st) => Math.max(st.start, st.end)));
    const totals = m.steps.filter((st) => st.kind === 'total');
    if (lo <= 0 || hi <= 0 || totals.some((st) => st.end <= 0)) return null;
    if ((hi - lo) > hi * 0.2) return null;
    const st = niceStep((hi - lo) / 3);
    const min = Math.floor((lo - (hi - lo) * 0.6) / st) * st;
    return min > 0 ? { min, major: null } : null;
  }

  /* ---------- CAGR arrow ----------
     An elbow from one year's bar over to another's, with the compound annual growth rate in a box on top.
     It needs annual categories (2021, FY21, CY2024, '23, 2025E) and positive values at both ends. */
  const YEAR_RES = [/^(?:FY|CY)\s*['’]?(\d{4}|\d{2})\s*[AEFPB]?$/i, /^((?:19|20)\d{2})\s*[AEFPB]?$/i, /^['’](\d{2})\s*[AEFPB]?$/i];
  function yearOf(label) {
    const v = String(label == null ? '' : label).trim();
    for (const re of YEAR_RES) { const mm = re.exec(v); if (mm) { const y = +mm[1] + (mm[1].length === 2 ? 2000 : 0); return y >= 1900 && y <= 2100 ? y : null; } }
    return null;
  }
  const CAGR_TYPES = { column: 1, stacked: 1, combo: 1 };
  // the categories an arrow can start or end at, or null when this chart can't take one
  function cagrCats(t, type, s, m) {
    if (horizOf(type, s)) return null;   // growth arrows sit over upright columns only
    if (!CAGR_TYPES[type]) return null;
    m = m || model(t, type, s);
    if (type === 'combo' && (m.secondary || !m.combo.some((c) => c.kind === 'bar'))) return null;
    const idx = m.categories.map((c, i) => (yearOf(c) == null ? -1 : i)).filter((i) => i >= 0);
    return idx.length >= 2 ? idx : null;
  }
  // segment CAGRs replace the arrow on a stack of two or more segments, unless the arrow is picked
  const cagrSegsOn = (type, s, nBars) => type === 'stacked' && nBars > 1 && !!(s && s.cagr && s.cagr.on) && s.cagr.mode !== 'arrow';
  // FY21 and FY25 -> FY21–25; 2021 and 2025 -> 2021–25; anything else in full
  function periodSpan(a, b) {
    a = String(a).trim(); b = String(b).trim();
    const ma = /^(\D*?)(\d{2}|\d{4})(\D*)$/.exec(a), mb = /^(\D*?)(\d{2}|\d{4})(\D*)$/.exec(b);
    if (ma && mb && ma[1] === mb[1] && ma[2].length === mb[2].length) return a + '\u2013' + (mb[2].length === 4 ? mb[2].slice(2) : mb[2]) + mb[3];
    return a + '\u2013' + b;
  }
  // +34%, -5%, or n.m. when a start or end value is zero, negative or missing
  const growthText = (g, dp) => (g == null || !isFinite(g) ? 'n.m.' : (g < 0 && Math.abs(g * 100).toFixed(dp) !== (0).toFixed(dp) ? '-' : '+') + grouped(g * 100, dp) + '%');
  function cagrPlan(t, type, s, m) {
    const c = s && s.cagr;
    if (!c || !c.on) return null;
    m = m || model(t, type, s);
    const idx = cagrCats(t, type, s, m);
    if (!idx) return null;
    const at = (lab, d) => { const i = m.categories.findIndex((x) => String(x) === String(lab)); return idx.includes(i) ? i : d; };
    let i0 = at(c.from, idx[0]), i1 = at(c.to, idx[idx.length - 1]);
    if (i0 > i1) [i0, i1] = [i1, i0];
    const y0 = yearOf(m.categories[i0]), y1 = yearOf(m.categories[i1]);
    const firstOk = i0 !== i1 && y1 > y0;
    if (!firstOk && !(Array.isArray(c.extra) && c.extra.length)) return null;
    const cb = m.combo, isBar = (i) => !cb || cb[i].kind === 'bar';
    const bars = m.series.map((_, i) => i).filter(isBar);
    const stacked = type === 'stacked' || !!m.stackBars;
    let k = 0, nb = 1, si = -1, val;
    if (stacked) val = (ci) => bars.reduce((a, i) => a + Math.max(0, m.series[i].values[ci] || 0), 0);
    else { k = Math.max(0, Math.min(bars.length - 1, c.series | 0)); nb = bars.length; si = bars[k]; val = (ci) => m.series[si].values[ci]; }
    const v0 = val(i0), v1 = val(i1);
    const yrs = y1 - y0, grow = (a, b) => (a > 0 && b > 0 ? Math.pow(b / a, 1 / yrs) - 1 : null);
    const arrow = (i0, i1) => {
    const y0 = yearOf(m.categories[i0]), y1 = yearOf(m.categories[i1]), v0 = val(i0), v1 = val(i1);
    if (i0 === i1 || !(y1 > y0)) return null;
    if (!(v0 > 0 && v1 > 0)) return null;
    const g = Math.pow(v1 / v0, 1 / (y1 - y0)) - 1;
    const topOf = (ci) => { let tp = stacked ? val(ci) : 0; m.series.forEach((x, i) => { if (stacked && isBar(i)) return; const v = x.values[ci]; if (v != null && !(x.pct && stacked)) tp = Math.max(tp, v); }); return tp; };
    let level = 0; for (let ci = i0; ci <= i1; ci++) level = Math.max(level, topOf(ci));
    const above = !!s.labels && (!!m.totals || !stacked);
    const lines = !!(cb && cb.some((x) => x.kind === 'line'));
    const pc = (g < 0 && Number((g * 100).toFixed(labelDp(s))) !== 0 ? '-' : '') + grouped(g * 100, labelDp(s));
    return { i0, i1, k, nb, n: m.categories.length, gw: gapOf(s) / 100, top0: v0, top1: v1, level, above, aboveLev: above || (!!s.labels && lines),
      value: g, years: y1 - y0, series: si >= 0 ? m.series[si].name : '', label: `${nb > 1 ? m.series[si].name + ', ' : ''}${m.categories[i0]}–${m.categories[i1]} CAGR: ${pc}%` };
    };
    // a stack of two or more segments: each segment's own CAGR beside the last column, the total's above them (Imran, 14 Dec)
    const segPlan = () => {
      const last = m.categories.length - 1, segs = bars.map((i) => ({ i, name: String(m.series[i].name), value: grow(m.series[i].values[i0], m.series[i].values[i1]) }));
      const dp = labelDp(s), tot = grow(v0, v1), head = 'CAGR ' + periodSpan(m.categories[i0], m.categories[i1]), total = 'Total ' + growthText(tot, dp);
      let lastTop = 0; bars.forEach((i) => { lastTop += Math.max(0, m.series[i].values[last] || 0); });
      let level = 0; m.categories.forEach((_, ci) => { level = Math.max(level, val(ci)); });
      segs.forEach((x) => { x.text = growthText(x.value, dp); });
      const chars = Math.max(head.length, total.length * 1.08, ...segs.map((x) => Math.max(x.name.length, x.text.length * 1.08)));
      return { mode: 'segments', i0, i1, n: m.categories.length, last, gw: gapOf(s) / 100, segs, total: tot, head, totalText: total, chars, lastTop, level: Math.max(level, lastTop), above: !!s.labels && !!m.totals, aboveLev: false, value: tot, years: yrs };
    };
    // more periods on the same chart (Imran, 17 Dec: "up to 5, just in case"), each its own overall arrow and box
    const extra = (Array.isArray(c.extra) ? c.extra : []).slice(0, CAGR_MAX - 1).map((e) => {
      let j0 = at(e && e.from, idx[0]), j1 = at(e && e.to, idx[idx.length - 1]);
      if (j0 > j1) [j0, j1] = [j1, j0];
      return arrow(j0, j1);
    }).filter(Boolean);
    const segsOn = cagrSegsOn(type, s, bars.length) && firstOk;
    const first = segsOn ? null : arrow(i0, i1), list = (first ? [first] : []).concat(extra);
    legOffsets(list);
    // the segment CAGRs beside the last column stay as they are; any more periods sit as arrows above the bars
    if (segsOn) {
      const sp = segPlan();
      if (sp && list.length) { sp.more = list; sp.arrowLevel = Math.max(...list.map((p) => p.level)); sp.arrowAbove = list.some((p) => p.aboveLev); sp.tiers = cagrTiers(list); }
      return sp;
    }
    if (!list.length) return null;
    const p1 = list[0];
    if (list.length > 1) {
      p1.more = list.slice(1); p1.ownLevel = p1.level;
      p1.level = Math.max(...list.map((p) => p.level)); p1.aboveLev = list.some((p) => p.aboveLev);
    }
    p1.tiers = cagrTiers(list);
    return p1;
  }
  const CAGR_MAX = 5;
  // where periods share a bar, their legs stand side by side on it: arrowheads first, then starting legs,
  // the longer period on the outside so its line, drawn higher, never crosses the shorter one's
  function legOffsets(list) {
    const at = {};
    list.forEach((p, k) => { [[p.i0, p.i1, 1, 'off0'], [p.i1, p.i0, 0, 'off1']].forEach(([ci, other, starts, key]) => { (at[ci] = at[ci] || []).push({ p, other, starts, key }); }); });
    Object.keys(at).forEach((ci) => {
      const legs = at[ci];
      if (legs.length < 2) return;
      legs.sort((a, b) => a.starts - b.starts || b.other - a.other);
      const step = Math.min(0.4, 0.9 / (legs.length - 1));
      legs.forEach((l, j) => { l.p[l.key] = (j - (legs.length - 1) / 2) * step; });
    });
  }
  // how many tiers the arrows stack in: a period sits above any shorter one it overlaps (more than a shared year)
  function cagrTiers(list) {
    const ord = list.map((p, k) => k).sort((a, b) => (list[a].i1 - list[a].i0) - (list[b].i1 - list[b].i0)), tier = [];
    ord.forEach((k, n) => { const p = list[k]; tier[k] = 0; ord.slice(0, n).forEach((q) => { const o = list[q]; if (Math.max(p.i0, o.i0) < Math.min(p.i1, o.i1)) tier[k] = Math.max(tier[k], tier[q] + 1); }); });
    return list.length ? Math.max(...tier) + 1 : 0;
  }
  /* where the arrow goes, in the units of r = {l, t, w, h} (the plot's inner rectangle), for an axis from lo to hi;
     fs is the 10pt font's size in the same units */
  function cagrGeom(cp, r, lo, hi, fs) {
    const band = r.w / cp.n, nb = cp.nb, bw = band / (nb + (nb - 1) * 0.1 + cp.gw), inner = bw * (nb + (nb - 1) * 0.1);
    const xc0 = (ci) => r.l + ci * band + (band - inner) / 2 + cp.k * bw * 1.1 + bw / 2;
    const xc = (ci) => xc0(ci) + (ci === cp.i0 ? cp.off0 || 0 : ci === cp.i1 ? cp.off1 || 0 : 0) * Math.max(bw, fs * 0.5);
    const vy = (v) => r.t + r.h * (1 - (Math.min(hi, Math.max(lo, v)) - lo) / ((hi - lo) || 1));
    const lift = (a) => (a ? 1.5 : 0.4) * fs;
    const x0 = xc(cp.i0), x1 = xc(cp.i1), y0 = vy(cp.top0) - lift(cp.above), y1 = vy(cp.top1) - lift(cp.above);
    let lev = Math.min(vy(cp.level) - lift(cp.aboveLev) - 1.3 * fs, Math.min(y0, y1) - 1.3 * fs);
    lev = Math.max(lev, r.t + 1.1 * fs);
    const lw = (cp.label.length * 0.5 + 1.4) * fs, lh = 1.55 * fs;
    return { x0, x1, y0: Math.max(y0, lev), y1: Math.max(y1, lev), lev, lx: (x0 + x1) / 2 - lw / 2, ly: lev - lh / 2, lw, lh, head: 0.45 * fs };
  }
  // the overall arrows on a chart: the first period's (unless segment CAGRs show it) and any more periods
  const cagrArrows = (cp) => (!cp ? [] : cp.mode === 'segments' ? cp.more || [] : [cp].concat(cp.more || []));
  /* every overall arrow on the chart, up to five periods. Shorter periods are placed first, nearest the bars; a period then
     sits above any it overlaps by more than a shared year, so its line passes over their boxes, and above any box it would touch */
  function cagrGeoms(cp, r, lo, hi, fs) {
    const ps = cagrArrows(cp);
    const out = ps.map((p) => { const g = cagrGeom(Object.assign({}, p, { level: p.ownLevel != null ? p.ownLevel : p.level }), r, lo, hi, fs); g.label = p.label; return g; });
    const pad = fs * 0.35;
    const hit = (a, b) => a.x0 < b.x1 + pad && b.x0 < a.x1 + pad && a.y0 < b.y1 + pad && b.y0 < a.y1 + pad;
    const boxOf = (g) => ({ x0: g.lx, x1: g.lx + g.lw, y0: g.ly, y1: g.ly + g.lh });
    const lineOf = (g) => ({ x0: Math.min(g.x0, g.x1), x1: Math.max(g.x0, g.x1), y0: g.lev, y1: g.lev });
    const clash = (k, q) => {
      const p = ps[k], o = ps[q], g = out[k], e = out[q];
      if (g.ly + g.lh + pad <= e.ly) return false; // already clear above it
      return Math.max(p.i0, o.i0) < Math.min(p.i1, o.i1) || hit(boxOf(g), boxOf(e)) || hit(boxOf(g), lineOf(e)) || hit(lineOf(g), boxOf(e));
    };
    const ord = ps.map((_, k) => k).sort((a, b) => (ps[a].i1 - ps[a].i0) - (ps[b].i1 - ps[b].i0) || ps[a].i0 - ps[b].i0), done = [];
    ord.forEach((k) => {
      const g = out[k];
      for (let guard = 0; guard < 12; guard++) {
        const q = done.find((j) => clash(k, j));
        if (q == null) break;
        g.lev = Math.max(r.t + g.lh / 2, out[q].ly - pad - g.lh / 2); g.ly = g.lev - g.lh / 2;
        if (g.lev <= r.t + g.lh / 2 + 1e-9) break;
      }
      g.y0 = Math.max(g.y0, g.lev); g.y1 = Math.max(g.y1, g.lev);
      done.push(k);
    });
    return out;
  }
  /* segment CAGRs: where each piece goes, in the units of r (the plot's inner rectangle), for an axis from lo to hi; fs is the
     10pt font's size in the same units. Returns hairlines and text blocks; a block is a list of paragraphs, each a list of [text, bold] */
  function cagrSegGeom(cp, m, r, lo, hi, fs) {
    const band = r.w / cp.n, bw = band / (1 + cp.gw), xr = r.l + cp.last * band + (band + bw) / 2;
    const vy = (v) => r.t + r.h * (1 - (Math.min(hi, Math.max(lo, v)) - lo) / ((hi - lo) || 1));
    let p = 0, q = 0;
    const mids = cp.segs.map((x) => { const v = m.series[x.i].values[cp.last] || 0; let mid; if (v >= 0) { mid = p + v / 2; p += v; } else { mid = q + v / 2; q += v; } return vy(mid); });
    const tx = xr + fs * 1.05, cwb = fs * 0.5, w = cp.chars * cwb + fs * 0.6;
    const line = fs * 1.2, bottomLim = r.t + r.h, sep = fs * 1.05, top0 = vy(p) - fs * 0.75, minMid = Math.min(...mids);
    // the heading sits level with the last column's total, or a little higher when the top segment's name would crowd it
    const headAt = (bh) => Math.max(r.t + fs * 1.5, Math.min(top0, Math.max(top0 - fs * 1.2, minMid - bh / 2 - sep)));
    let two = true, blockH = line * 2, gap = blockH + fs * 0.15, totalY = headAt(blockH), topLim = totalY + sep + blockH / 2;
    if ((mids.length - 1) * gap > bottomLim - topLim) { two = false; blockH = line; gap = line + fs * 0.1; totalY = headAt(blockH); topLim = totalY + sep + blockH / 2; }
    const ys = spreadY(mids, gap, topLim, Math.max(topLim, bottomLim));
    const texts = [{ x: tx, y: totalY - line * 1.5, w, h: line * 2, paras: [[[cp.head, false]], [[cp.totalText, true]]], role: 'head' }];
    const lines = [];
    cp.segs.forEach((x, k) => {
      texts.push({ x: tx, y: ys[k] - blockH / 2, w, h: blockH, paras: two ? [[[x.name, false]], [[x.text, true]]] : [[[x.name + '  ', false], [x.text, true]]], role: 'seg' });
      lines.push({ x1: xr + fs * 0.25, y1: mids[k], x2: xr + fs * 0.85, y2: ys[k] });
    });
    return { lines, texts, two, crowded: (mids.length - 1) * gap > bottomLim - topLim };
  }
  // the segment CAGRs in cm from the chart's top-left, for a plot L (fractions of a chart W x H cm)
  const segOverlay = (cp, m, L, ap, W, H) => cagrSegGeom(cp, m, { l: L.x * W, t: L.y * H, w: L.w * W, h: L.h * H }, ap.y1.min, ap.y1.max, STYLE.size / 72 * 2.54);
  // the colour and weight of the hairlines that tie each CAGR to its segment
  const SEG_LINE = { color: '7F7F7F', pt: 0.75 };
  /* names at the line ends: where each sits (its line's last point) and where it goes once moved clear of the others,
     as fractions of the chart's height, for a plot L (fractions) and an axis from lo to hi */
  function endSpread(m, s, L, lo, hi) {
    const fh = STYLE.size / 72 * 2.54 / (s.height || 9), span = (hi - lo) || 1;
    const at = m.series.map((x) => { let k = x.values.length - 1; while (k > 0 && x.values[k] == null) k--; const v = x.values[k];
      return v == null ? L.y + L.h : L.y + L.h * (1 - (Math.min(hi, Math.max(lo, v)) - lo) / span); });
    const to = spreadY(at, fh * 1.3, L.y, L.y + L.h);
    return at.map((y, i) => ({ y0: y, y: to[i], dy: to[i] - y }));
  }
  // room the segment CAGRs take on the right of the plot, in the units of fs (0 without them)
  function cagrRoom(t, type, s, m, fs) {
    if (!cagrSegsOn(type, s, 2)) return 0;
    const cp = cagrPlan(t, type, s, m);
    return cp && cp.mode === 'segments' ? fs * 1.05 + cp.chars * fs * 0.5 + fs * 0.4 : 0;
  }
  /* a guess at the plot's inner rectangle as fractions of the chart, worked out the way the preview lays it out */
  /* Category labels on a column or line axis: their angle (0, 45 or 90 degrees, rising) and how often one shows.
     Auto (Imran, 16 Dec) keeps every label if it fits flat, then at 45, then at 90 degrees, and only then shows every 2nd, 3rd ...
     A set angle or a set "every nth" is kept and the other is fitted around it. */
  const CAT_SKIPS = [1, 2, 3, 4, 5, 6, 10, 12, 15, 20, 25, 50];
  const CAT_ROTS = [0, 45, 90];
  function catLabelPlan(t, type, s, m, plotWcm) {
    const tk = (s && s.ticks) || {};
    const fixedSkip = tk.skip === '' || tk.skip == null ? null : Math.max(1, Math.min(50, Math.round(tnum(tk.skip) || 1)));
    const fixedRot = tk.rot === '' || tk.rot == null || !CAT_ROTS.includes(+tk.rot) ? null : +tk.rot;
    const n = m.categories.length;
    if (horizOf(type, s) || type === 'doughnut' || tk.cats === false || !n) return { rot: 0, skip: fixedSkip || 1, depth: LABEL_H, wmax: 0 };
    const wmax = Math.max(...m.categories.map((c) => textCm(String(c)))), h = LABEL_H;
    const fits = (r, k) => { const band = plotWcm / n * k; return r === 0 ? wmax <= band * 0.85 : r === 45 ? h * 1.414 <= band : h * 1.05 <= band; };
    const rots = fixedRot != null ? [fixedRot] : CAT_ROTS, ks = fixedSkip ? [fixedSkip] : CAT_SKIPS;
    // with both on Auto, flat labels win while every 2nd or 3rd one fits (years read better flat); then turned ones
    const tries = [];
    if (fixedRot == null && !fixedSkip) [1, 2, 3].forEach((k) => tries.push([0, k]));
    ks.forEach((k) => rots.forEach((r) => tries.push([r, k])));
    let out = null;
    for (const [r, k] of tries) if (fits(r, k)) { out = { rot: r, skip: k }; break; }
    if (!out) out = { rot: fixedRot != null ? fixedRot : 90, skip: fixedSkip || ks[ks.length - 1] };
    // how far the labels reach below the axis, in cm
    out.depth = out.rot === 0 ? h : out.rot === 45 ? (wmax + h) * 0.707 : wmax;
    out.wmax = wmax;
    return out;
  }
  function plotFrame(t, type, s, m, hiGuess) {
    const W = 1000, H = W * (s.height || 9) / (s.width || 16), fs = W * 10 / ((s.width || 16) * 28.35), cw = fs * 0.47;
    let top = fs * 0.6, bottom = H - fs * 0.6, left = fs * 0.4, right = W - fs * 0.4;
    if (String(s.title || '').trim()) top += fs * 1.1 * 1.9;
    if (s.legend && type !== 'waterfall' && type !== 'doughnut' && m.series.length > 1) {
      const widths = m.series.map((x) => fs * 1.4 + String(x.name).length * cw + fs);
      let rows = 1, rw = 0;
      widths.forEach((w, i) => { if (rw + w > right - left && i) { rows++; rw = 0; } rw += w; });
      const used = fs * 2 + (rows - 1) * fs * 1.4;
      const lp = legendPosOf(s, type);
      if (lp === 'right') right -= fs * 2.4 + sideRoom(m.series.map((x) => x.name), cw);
      else if (lp === 'top') top += used; else if (lp === 'bottom') bottom -= used;
    }
    if (type === 'line' && s.legend && m.series.length > 1 && legendPosOf(s, type) === 'ends') right -= fs * 0.9 + sideRoom(m.series.map((x) => x.name), cw);
    right -= cagrRoom(t, type, s, m, fs);
    bottom -= fs * 1.7;
    if (s.axis) left += formatValue(hiGuess || 0, s, t.pct).length * cw + fs * 0.6;
    { const cl = catLabelPlan(t, type, s, m, (right - left) / W * (s.width || 16)); if (cl.rot) bottom -= Math.max(0, cl.depth - LABEL_H) * W / (s.width || 16); }
    return { x: left / W, y: top / H, w: (right - left) / W, h: (bottom - top) / H };
  }

  /* Axis ticks set by hand: min, max and step for each value axis (in the units shown on the chart), and how often a category label shows */
  const tnum = (v) => { if (v == null || v === '') return null; const n = parseFloat(String(v).replace(/,/g, '')); return isFinite(n) ? n : null; };
  function axisPlan(t, type, s, m) {
    m = m || model(t, type, s);
    const tk = s.ticks || {}, k = Math.pow(1000, scaleOf(s));
    const cb = m.combo;
    const pct1 = type === 'stacked100' ? true : cb ? !!m.series[Math.max(0, cb.findIndex((c) => c.axis === 1))].pct : !!t.pct;
    const pct2 = cb && m.secondary ? !!m.series[cb.findIndex((c) => c.axis === 2)].pct : false;
    const raw = (v, pct) => (v == null ? null : pct ? v / 100 : v * k);
    const auto = type === 'combo' && m.secondary ? comboScales(m, s) : null;
    const one = (min, max, major, pct, dMin, dMax, dMajor) => {
      const o = { min: raw(tnum(min), pct), max: raw(tnum(max), pct), major: raw(tnum(major), pct) };
      if (o.major != null && o.major <= 0) o.major = null;
      if (o.major == null && dMajor != null && o.min == null && o.max == null) o.major = dMajor;
      if (o.min == null && dMin != null) o.min = dMin;
      if (o.max == null && dMax != null) o.max = dMax;
      if (o.min != null && o.max != null && o.max <= o.min) { o.min = dMin == null ? null : dMin; o.max = dMax == null ? null : dMax; }
      return o;
    };
    const wz = type === 'waterfall' ? wfZoom(m, s) : null;
    // a CAGR arrow needs room above the bars, and an axis fixed at both ends so it lines up in PowerPoint
    const cp = cagrPlan(t, type, s, m);
    let cMin = null, cMax = null, cMajor = null;
    if (cp) {
      const all = [].concat(...m.series.map((x, i) => (m.combo && m.combo[i].axis === 2 ? [] : x.values))).filter((v) => v != null);
      let lo = Math.min(0, ...all);
      const top = Math.max(cp.level, ...(type === 'stacked' || m.stackBars ? [] : all));
      if (lo < 0) lo -= (top - lo) * 0.12;
      const fr = plotFrame(t, type, s, m, top * 1.4);
      // segments: two lines of heading over the last column, level with its total
      // arrows: one box's height for each tier they stack in, above the tallest bar they span
      const Hf = fr.h * (s.height || 9) * 28.35 / 10, arrowNeed = (ab, tiers) => (ab ? 1.5 : 0.4) + 1.3 + 1.1 + 0.35 + 1.9 * Math.max(0, (tiers || 1) - 1);
      const room = (top, need) => lo + (top - lo) * Hf / Math.max(Hf - need, Hf * 0.35);
      let hi = cp.mode === 'segments' ? room(cp.lastTop, 0.75 + 1.2 * 1.5 + 0.5) : room(cp.level, arrowNeed(cp.aboveLev, cp.tiers));
      if (cp.mode === 'segments' && cp.more) hi = Math.max(hi, room(cp.arrowLevel, arrowNeed(cp.arrowAbove, cp.tiers)));
      hi = Math.max(hi, top + (top - lo) * (m.totals ? 0.2 : 0.12));
      if (s.axis) {
        // the round step that wastes the least room: four to six steps
        const best = [4, 5, 6].map((n) => { const st = niceStep((hi - lo) / n); return { st, top: Math.ceil(hi / st - 1e-9) * st }; }).sort((a, b) => a.top - b.top || b.st - a.st)[0];
        lo = Math.floor(lo / best.st + 1e-9) * best.st; hi = best.top; cMajor = best.st;
      }
      cMin = lo; cMax = hi;
    }
    // names at the line ends: the axis is fixed, so the names can be moved apart in PowerPoint where lines end close together
    if (type === 'line' && s.legend && m.series.length > 1 && legendPosOf(s, type) === 'ends') {
      const all = [].concat(...m.series.map((x) => x.values)).filter((v) => v != null);
      if (all.length) {
        const mn = Math.min(...all), mx = Math.max(...all);
        // as Excel does: from zero unless every value sits high above it
        let lo = mn > 0 && mn > mx * 5 / 6 ? mn - (mx - mn) * 0.5 : Math.min(0, mn), hi = Math.max(mx, lo + 1e-9);
        const st = niceStep(((hi - lo) || Math.abs(hi) || 1) / 5);
        lo = Math.floor(lo / st + 1e-9) * st; hi = Math.ceil(hi / st - 1e-9) * st;
        if (hi < mx + (mx - lo) * 0.05) hi += st;
        if (mn < 0 && lo > mn - (mx - mn) * 0.04) lo -= st;
        cMin = lo; cMax = hi; cMajor = st;
      }
    }
    // notes (callouts) are placed over the chart, so the axis is fixed at both ends, as Excel would pick it
    const p100 = type === 'stacked100' || (type === 'area' && s.area100);
    if (cMin == null && !auto && ((Array.isArray(s.notes) && s.notes.length) || (String(s.smallLabels) === 'out' && type === 'stacked')) && !p100 && type !== 'doughnut' && type !== 'scatter' && type !== 'bubble' && !(wz && tnum(tk.min) == null)) {
      const stacks = type === 'stacked' || type === 'area' || m.stackBars;
      let all = [];
      if (type === 'waterfall' && m.steps) m.steps.forEach((st) => all.push(st.start, st.end));
      else if (stacks) m.categories.forEach((_, c) => { let p = 0, n = 0; m.series.forEach((x, i) => { if (m.combo && m.combo[i].kind !== 'bar') { if (x.values[c] != null) all.push(x.values[c]); return; } const v = x.values[c] || 0; v >= 0 ? p += v : n += v; }); all.push(p, n); });
      else all = [].concat(...m.series.map((x) => x.values)).filter((v) => v != null);
      if (all.length) {
        const mn = Math.min(0, ...all), mx = Math.max(0, ...all), st = niceStep(((mx - mn) || 1) / 5);
        let lo = Math.floor(mn / st + 1e-9) * st, hi = Math.ceil(mx / st - 1e-9) * st;
        if (hi < mx + (mx - lo) * 0.08) hi += st;
        if (mn < 0 && lo > mn - (mx - mn) * 0.04) lo -= st;
        cMin = lo; cMax = hi; cMajor = st;
      }
    }
    // totals at the ends of sideways stacks (Imran, 18 Dec): drawn as a hidden bar of the total, cut off by a fixed axis end, so the end leaves room for the number
    if (cMin == null && !auto && type === 'stacked' && horizOf(type, s) && m.totals) {
      let mx = 0, mn = 0;
      m.categories.forEach((_, c) => { let p = 0, n = 0; m.series.forEach((x) => { const v = x.values[c] || 0; if (v >= 0) p += v; else n += v; }); mx = Math.max(mx, p); mn = Math.min(mn, n); });
      const st = niceStep(((mx - mn) || 1) / 5);
      let lo = Math.floor(mn / st + 1e-9) * st, hi = Math.ceil(mx / st - 1e-9) * st;
      // room past the longest stack for its total: the number's width against the plot's (Roboto Condensed, about 0.17 cm a character)
      const chars = Math.max(...m.totals.map((v) => (v == null ? 0 : formatValue(v, s, t.pct).length)));
      const frac = Math.min(0.4, (chars * 0.17 + 0.25) / ((s.width || 16) * 0.72));
      if (hi < mx + (mx - lo) * frac / (1 - frac)) hi += st;
      cMin = lo; cMax = hi; cMajor = st;
    }
    // totals turned upright (Imran, 18 Dec): they stand taller, so the axis end is fixed with room for the longest one above its stack
    if (cMin == null && !auto && s.totRot && m.totals && !horizOf(type, s) && (type === 'stacked' || m.stackBars)) {
      let mx = 0, mn = 0;
      m.categories.forEach((_, c) => { let p = 0, n = 0; m.series.forEach((x, i) => { if (m.combo && m.combo[i].kind !== 'bar') { const v = x.values[c]; if (v != null && (!m.combo || m.combo[i].axis !== 2)) { mx = Math.max(mx, v); mn = Math.min(mn, v); } return; } const v = x.values[c] || 0; if (v >= 0) p += v; else n += v; }); mx = Math.max(mx, p); mn = Math.min(mn, n); });
      const st = niceStep(((mx - mn) || 1) / 5);
      let lo = Math.floor(mn / st + 1e-9) * st, hi = Math.ceil(mx / st - 1e-9) * st;
      const chars = Math.max(...m.totals.map((v) => (v == null ? 0 : formatValue(v, s, t.pct).length)));
      const frac = Math.min(0.45, (chars * 0.17 + 0.25) / ((s.height || 9) * 0.62));
      while (hi < mx + (mx - lo) * frac / (1 - frac)) hi += st;
      cMin = lo; cMax = hi; cMajor = st;
    }
    const y1 = type === 'doughnut' ? {} : one(tk.min, tk.max, tk.major, pct1, auto ? auto.barMin : wz ? wz.min : cMin, auto ? auto.barMax : cMax, cMajor);
    const y2 = m.secondary ? one(tk.min2, tk.max2, tk.major2, pct2, auto && auto.lineMin, auto && auto.lineMax, auto && auto.lineMajor) : null;
    const pf = type === 'doughnut' || horizOf(type, s) ? null : plotFrame(t, type, s, m, y1.max != null ? y1.max : Math.max(0, ...[].concat(...m.series.map((x) => x.values)).filter((v) => v != null)));
    const cl = pf ? catLabelPlan(t, type, s, m, pf.w * (s.width || 16)) : catLabelPlan(t, type, s, m, 1);
    const skip = cl.skip;
    return { y1, y2, cagr: cp, zoom: !!(wz && tnum(tk.min) == null), skip: skip > 1 ? skip : 0, catRot: cl.rot, catDepth: cl.depth, catLabels: tk.cats !== false, pct1, pct2, user: !!(tnum(tk.min) != null || tnum(tk.max) != null || tnum(tk.major) != null) };
  }

  // a scatter axis: from zero unless every value sits well above it, in four to six round steps
  function scatterRange(vals) {
    let a = Math.min(...vals), b = Math.max(...vals);
    if (a > 0 && a < (b - a) * 0.6) a = 0; if (b < 0) b = 0;
    const st = niceCeil((b - a) / 5 || Math.abs(b) / 5 || 1) || 1;
    return [Math.floor(a / st + 1e-9) * st, Math.ceil(b / st - 1e-9) * st || st, st];
  }
  /* ---------- Bubble charts ----------
     Imran's rules (13 Dec): white outline, fill at about 70%, tidy labels. X from the first column, Y from the second,
     bubble size from the third (by area, as PowerPoint draws it). One geometry serves the preview and the slide,
     so the labels land in the same places in both */
  const BUBBLE = { alpha: 0.7, scale: 100, maxFrac: 0.25 };
  const bubbleOk = (t) => t.series.length >= 3 && t.series[2].values.some((v) => v != null && v > 0) && t.series[2].values.every((v) => v == null || v >= 0);
  function bubbleParts(m) {
    const xs = m.series[0], ys = m.series[1] || m.series[0], zs = m.series[2] || m.series[1] || m.series[0];
    const ok = m.categories.map((_, i) => xs.values[i] != null && ys.values[i] != null && zs.values[i] != null && zs.values[i] > 0);
    const plain = (n) => /^(?:x|y|size|bubble size|series \d+)$/i.test(String(n).trim());
    const xT = plain(xs.name) ? '' : xs.name, zT = plain(zs.name) ? '' : 'Bubble size: ' + zs.name;
    return { xs, ys, zs, ok, xTitle: [xT, zT].filter(Boolean).join(' \u00b7 '), yTitle: plain(ys.name) ? '' : ys.name };
  }
  // a colour seen at the bubbles' opacity on white, for choosing a label's ink
  const onWhite = (c, a) => rgb2hex(hex2rgb(c).map((v) => 255 + (v - 255) * a));
  /* f: the room for the plot in any units { left, top, right, bottom, fs (10pt), cw (average glyph width), axis }.
     Returns the plot box after the axis labels and titles take their room, both axes' ranges and each bubble's
     centre, radius and label (position and ink). Labels: centred when the name fits inside its bubble, else beside it
     (right, left, above, below), wherever it runs into the fewest other labels and bubbles and stays in the plot */
  function bubbleGeom(m, s, f) {
    const P = bubbleParts(m), fs = f.fs, cw = f.cw;
    const idx = m.categories.map((_, i) => i).filter((i) => P.ok[i]);
    const xv = idx.map((i) => P.xs.values[i]), yv = idx.map((i) => P.ys.values[i]), zv = idx.map((i) => P.zs.values[i]);
    let { left, top, right, bottom } = f;
    let xr = xv.length ? scatterRange(xv) : [0, 1, 0.2], yr = yv.length ? scatterRange(yv) : [0, 1, 0.2];
    const sX = () => Object.assign({}, s, { numFmt: '', decimals: tickDecimals(s, !!P.xs.pct, xr[2]) });
    const sY = () => Object.assign({}, s, { numFmt: '', decimals: tickDecimals(s, !!P.ys.pct, yr[2]) });
    const yLabW = () => (f.axis ? Math.max(...[yr[0], yr[1]].map((v) => formatValue(v, sY(), P.ys.pct).length)) * cw + fs * 0.6 : 0);
    const L0 = left;
    const yT = P.yTitle ? fs * 1.6 : fs * 0.4;
    left = L0 + yT + yLabW(); bottom -= fs * ((f.axis ? 1.6 : 0.4) + (P.xTitle ? 1.6 : 0)); right -= fs * 0.6;
    const zmax = Math.max(1e-12, ...zv);
    const scale = (+s.bubbleScale > 0 ? +s.bubbleScale : BUBBLE.scale) / 100;
    let rad = [];
    for (let k = 0; k < 8; k++) {
      const w = Math.max(1e-6, right - left), h = Math.max(1e-6, bottom - top);
      const rMax = BUBBLE.maxFrac * Math.min(w, h) / 2 * scale;
      rad = zv.map((z) => rMax * Math.sqrt(z / zmax));
      const ux = (xr[1] - xr[0]) / w, uy = (yr[1] - yr[0]) / h;
      const xlo = Math.min(...xv.map((v, j) => v - rad[j] * ux)), xhi = Math.max(...xv.map((v, j) => v + rad[j] * ux));
      const ylo = Math.min(...yv.map((v, j) => v - rad[j] * uy)), yhi = Math.max(...yv.map((v, j) => v + rad[j] * uy));
      const eps = 1e-9 * (Math.abs(xr[1]) + Math.abs(yr[1]) + 1);
      if (!xv.length || (xlo >= xr[0] - eps && xhi <= xr[1] + eps && ylo >= yr[0] - eps && yhi <= yr[1] + eps)) break;
      xr = scatterRange(xv.concat([xlo, xhi])); yr = scatterRange(yv.concat([ylo, yhi]));
      left = L0 + yT + yLabW();
    }
    const X = (v) => left + (v - xr[0]) / ((xr[1] - xr[0]) || 1) * (right - left);
    const Y = (v) => bottom - (v - yr[0]) / ((yr[1] - yr[0]) || 1) * (bottom - top);
    const pts = idx.map((i, j) => ({ i, x: X(xv[j]), y: Y(yv[j]), r: rad[j], colour: m.colours.list[i] || DISTINCT[2] }));
    // labels
    const th = fs * 1.2, gap = fs * 0.3, fixed = s.labelPos && s.labelPos !== 'auto' && (LABEL_POS.bubble || []).includes(s.labelPos) ? s.labelPos : null;
    const tw = (str) => String(str).length * cw + fs * 0.2;
    const at = (p, w, pos) => (pos === 'ctr' ? [p.x - w / 2, p.y - th / 2] : pos === 'r' ? [p.x + p.r + gap, p.y - th / 2] : pos === 'l' ? [p.x - p.r - gap - w, p.y - th / 2]
      : pos === 't' ? [p.x - w / 2, p.y - p.r - gap - th] : [p.x - w / 2, p.y + p.r + gap]);
    const ov = (a, b) => Math.max(0, Math.min(a[0] + a[2], b[0] + b[2]) - Math.max(a[0], b[0])) * Math.max(0, Math.min(a[1] + a[3], b[1] + b[3]) - Math.max(a[1], b[1]));
    const placed = [];
    [...pts].sort((a, b) => b.r - a.r || a.i - b.i).forEach((p) => {
      const name = String(m.categories[p.i]), w = tw(name);
      const inside = w <= p.r * 1.8 && th <= p.r * 1.4;
      const cands = fixed ? [fixed] : inside ? ['ctr'] : ['r', 'l', 't', 'b', 'ctr'];
      let best = null;
      cands.forEach((pos, k) => {
        const [x0, y0] = at(p, w, pos), R = [x0, y0, w, th], area = w * th;
        const inPlot = ov(R, [left - fs * 0.2, top - fs * 0.2, right - left + fs * 0.4, bottom - top + fs * 0.4]);
        let cost = (1 - inPlot / area) * 1000 + k * 0.01;
        placed.forEach((q) => { cost += ov(R, q) / area * 100; });
        pts.forEach((q) => { if (q !== p) cost += ov(R, [q.x - q.r, q.y - q.r, q.r * 2, q.r * 2]) * 0.78 / area * 10; });
        if (pos === 'ctr' && !inside) cost += 5;
        if (!best || cost < best.cost) best = { cost, pos, R };
      });
      placed.push(best.R);
      p.label = name; p.pos = best.pos; p.box = best.R;
      p.ink = best.pos === 'ctr' ? labelOn(onWhite(p.colour, BUBBLE.alpha)) : STYLE.text;
    });
    return { left, top, right, bottom, x: xr, y: yr, sX: sX(), sY: sY(), pts, X, Y, parts: P };
  }
  // the same frame the preview starts from, on a 1000-wide canvas: title room, then the bubble geometry
  function bubbleFrame(m, s) {
    const W = 1000, H = W * (s.height || 9) / (s.width || 16), fs = W * 10 / ((s.width || 16) * 28.35);
    let top = fs * 0.6;
    if (String(s.title || '').trim()) top += fs * 1.1 * 1.9;
    const g = bubbleGeom(m, s, { left: fs * 0.4, top, right: W - fs * 0.4, bottom: H - fs * 0.6, fs, cw: fs * 0.47, axis: !!s.axis });
    return Object.assign(g, { W, H, layout: { x: g.left / W, y: g.top / H, w: (g.right - g.left) / W, h: (g.bottom - g.top) / H } });
  }
  /* ---------- PowerPoint export ---------- */
  const CM = 1 / 2.54;
  const SENT = ['A1B2C3', 'A1B2C4', 'A1B2C5'];
  const NOTE = { line: '595959', pt: 0.75 };

  /* Value axis labels: Auto, Show or Hide. Auto (Imran, 14 Dec): no axis when every value carries its own label,
     the axis when any value has none (labels off, thin segments with hidden labels, lines without point labels).
     Ticks set by hand keep the axis. A doughnut has no axis. */
  const AXIS_MODES = ['auto', 'show', 'hide'];
  const axisModeOf = (s) => (AXIS_MODES.includes(s && s.axisMode) ? s.axisMode : 'auto');
  function allLabelled(t, type, s, m) {
    m = m || model(t, type, s);
    const plan = labelPlan(m, type, Object.assign({}, s, { axis: true }), t);
    return m.series.length > 0 && m.series.every((x, i) => x.values.every((v, c) => v == null || plan[i][c]));
  }
  function axisAutoOn(t, type, s, m) {
    if (type === 'doughnut') return false;
    const tk = s.ticks || {};
    if (['min', 'max', 'major'].some((k) => tk[k] !== undefined && tk[k] !== '' && tk[k] != null)) return true;
    return !allLabelled(t, type, s, m);
  }
  function withAxis(t, type, s) {
    if (!s || s._axisDone) return s;
    const mode = axisModeOf(s);
    const on = type === 'doughnut' ? false : type === 'scatter' || type === 'bubble' ? mode !== 'hide' : mode === 'show' ? true : mode === 'hide' ? false : axisAutoOn(t, type, s);
    return Object.assign({}, s, { axis: on, _axisDone: true });
  }

  function axisOpts(s, showVal) {
    const f = STYLE.font, z = STYLE.size, c = STYLE.text;
    return {
      catAxisLabelFontFace: f, catAxisLabelFontSize: z, catAxisLabelColor: c,
      valAxisLabelFontFace: f, valAxisLabelFontSize: z, valAxisLabelColor: c,
      catAxisLineShow: true, catAxisLineColor: STYLE.axisLine, catAxisLineSize: 0.75,
      catAxisMajorTickMark: 'none', valAxisMajorTickMark: 'none',
      valAxisLineShow: false,
      valAxisHidden: !showVal,
      valGridLine: s.gridlines ? { color: STYLE.grid, size: 0.5, style: 'solid' } : { style: 'none' },
      catGridLine: { style: 'none' }
    };
  }

  function titleOpts(s) {
    const title = String(s.title || '').trim();
    if (!title) return { showTitle: false };
    return { showTitle: true, title, titleFontFace: STYLE.font, titleFontSize: STYLE.titleSize, titleBold: true, titleColor: STYLE.text };
  }
  // a waterfall bar drawn with the opposite sign to the number it stands for: show the number's own sign
  function flippedFormat(s, pct) {
    const d = Math.max(0, Math.min(3, s.decimals | 0)), z = d ? '.' + '0'.repeat(d) : '';
    const sfx = pct ? '%' : ','.repeat(scaleOf(s)) + sfxCode(s);
    const body = (pct ? '0' : '#,##0') + z + sfx;
    // positive section shows as negative; negative section shows without its sign
    const neg = s.brackets ? '(' + body + ')' : '-' + body;
    return neg + ';' + body;
  }
  const r6 = (x) => Math.round(x * 1e6) / 1e6;
  // the grey panel: where it sits against the chart, as fractions of the chart (it may reach past the chart's edges)
  /* gap between bars as a % of one bar, PowerPoint's Gap Width (0 to 500); 70 unless set */
  const GAP_DEFAULT = 70;
  function gapOf(s) {
    const g = Number(s && s.gap);
    return s && s.gap !== '' && s.gap != null && isFinite(g) ? Math.max(0, Math.min(500, Math.round(g))) : GAP_DEFAULT;
  }
  function panelOf(s) {
    if (!s.highlight3) return null;
    const p = s.panel || { x: 0, y: 0, w: 1, h: 1 };
    return { x: +p.x || 0, y: +p.y || 0, w: Math.max(0.05, +p.w || 1), h: Math.max(0.05, +p.h || 1) };
  }
  const xmlEsc = (v) => String(v).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  // the hidden line that carries the totals' labels above each stack
  const totalsOpts = (fmtCode) => ({ chartColors: ['FFFFFF'], lineSize: 1, lineDataSymbol: 'none', showValue: true, dataLabelPosition: 't',
    dataLabelFormatCode: fmtCode, dataLabelColor: STYLE.text });
  // "Source: …" as typed; a bare source gets the word in front
  function sourceText(s) {
    const v = String((s && s.source) || '').replace(/\s+/g, ' ').trim();
    if (!v) return '';
    return /^(?:data\s+)?sources?\b|^notes?\b/i.test(v) ? v : 'Source: ' + v;
  }
  // returns a PptxGenJS presentation with one slide holding one chart
  function buildPptx(PptxGenJS, t, type, s) {
    s = withAxis(t, type, s);
    const m = model(t, type, s);
    const pres = new PptxGenJS();
    pres.layout = 'LAYOUT_WIDE';
    pres.title = s.title || 'Chart';
    const slide = pres.addSlide();
    const pct = t.pct;
    const fmt = formatCode(s, pct);
    const nSer = m.series.length;
    const box = { x: 1.5 * CM, y: 3 * CM, w: (s.width || 16) * CM, h: (s.height || 9) * CM };
    const pn = panelOf(s);
    if (pn) { box.x += Math.max(0, -pn.x) * box.w; box.y += Math.max(0, -pn.y) * box.h; }
    const showLegend = s.legend && (type === 'doughnut' || (nSer > 1 && !(s.palette === 'highlight' && nSer === 1)));
    const data = m.series.map((x) => ({ name: x.name, labels: m.categories, values: x.values }));
    const base = Object.assign({}, box, axisOpts(s, s.axis), {
      chartColors: m.colours.list,
      showLegend: showLegend && legendPosOf(s, type) !== 'ends', legendPos: { top: 't', right: 'r', bottom: 'b' }[legendPosOf(s, type)] || 't',
      legendFontFace: STYLE.font, legendFontSize: STYLE.size, legendColor: STYLE.text,
      showValue: !!s.labels, dataLabelFontFace: STYLE.font, dataLabelFontSize: STYLE.size,
      dataLabelColor: STYLE.text, dataLabelFormatCode: fmt, valAxisLabelFormatCode: valueAxisFormat(s, pct, null, m, type),
      dataBorder: { pt: STYLE.outlinePt, color: STYLE.outline },
      chartArea: { fill: null }, plotArea: { fill: null }
    }, titleOpts(s));
    const P = pres.ChartType || pres.charts, CT = P;
    // optional highlight layout: the shapes go on first so the chart sits on top of them
    if (pn) {
      const b = s.box, r4 = (x) => Math.round(x * 1e4) / 1e4;
      slide.addShape(pres.ShapeType.rect, { x: r4(box.x + pn.x * box.w), y: r4(box.y + pn.y * box.h), w: r4(pn.w * box.w), h: r4(pn.h * box.h), fill: { color: HIGHLIGHT.panel }, line: { type: 'none' }, objectName: 'Highlight panel' });
      if (b) slide.addShape(pres.ShapeType.rect, { x: r4(box.x + b.x * box.w), y: r4(box.y + b.y * box.h), w: r4(b.w * box.w), h: r4(b.h * box.h),
        fill: { color: HIGHLIGHT.boxFill }, line: { color: HIGHLIGHT.line, width: HIGHLIGHT.linePt, dashType: 'sysDot' }, objectName: 'Highlight box' });
      if (b && s.plotLayout && type !== 'doughnut') base.layout = s.plotLayout;
    }
    base.objectName = 'Chart';
    // axis ticks set by hand
    const ap = axisPlan(t, type, s, m);
    base.valAxisLabelFormatCode = valueAxisFormat(s, pct, ap.y1.major, m, type);
    const y1o = (o) => Object.assign({}, o.min != null ? { valAxisMinVal: r6(o.min) } : {}, o.max != null ? { valAxisMaxVal: r6(o.max) } : {}, o.major != null ? { valAxisMajorUnit: r6(o.major) } : {});
    if (type !== 'doughnut' && type !== 'scatter' && type !== 'bubble' && !(type === 'combo' && m.secondary)) Object.assign(base, y1o(ap.y1));
    if (ap.skip && type !== 'doughnut' && type !== 'scatter' && type !== 'bubble') base.catAxisLabelFrequency = ap.skip;
    const catRot = type !== 'doughnut' && !horizOf(type, s) && ap.catLabels ? ap.catRot || 0 : null;
    // a CAGR arrow: the plot is pinned so the arrow's shapes land on the bars
    const cp = ap.cagr;
    if (cp && !base.layout) base.layout = s.plotLayout || plotFrame(t, type, s, m, ap.y1.max);
    // notes sit over the chart, so the plot is pinned where the preview drew it
    if (((Array.isArray(s.notePlaces) && s.notePlaces.length) || (Array.isArray(s.labelMoves) && s.labelMoves.length)) && s.plotLayout && !base.layout) base.layout = s.plotLayout;
    let chartXmlFix = { gap: gapOf(s), lineWeight: lineWeightOf(s), insideSeries: [], perPointLabels: null, catLabelsOff: !ap.catLabels && type !== 'doughnut', catRot,
      seriesFormats: m.series.some((x) => x.pct !== pct) && type !== 'stacked100' ? m.series.map((x) => formatCode(s, x.pct)) : null };
    // labels: per series on or off, and per point hidden where a segment is too small to hold one
    const plan = labelPlan(m, type, s, t);
    const pos = labelPos(type, s);
    chartXmlFix.seriesShow = m.series.map((x) => seriesLabelOn(s, x.name));
    chartXmlFix.hide = plan.map((row) => row.map((on) => !on));
    base.showValue = chartXmlFix.seriesShow.some(Boolean);

    if (type === 'bubble') {
      // X, Y and size from the first three columns; the plot is pinned where the preview drew it, so each label's place holds
      const g = bubbleFrame(m, s), P = g.parts, keep = g.pts.slice().sort((a, b) => a.i - b.i);
      const sdata = [{ name: P.xs.name, values: keep.map((p) => P.xs.values[p.i]) }, { name: P.ys.name, values: keep.map((p) => P.ys.values[p.i]), sizes: keep.map((p) => P.zs.values[p.i]) }];
      const axT = { color: STYLE.text, size: STYLE.size, font: STYLE.font };
      Object.assign(base, {
        chartColors: [keep.length ? keep[0].colour : DISTINCT[2]], showLegend: false, showValue: false, showLabel: false,
        showValAxisTitle: !!P.yTitle, valAxisTitle: P.yTitle, valAxisTitleColor: axT.color, valAxisTitleFontSize: axT.size, valAxisTitleFontFace: axT.font,
        showCatAxisTitle: !!P.xTitle, catAxisTitle: P.xTitle, catAxisTitleColor: axT.color, catAxisTitleFontSize: axT.size, catAxisTitleFontFace: axT.font,
        catAxisLabelFormatCode: formatCode(g.sX, P.xs.pct), valAxisLabelFormatCode: formatCode(g.sY, P.ys.pct), catAxisHidden: !s.axis, valAxisHidden: !s.axis,
        catAxisMinVal: r6(g.x[0]), catAxisMaxVal: r6(g.x[1]), catAxisMajorUnit: r6(g.x[2]), valAxisMinVal: r6(g.y[0]), valAxisMaxVal: r6(g.y[1]), valAxisMajorUnit: r6(g.y[2]),
        layout: g.layout
      });
      chartXmlFix.seriesShow = null; chartXmlFix.hide = null; chartXmlFix.seriesFormats = null;
      chartXmlFix.xFmt = formatCode(g.sX, P.xs.pct);
      chartXmlFix.bubble = { pts: keep.map((p) => ({ colour: p.colour, label: p.label, pos: p.pos, ink: p.ink })), show: !!s.labels, scale: +s.bubbleScale > 0 ? +s.bubbleScale : BUBBLE.scale };
      slide.addChart(CT.bubble, sdata, base);
    } else if (type === 'scatter') {
      // X from the first column, Y from the second; each dot labelled with its row's name; axis titles name the two measures
      const xs = m.series[0], ys = m.series[1] || m.series[0];
      const sdata = [{ name: xs.name, values: xs.values }, { name: ys.name, values: ys.values, labels: m.categories.map(String) }];
      const axT = { color: STYLE.text, size: STYLE.size, font: STYLE.font };
      Object.assign(base, {
        lineSize: 0, lineDataSymbol: 'circle', lineDataSymbolSize: 7, lineDataSymbolLineSize: 0.75, lineDataSymbolLineColor: 'FFFFFF',
        chartColors: [m.colours.list[0] || DISTINCT[2]], showLegend: false, showValue: false, showLabel: !!s.labels, dataLabelFormatScatter: 'custom',
        dataLabelPosition: labelPos(type, s),
        showValAxisTitle: true, valAxisTitle: ys.name, valAxisTitleColor: axT.color, valAxisTitleFontSize: axT.size, valAxisTitleFontFace: axT.font,
        showCatAxisTitle: true, catAxisTitle: xs.name, catAxisTitleColor: axT.color, catAxisTitleFontSize: axT.size, catAxisTitleFontFace: axT.font,
        catAxisLabelFormatCode: formatCode(plainOf(s), xs.pct), valAxisLabelFormatCode: formatCode(plainOf(s), ys.pct), catAxisHidden: false, valAxisHidden: false
      });
      chartXmlFix.seriesShow = null; chartXmlFix.hide = null; chartXmlFix.seriesFormats = null;
      const okX = xs.values.filter((v, i) => v != null && ys.values[i] != null), okY = ys.values.filter((v, i) => v != null && xs.values[i] != null);
      if (okX.length) { const rx = scatterRange(okX), ry = scatterRange(okY);
        Object.assign(base, { catAxisMinVal: r6(rx[0]), catAxisMaxVal: r6(rx[1]), catAxisMajorUnit: r6(rx[2]), valAxisMinVal: r6(ry[0]), valAxisMaxVal: r6(ry[1]), valAxisMajorUnit: r6(ry[2]) }); }
      chartXmlFix.scatter = { colours: m.colours.list, pos: labelPos(type, s), show: !!s.labels };
      chartXmlFix.xFmt = formatCode(plainOf(s), xs.pct);
      slide.addChart(P.scatter, sdata, base);
    } else if (type === 'waterfall') {
      const parts = waterfallParts(m.steps);
      const wfData = [
        { name: 'Base (hidden)', labels: m.categories, values: parts.map((p) => p.base) },
        { name: m.series[0].name, labels: m.categories, values: parts.map((p) => p.bar) },
        { name: m.series[0].name + ' (below zero)', labels: m.categories, values: parts.map((p) => p.below) }
      ];
      Object.assign(base, {
        barDir: 'col', barGrouping: 'stacked', barGapWidthPct: gapOf(s), barOverlapPct: 100,
        dataLabelPosition: 'ctr', showLegend: false, chartColors: [MUTED, MUTED, MUTED]
      });
      chartXmlFix.waterfall = {
        colours: m.colours.list, labels: !!s.labels,
        points: (() => { const L = wfLabels(m, s, pct); return m.steps.map((st, i) => {
          const p = parts[i], seg = p.bar;
          const flip = !p.crosses && seg !== 0 && Math.sign(seg) !== Math.sign(st.value || seg);
          return { text: L[i] ? L[i].lines.join('\n') : p.crosses ? formatValue(st.value, s, pct) : null, fmt: flip ? flippedFormat(s, pct) : fmt, colour: wfInk(m.colours.list[i]) };
        }); })()
      };
      chartXmlFix.seriesFormats = null; chartXmlFix.seriesShow = null; chartXmlFix.hide = null;
      base.showValue = !!s.labels;
      slide.addChart(P.bar, wfData, base);
    } else if (type === 'doughnut') {
      const sumsTo100 = Math.abs(m.series[0].values.reduce((a, v) => a + (v || 0), 0) - (pct ? 1 : 100)) < (pct ? 0.03 : 3);
      Object.assign(base, {
        holeSize: s.pie ? 0 : 60, showPercent: !!s.labels && !sumsTo100, showValue: !!s.labels && sumsTo100,
        dataLabelPosition: 'ctr', dataLabelColor: SENT[0], showLeaderLines: false, firstSliceAng: 0,
        dataLabelFormatCode: sumsTo100 ? fmt : '0%'
      });
      chartXmlFix.perPointLabels = m.colours.list.map(labelOn);
      chartXmlFix.doughnutHide = chartXmlFix.hide[0];
      chartXmlFix.hide = null;
      // a pie is a doughnut with no hole (Imran, 17 Dec)
      if (s.pie) delete base.holeSize;
      slide.addChart(s.pie ? P.pie : P.doughnut, data, base);
    } else if (type === 'area') {
      // stacked areas (Imran, 17 Dec); as 100%, each period's parts are shown as shares
      Object.assign(base, { barGrouping: 'stacked' });
      delete base.dataLabelPosition;
      if (s.area100) { chartXmlFix.areaPct = true; base.valAxisLabelFormatCode = '0%'; if (!pct) base.dataLabelFormatCode = fmt; }
      slide.addChart(P.area, data, base);
    } else if (type === 'line') {
      Object.assign(base, {
        lineSize: lineWeightOf(s), dataLabelPosition: pos
      }, markOpts(s));
      if (s.legend && nSer > 1 && legendPosOf(s, type) === 'ends') {
        // each line named at its right end, in its own colour (made dark enough to read); the value stays if that point had one
        base.layout = base.layout || plotFrame(t, type, s, m, ap.y1.max);
        const sp = ap.y1.min != null && ap.y1.max != null ? endSpread(m, s, base.layout, ap.y1.min, ap.y1.max) : null;
        chartXmlFix.ends = m.series.map((x, i) => {
          let last = x.values.length - 1; while (last > 0 && x.values[last] == null) last--;
          return { idx: last, ink: endInk(m.colours.list[i]), val: !!(chartXmlFix.seriesShow[i] && plan[i][last]), fmt: formatCode(s, x.pct), dy: sp ? sp[i].dy : 0 };
        });
      }
      slide.addChart(P.line, data, base);
    } else if (type === 'combo') {
      // bars (clustered or stacked) on the left axis; lines on the left axis or their own on the right
      const cb = m.combo, cols = m.colours.list, show = chartXmlFix.seriesShow, nC = m.categories.length;
      const pick = (f) => cb.map((c, i) => (f(c) ? i : -1)).filter((i) => i >= 0);
      const bars = pick((c) => c.kind === 'bar'), l1 = pick((c) => c.kind === 'line' && c.axis === 1), l2 = pick((c) => c.kind === 'line' && c.axis === 2);
      const sf = (i) => formatCode(s, m.series[i].pct);
      const lineOpts = (idx, sec) => Object.assign({ chartColors: idx.map((i) => cols[i]), lineSize: lineWeightOf(s) }, markOpts(s), {
        showValue: idx.some((i) => show[i]), dataLabelPosition: 't', dataLabelFormatCode: sf(idx[0]), dataLabelColor: STYLE.text }, sec ? { secondaryValAxis: true, secondaryCatAxis: true } : {});
      const multi = [];
      if (bars.length) multi.push({ type: P.bar, data: bars.map((i) => data[i]), options: { barDir: 'col', barGrouping: m.stackBars ? 'stacked' : 'clustered', chartColors: bars.map((i) => cols[i]),
        barGapWidthPct: gapOf(s), barOverlapPct: m.stackBars ? 100 : -10, showValue: bars.some((i) => show[i]), dataLabelPosition: m.stackBars ? 'ctr' : 'outEnd', dataLabelFormatCode: sf(bars[0]), dataLabelColor: m.stackBars ? SENT[1] : STYLE.text } });
      // labels inside stacked bars: black or white for each bar's own fill (the bars come first in the chart)
      if (m.stackBars) chartXmlFix.insideSeries = bars.map((i) => labelOn(cols[i]));
      if (l1.length) multi.push({ type: P.line, data: l1.map((i) => data[i]), options: lineOpts(l1, false) });
      // totals above the stacks: a line with no line, only its labels
      if (m.totals) multi.push({ type: P.line, data: [{ name: 'Total', labels: m.categories, values: m.totals }], options: totalsOpts(sf(bars[0])) });
      if (l2.length) multi.push({ type: P.line, data: l2.map((i) => data[i]), options: lineOpts(l2, true) });
      const order = bars.concat(l1, m.totals ? [-1] : [], l2);
      const ax = axisOpts(s, s.axis);
      Object.assign(base, { showLegend: !!s.legend && nSer > 1 });
      if (m.secondary) {
        const axis = (o, fmtCode, grid) => Object.assign({ showValAxisTitle: false, valAxisHidden: !s.axis, valAxisLabelFormatCode: fmtCode, valGridLine: grid,
          valAxisLabelFontFace: STYLE.font, valAxisLabelFontSize: STYLE.size, valAxisLabelColor: STYLE.text, valAxisLineShow: false, valAxisMajorTickMark: 'none' }, y1o(o));
        base.valAxes = [axis(ap.y1, axisFormat(s, m.series[order[0]].pct, ap.y1.major), ax.valGridLine), axis(ap.y2, axisFormat(s, m.series[l2[0]].pct, ap.y2.major), { style: 'none' })];
        base.catAxes = [{ catAxisTitle: '' }, { catAxisHidden: true }];
      } else base.valAxisLabelFormatCode = valueAxisFormat(s, m.series[order[0]].pct, ap.y1.major, m, type);
      delete base.chartColors;
      chartXmlFix.seriesShow = order.map((i) => (i < 0 ? true : show[i]));
      chartXmlFix.seriesFormats = order.map((i) => sf(i < 0 ? bars[0] : i));
      chartXmlFix.hide = m.stackBars ? order.map((i) => (i < 0 ? m.categories.map((_, c) => m.totals[c] == null) : plan[i].map((on) => !on))) : null;
      if (m.totals) chartXmlFix.totals = { index: order.indexOf(-1), rot: !!s.totRot };
      chartXmlFix.renumber = true;
      slide.addChart(multi, base);
    } else {
      const grouping = type === 'stacked' ? 'stacked' : type === 'stacked100' ? 'percentStacked' : 'clustered';
      const stackedish = grouping !== 'clustered';
      Object.assign(base, {
        barDir: horizOf(type, s) ? 'bar' : 'col', barGrouping: grouping,
        barGapWidthPct: gapOf(s), barOverlapPct: stackedish ? 100 : -10,
        dataLabelPosition: pos
      });
      const inside = pos !== 'outEnd';
      if (type === 'stacked100' && !pct) {
        // show each part's share rather than its raw value
        base.dataLabelFormatCode = fmt;
        base.valAxisLabelFormatCode = '0%';
      }
      if (horizOf(type, s)) base.catAxisOrientation = 'maxMin';
      if (inside && !m.colours.perPoint) {
        base.dataLabelColor = SENT[1];
        chartXmlFix.insideSeries = m.colours.list.map(labelOn);
      }
      if (inside && m.colours.perPoint) chartXmlFix.pointColours = [m.colours.list.map(labelOn)];
      chartXmlFix.pointFmt = fmt;
      chartXmlFix.pointPos = pos;
      if (Array.isArray(s.labelMoves) && s.labelMoves.length && String(s.smallLabels) === 'out') chartXmlFix.labelMoves = s.labelMoves;
      if (m.colours.perPoint) base.chartColors = m.colours.list;
      if (m.totals && type === 'stacked' && horizOf(type, s)) {
        // sideways: the total is one more stacked bar, with no fill, its number just past the end of the stack; the fixed axis end cuts it off
        const data2 = data.concat([{ name: 'Total', labels: m.categories, values: m.totals }]);
        if (!m.colours.perPoint) base.chartColors = m.colours.list.slice(0, nSer).concat(['FFFFFF']);
        if (chartXmlFix.insideSeries.length) chartXmlFix.insideSeries = chartXmlFix.insideSeries.concat([STYLE.text]);
        if (chartXmlFix.seriesShow) chartXmlFix.seriesShow = chartXmlFix.seriesShow.concat([true]);
        if (chartXmlFix.hide) chartXmlFix.hide = chartXmlFix.hide.concat([m.categories.map((_, c) => m.totals[c] == null)]);
        if (chartXmlFix.seriesFormats) chartXmlFix.seriesFormats = chartXmlFix.seriesFormats.concat([fmt]);
        chartXmlFix.totalsBar = { index: nSer };
        base.showValue = true;
        slide.addChart(P.bar, data2, base);
      } else if (m.totals && type === 'stacked') {
        // totals above the stacks: the bars, then a line with no line, only its labels
        const barOpts = { barDir: 'col', barGrouping: 'stacked', chartColors: m.colours.list, barGapWidthPct: gapOf(s), barOverlapPct: 100,
          showValue: base.showValue, dataLabelPosition: pos, dataLabelFormatCode: fmt, dataLabelColor: base.dataLabelColor || STYLE.text };
        const multi = [{ type: P.bar, data, options: barOpts }, { type: P.line, data: [{ name: 'Total', labels: m.categories, values: m.totals }], options: totalsOpts(fmt) }];
        ['barDir', 'barGrouping', 'barGapWidthPct', 'barOverlapPct', 'dataLabelPosition', 'chartColors'].forEach((k) => delete base[k]);
        base.valAxisLabelFormatCode = valueAxisFormat(s, pct, ap.y1.major, m, type);
        if (chartXmlFix.insideSeries.length) chartXmlFix.insideSeries = chartXmlFix.insideSeries.concat([STYLE.text]);
        chartXmlFix.seriesShow = chartXmlFix.seriesShow.concat([true]);
        chartXmlFix.hide = chartXmlFix.hide.concat([m.categories.map((_, c) => m.totals[c] == null)]);
        if (chartXmlFix.seriesFormats) chartXmlFix.seriesFormats = chartXmlFix.seriesFormats.concat([fmt]);
        chartXmlFix.totals = { index: nSer, rot: !!s.totRot };
        chartXmlFix.renumber = true;
        base.showValue = true;
        slide.addChart(multi, base);
      } else slide.addChart(P.bar, data, base);
    }
    // notes (Imran, 17 Dec): each a text box with a hairline to its bar or point, placed where the preview shows it
    if (Array.isArray(s.notePlaces)) s.notePlaces.forEach((n, k) => {
      const X = (f) => box.x + f * box.w, Y = (f) => box.y + f * box.h;
      const ax = X(n.ax), ay = Y(n.ay), ex = X(n.ex), ey = Y(n.ey), w = n.w * box.w + 0.15 * CM, h = n.h * box.h;
      if (n.line) slide.addShape(pres.ShapeType.line, { x: r6(Math.min(ax, ex)), y: r6(Math.min(ay, ey)), w: r6(Math.max(0.0001, Math.abs(ex - ax))), h: r6(Math.max(0.0001, Math.abs(ey - ay))),
        flipH: (ex < ax) !== (ey < ay), line: { color: NOTE.line, width: NOTE.pt }, objectName: 'Note line ' + (k + 1) });
      slide.addText(String(n.text), { x: r6(X(n.nx) - w / 2), y: r6(Y(n.ny) - h / 2), w: r6(w), h: r6(h), fontFace: STYLE.font, fontSize: STYLE.size, bold: !!n.bold, color: STYLE.text,
        align: 'center', valign: 'middle', margin: 0, wrap: false, objectName: 'Note ' + (k + 1) });
    });
    // the source, as its own text box under the chart: Roboto 9 italic, black
    const src = sourceText(s);
    if (src) slide.addText(src, { x: r6(box.x), y: r6(box.y + box.h + 0.1 * CM), w: r6(box.w), h: r6(0.6 * CM), fontFace: 'Roboto', fontSize: 9, italic: true, color: '000000',
      margin: 0, align: 'left', valign: 'top', objectName: 'Source' });
    if (cp && cp.mode === 'segments') {
      const g = segOverlay(cp, m, base.layout, ap, box.w / CM, box.h / CM);
      g.lines.forEach((l, k) => slide.addShape(pres.ShapeType.line, { x: r6(box.x + l.x1 * CM), y: r6(box.y + Math.min(l.y1, l.y2) * CM), w: r6((l.x2 - l.x1) * CM), h: r6(Math.abs(l.y2 - l.y1) * CM),
        flipV: l.y2 < l.y1, line: { color: SEG_LINE.color, width: SEG_LINE.pt }, objectName: 'CAGR line ' + (k + 1) }));
      g.texts.forEach((b, k) => slide.addText([].concat(...b.paras.map((pa, pi) => pa.map((run, ri) => ({ text: run[0], options: { bold: run[1], breakLine: ri === pa.length - 1 && pi < b.paras.length - 1 } })))),
        { x: r6(box.x + b.x * CM), y: r6(box.y + b.y * CM), w: r6(b.w * CM), h: r6(b.h * CM), fontFace: STYLE.font, fontSize: STYLE.size, color: STYLE.text,
          align: 'left', valign: 'middle', margin: 0, wrap: false, fit: 'none', objectName: b.role === 'head' ? 'CAGR heading' : 'CAGR ' + (k) }));
    }
    // overall arrows; beside segment CAGRs their names start "Total" so they stay apart from the segments' hairlines
    if (cp && cagrArrows(cp).length) {
      const pre = cp.mode === 'segments' ? 'Total ' : '';
      const L = base.layout, r = { l: box.x + L.x * box.w, t: box.y + L.y * box.h, w: L.w * box.w, h: L.h * box.h };
      const ln = { color: CAGR_STYLE.line, width: CAGR_STYLE.pt };
      const seg = (x, y, w, h, name, arrow) => slide.addShape(pres.ShapeType.line, { x: r6(x), y: r6(y), w: r6(w), h: r6(h), line: Object.assign({}, ln, arrow ? { endArrowType: 'triangle' } : {}), objectName: name });
      // every arrow's lines first, then the boxes, so no box is crossed by another period's line
      const gs = cagrGeoms(cp, r, ap.y1.min, ap.y1.max, STYLE.size / 72), tag = (j) => (j ? ' (' + (j + 1) + ')' : '');
      gs.forEach((g, j) => {
        const n = tag(j);
        seg(g.x0, g.lev, 0, g.y0 - g.lev, pre + 'CAGR line 1' + n);
        seg(g.x0, g.lev, g.x1 - g.x0, 0, pre + 'CAGR line 2' + n);
        seg(g.x1, g.lev, 0, g.y1 - g.lev, pre + 'CAGR arrow' + n, true);
      });
      gs.forEach((g, j) => {
        const n = tag(j);
        slide.addText(g.label, { shape: pres.ShapeType.roundRect, rectRadius: 0.04, x: r6(g.lx), y: r6(g.ly), w: r6(g.lw), h: r6(g.lh),
          fill: { color: 'FFFFFF' }, line: { color: CAGR_STYLE.line, width: 0.75 }, fontFace: STYLE.font, fontSize: STYLE.size, color: STYLE.text,
          align: 'center', valign: 'middle', margin: 0, wrap: false, fit: 'none', objectName: pre + 'CAGR label' + n });
      });
    }
    return { pres, fix: chartXmlFix, model: m, cagr: cp };
  }

  /* Post-process chart XML: chart-wide Roboto Condensed 10 default, per-series and per-point label colours */
  function fixChartXml(xml, fix) {
    const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${STYLE.size * 100}"><a:solidFill><a:srgbClr val="${STYLE.text}"/></a:solidFill><a:latin typeface="${STYLE.font}"/><a:ea typeface="${STYLE.font}"/><a:cs typeface="${STYLE.font}"/></a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>`;
    // chart-level default text (between </c:spPr> of chartSpace and <c:externalData>, or before </c:chartSpace>)
    if (!/<\/c:chart>\s*(<c:spPr>[\s\S]*?<\/c:spPr>)?\s*<c:txPr>/.test(xml)) {
      xml = xml.replace(/(<\/c:chart>\s*(?:<c:spPr>[\s\S]*?<\/c:spPr>)?)/, '$1' + txPr);
    }
    xml = xml.replace('<c:roundedCorners val="1"/>', '<c:roundedCorners val="0"/>');
    // gap width as set (pptxgenjs drops 0 on stacked bars and puts its own default back)
    if (fix.gap != null) xml = xml.replace(/<c:gapWidth val="\d+"\/>/g, `<c:gapWidth val="${fix.gap}"/>`);
    // hidden value axes stay in the chart (scale intact, labels off) so they can be switched back on in PowerPoint
    xml = xml.replace(/(<c:valAx>[\s\S]*?)<c:delete val="1"\/>([\s\S]*?)<c:tickLblPos val="[a-zA-Z]+"\/>/g,
      (all, a, b) => a + '<c:delete val="0"/>' + b + '<c:tickLblPos val="none"/>');
    // mixed units: each series keeps its own label format
    if (fix.seriesFormats) {
      let k = 0;
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
        const f = fix.seriesFormats[k++] || 'General';
        return ser.replace(/(<c:dLbls>\s*<c:numFmt formatCode=")[^"]*(")/, '$1' + f.replace(/"/g, '&quot;') + '$2');
      });
    }
    // per series: labels on or off; per point: hidden labels, or a label colour that suits the bar it sits in
    if (fix.seriesShow || fix.hide || fix.pointColours) {
      let k = 0;
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
        const i = k++;
        const show = fix.seriesShow ? fix.seriesShow[i] !== false : true;
        if (!show) return ser.replace(/(<c:dLbls>[\s\S]*?)<c:showVal val="1"\/>/, '$1<c:showVal val="0"/>');
        const hide = fix.hide && fix.hide[i], cols = fix.pointColours && fix.pointColours[i];
        if (!hide && !cols) return ser;
        const per = (hide || cols).map((_, c) => {
          if (hide && hide[c]) return `<c:dLbl><c:idx val="${c}"/><c:delete val="1"/></c:dLbl>`;
          if (!cols) return '';
          return `<c:dLbl><c:idx val="${c}"/><c:numFmt formatCode="${xmlEsc(fix.pointFmt || 'General')}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr ${runProps(cols[c])}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr><c:dLblPos val="${fix.pointPos || 'ctr'}"/>${FLAGS(true)}</c:dLbl>`;
        }).join('');
        return ser.replace('<c:dLbls>', '<c:dLbls>' + per);
      });
    }
    // doughnut: hide the labels on slices too thin to hold them
    if (fix.doughnutHide && fix.doughnutHide.some(Boolean)) {
      let c = 0;
      xml = xml.replace(/<c:dLbl>[\s\S]*?<\/c:dLbl>/g, (d) => { const i = c++; return fix.doughnutHide[i] ? `<c:dLbl><c:idx val="${i}"/><c:delete val="1"/></c:dLbl>` : d; });
    }
    // stacked: one label colour per series, in series order
    if (fix.insideSeries && fix.insideSeries.length) {
      let i = 0;
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
        const col = fix.insideSeries[i++ % fix.insideSeries.length];
        return ser.split(SENT[1]).join(col);
      });
      xml = xml.split(SENT[1]).join(STYLE.text);
    }
    // scatter: each dot its own colour (a highlight), the labels in the house font beside their dots
    if (fix.scatter) {
      const sc = fix.scatter, pts = sc.colours.map((c, i) => `<c:dPt><c:idx val="${i}"/><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:marker><c:bubble3D val="0"/></c:dPt>`).join('');
      let k = 0;
      xml = xml.replace(/<c:ser>([\s\S]*?)<\/c:ser>/g, (all, inner) => {
        if (k++ !== 0) return all;
        inner = inner.replace(/(<\/c:marker>)(?![\s\S]*<\/c:marker>)/, '$1' + pts);
        inner = inner.replace(/<c:dLblPos val="\w+"\/>/g, `<c:dLblPos val="${sc.pos}"/>`);
        return '<c:ser>' + inner + '</c:ser>';
      });
      xml = xml.replace(/sz="1800"/g, `sz="${STYLE.size * 100}"`).replace(/typeface="Arial"/g, `typeface="${STYLE.font}"`);
    }
    // bubbles: fill at 70%, a white outline, each bubble's label with its row's name where the tidy plan put it
    if (fix.bubble) {
      const bu = fix.bubble, A = Math.round(BUBBLE.alpha * 100000);
      const fill = (c) => `<a:solidFill><a:srgbClr val="${c}"><a:alpha val="${A}"/></a:srgbClr></a:solidFill>${OUTLINE()}`;
      const c0 = bu.pts.length ? bu.pts[0].colour : DISTINCT[2];
      const dpts = bu.pts.map((p, k) => `<c:dPt><c:idx val="${k}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr>${fill(p.colour)}</c:spPr></c:dPt>`).join('');
      const lbl = (p, k) => `<c:dLbl><c:idx val="${k}"/><c:tx><c:rich><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr><a:defRPr ${runProps(p.ink)}</a:defRPr></a:pPr><a:r><a:rPr lang="en-GB" ${runProps(p.ink)}</a:rPr><a:t>${xmlEsc(p.label)}</a:t></a:r></a:p></c:rich></c:tx><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="${p.pos}"/>${FLAGS(true)}</c:dLbl>`;
      const dl = `<c:dLbls>${bu.show ? bu.pts.map(lbl).join('') : ''}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr}${FLAGS(false)}</c:dLbls>`;
      xml = xml.replace(/<c:bubbleChart>([\s\S]*?)(<c:axId\b)/, (all, body, ax) => {
        body = body.replace(/(<\/c:ser>)\s*<c:dLbls>[\s\S]*?<\/c:dLbls>/, '$1').replace(/<c:bubbleScale[^>]*\/>|<c:showNegBubbles[^>]*\/>|<c:sizeRepresents[^>]*\/>/g, '');
        body = body.replace(/<c:ser>([\s\S]*?)<\/c:ser>/, (sa, inner) => {
          inner = inner.replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/g, '').replace(/<c:dPt>[\s\S]*?<\/c:dPt>/g, '').replace(/<c:invertIfNegative[^>]*\/>/g, '');
          inner = inner.replace(/<c:spPr>[\s\S]*?<\/c:spPr>/, `<c:spPr>${fill(c0)}</c:spPr><c:invertIfNegative val="0"/>${dpts}${dl}`);
          return '<c:ser>' + inner + '</c:ser>';
        });
        return `<c:bubbleChart>${body}<c:bubbleScale val="${Math.round(bu.scale)}"/><c:showNegBubbles val="0"/><c:sizeRepresents val="area"/>${ax}`;
      });
      xml = xml.replace(/sz="1[28]00"/g, `sz="${STYLE.size * 100}"`).replace(/typeface="Arial"/g, `typeface="${STYLE.font}"`);
    }
    // the X axis of a scatter or bubble chart: its own number format (PptxGenJS repeats the Y axis's there)
    if (fix.xFmt) xml = xml.replace(/(<c:valAx>(?:(?!<\/c:valAx>)[\s\S])*?<c:axPos val="b"\/>(?:(?!<\/c:valAx>)[\s\S])*?)<c:numFmt formatCode="[^"]*" sourceLinked="[01]"\/>/, (all, a) => `${a}<c:numFmt formatCode="${xmlEsc(fix.xFmt)}" sourceLinked="0"/>`);
    // 100% stacked areas: PptxGenJS writes only plain stacking for areas
    if (fix.areaPct) xml = xml.replace(/(<c:areaChart>\s*)<c:grouping val="stacked"\/>/, '$1<c:grouping val="percentStacked"/>');
    // doughnut: PptxGenJS writes one label per slice; colour each for its slice and fix the leftover defaults
    if (fix.perPointLabels) {
      let k = 0;
      xml = xml.replace(/<c:dLbl>[\s\S]*?<\/c:dLbl>/g, (d) => d.split(SENT[0]).join(fix.perPointLabels[k++ % fix.perPointLabels.length]));
      xml = xml.split(SENT[0]).join(STYLE.text);
      xml = xml.replace(/sz="1800"/g, `sz="${STYLE.size * 100}"`).replace(/typeface="Arial"/g, `typeface="${STYLE.font}"`);
    }
    // diamond markers are white inside (pptxgenjs fills them with the series colour); the outline keeps the line's colour
    xml = xml.replace(/<c:marker>\s*<c:symbol val="diamond"\/>[\s\S]*?<\/c:marker>/g, (mk) => mk.replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/, `<a:solidFill><a:srgbClr val="${MARKER.fill}"/></a:solidFill>`)
      .replace(/<a:ln w="[\d.]+"/, `<a:ln w="${Math.round((fix.lineWeight || MARKER.pt) * 12700)}"`));
    if (fix.ends) {
      let k = 0;
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
        const e = fix.ends[k++]; if (!e) return ser;
        ser = ser.replace(new RegExp(`<c:dLbl><c:idx val="${e.idx}"/>[\\s\\S]*?</c:dLbl>`), '');
        const lay = Math.abs(e.dy || 0) > 1e-4 ? `<c:layout><c:manualLayout><c:x val="0"/><c:y val="${(Math.round(e.dy * 1e5) / 1e5)}"/></c:manualLayout></c:layout>` : '';
        const lbl = `<c:dLbl><c:idx val="${e.idx}"/>${lay}<c:numFmt formatCode="${xmlEsc(e.fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr><a:defRPr ${runProps(e.ink)}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr><c:dLblPos val="r"/><c:showLegendKey val="0"/><c:showVal val="${e.val ? 1 : 0}"/><c:showCatName val="0"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:separator>  </c:separator></c:dLbl>`;
        return ser.replace(/<c:dLbls>/, '<c:dLbls>' + lbl);
      });
    }
    // labels moved outside their segments: each shifted from its centred place, in black, with PowerPoint's own leader line back to its bar
    if (fix.labelMoves && fix.labelMoves.length) {
      let k = 0;
      const r5 = (v) => Math.round(v * 1e5) / 1e5;
      const LEAD = '<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showLeaderLines val="1"/><c15:leaderLines><c:spPr><a:ln w="7620" cap="flat"><a:solidFill><a:srgbClr val="595959"/></a:solidFill><a:round/></a:ln></c:spPr></c15:leaderLines></c:ext></c:extLst>';
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
        const i = k++, mv = fix.labelMoves.filter((q) => q.si === i);
        if (!mv.length || !/<c:dLbls>/.test(ser)) return ser;
        mv.forEach((q) => {
          ser = ser.replace(new RegExp(`<c:dLbl><c:idx val="${q.ci}"/>[\\s\\S]*?</c:dLbl>`), '');
          const f = (fix.seriesFormats && fix.seriesFormats[i]) || fix.pointFmt || 'General';
          ser = ser.replace('<c:dLbls>', `<c:dLbls><c:dLbl><c:idx val="${q.ci}"/><c:layout><c:manualLayout><c:x val="${r5(q.dx)}"/><c:y val="${r5(q.dy)}"/></c:manualLayout></c:layout><c:numFmt formatCode="${xmlEsc(f)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr><a:defRPr ${runProps(STYLE.text)}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr><c:dLblPos val="ctr"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>`);
        });
        return ser.replace(/<c:dLbls>([\s\S]*?)<\/c:dLbls>/, (d, inner) => (/<c:extLst>/.test(inner) ? d : `<c:dLbls>${inner}${LEAD}</c:dLbls>`));
      });
    }
    if (fix.waterfall) xml = fixWaterfall(xml, fix.waterfall);
    if (fix.totals) xml = fixTotals(xml, fix.totals.index, fix.totals.rot);
    if (fix.totalsBar) xml = fixTotalsBar(xml, fix.totalsBar.index);
    // a combo's groups each count their series from 0: number them once across the chart, as PowerPoint expects
    if (fix.renumber) {
      let k = 0;
      xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => { const i = k++; return ser.replace(/<c:idx val="\d+"\/>/, `<c:idx val="${i}"/>`).replace(/<c:order val="\d+"\/>/, `<c:order val="${i}"/>`); });
    }
    // category labels switched off: the axis line stays, its labels go
    // pptxgenjs writes tickLblSkip after noMultiLvlLbl, which breaks the schema's order, so readers skip it: put it first
    xml = xml.replace(/<c:catAx>[\s\S]*?<\/c:catAx>/g, (ax) => { const sk = ax.match(/\s*<c:tickLblSkip val="\d+"\/>/); return sk ? ax.replace(sk[0], '').replace(/<c:noMultiLvlLbl/, sk[0].trim() + '<c:noMultiLvlLbl') : ax; });
    // the angle is always written, so PowerPoint does not turn flat labels on its own
    if (fix.catRot != null) xml = xml.replace(/<c:catAx>[\s\S]*?<\/c:catAx>/, (ax) => ax.replace(/(<c:txPr>\s*)<a:bodyPr[^>]*?\/>/, `$1<a:bodyPr rot="${-fix.catRot * 60000}" vert="horz"/>`));
    if (fix.catLabelsOff) xml = xml.replace(/(<c:catAx>[\s\S]*?)<c:tickLblPos val="[a-zA-Z]+"\/>/, '$1<c:tickLblPos val="none"/>');
    // transparent chart and plot area: no fill, no border
    const NOFILL = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>';
    xml = xml.replace(/<c:spPr>(?:(?!<c:spPr>)[\s\S])*?<\/c:spPr>(\s*<\/c:plotArea>)/, (all, end) => NOFILL + end);
    xml = xml.replace(/(<\/c:chart>\s*)<c:spPr>[\s\S]*?<\/c:spPr>/, (all, end) => end + NOFILL);
    return fontAll(xml);
  }
  /* every run of chart text names the house font itself, so a deck's theme font (often Roboto) can't take over,
     even for text typed into the chart later (end-of-paragraph properties) */
  function fontAll(xml) {
    const F = `<a:latin typeface="${STYLE.font}"/><a:ea typeface="${STYLE.font}"/><a:cs typeface="${STYLE.font}"/>`;
    xml = xml.replace(/typeface="[^"]*"/g, `typeface="${STYLE.font}"`);
    xml = xml.replace(/<a:(defRPr|rPr|endParaRPr)\b([^>]*?)\/>/g, (all, tag, attrs) => `<a:${tag}${attrs}>${F}</a:${tag}>`);
    return xml.replace(/<a:(defRPr|rPr|endParaRPr)\b([^>]*)>([\s\S]*?)<\/a:\1>/g, (all, tag, attrs, body) => {
      if (/<a:latin\b/.test(body)) return all;
      const at = body.search(/<a:(?:sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b/);
      return `<a:${tag}${attrs}>${at < 0 ? body + F : body.slice(0, at) + F + body.slice(at)}</a:${tag}>`;
    });
  }

  const OUTLINE = () => `<a:ln w="${Math.round(STYLE.outlinePt * 12700)}" cap="flat"><a:solidFill><a:srgbClr val="${STYLE.outline}"/></a:solidFill><a:prstDash val="solid"/><a:round/></a:ln>`;
  const runProps = (col) => `sz="${STYLE.size * 100}" b="0"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${STYLE.font}"/><a:ea typeface="${STYLE.font}"/><a:cs typeface="${STYLE.font}"/>`;
  const FLAGS = (show) => `<c:showLegendKey val="0"/><c:showVal val="${show ? 1 : 0}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>`;

  /* Totals: the line that carries them has no line and no markers, and no legend entry */
  function fixTotals(xml, index, rot) {
    let k = 0;
    xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      if (k++ !== index) return ser;
      ser = ser.replace(/(<\/c:tx>)\s*<c:spPr>[\s\S]*?<\/c:spPr>/, '$1<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>');
      ser = ser.replace(/<c:marker>[\s\S]*?<\/c:marker>/, '<c:marker><c:symbol val="none"/></c:marker>');
      if (!/<c:marker>/.test(ser)) ser = ser.replace(/(<c:spPr><a:ln><a:noFill\/><\/a:ln><\/c:spPr>)/, '$1<c:marker><c:symbol val="none"/></c:marker>');
      ser = ser.replace(/(<c:dLbls>[\s\S]*?)<c:dLblPos val="[a-zA-Z]+"\/>/, '$1<c:dLblPos val="t"/>');
      // totals in bold (Imran, 14 Dec), so they stand apart from the segments' own labels
      ser = ser.replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/, (d) => d.replace(/<a:defRPr b="0"/g, '<a:defRPr b="1"').replace(/<a:defRPr(?![^>]*\bb=)/g, '<a:defRPr b="1"'));
      // turned to read upwards, every label of the series and its own labels alike
      if (rot) ser = ser.replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/, (d) => d.replace(/<a:bodyPr[^>]*?\/>/g, '<a:bodyPr rot="-5400000" vert="horz"/>'));
      return ser;
    });
    return xml.replace(/(<c:legend>\s*<c:legendPos val="[a-z]+"\/>)/, `$1<c:legendEntry><c:idx val="${index}"/><c:delete val="1"/></c:legendEntry>`);
  }

  // sideways totals: the hidden bar shows only its label, bold, at its base (just past the end of the visible stack); no legend entry
  function fixTotalsBar(xml, index) {
    let k = 0;
    xml = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      if (k++ !== index) return ser;
      ser = ser.replace(/<c:dPt>[\s\S]*?<\/c:dPt>/g, '');
      ser = ser.replace(/(<\/c:tx>)\s*<c:spPr>[\s\S]*?<\/c:spPr>/, '$1<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>');
      ser = ser.replace(/<c:dLblPos val="[a-zA-Z]+"\/>/g, '<c:dLblPos val="inBase"/>');
      ser = ser.replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/, (d) => d.replace(/<a:defRPr b="0"/g, '<a:defRPr b="1"').replace(/<a:defRPr(?![^>]*\bb=)/g, '<a:defRPr b="1"').replace(/<c:showVal val="0"\/>/g, '<c:showVal val="1"/>'));
      return ser;
    });
    return xml.replace(/(<c:legend>\s*<c:legendPos val="[a-z]+"\/>)/, `$1<c:legendEntry><c:idx val="${index}"/><c:delete val="1"/></c:legendEntry>`);
  }

  /* Waterfall: hide the base series, colour every bar by its kind with a white outline, and label each bar with its own number */
  function fixWaterfall(xml, wf) {
    let k = 0;
    return xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      const which = k++;
      ser = ser.replace(/<c:dPt>[\s\S]*?<\/c:dPt>/g, '');
      const spEnd = ser.indexOf('</c:spPr>');
      const spStart = ser.indexOf('<c:spPr>');
      if (which === 0) {
        ser = ser.slice(0, spStart) + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + ser.slice(spEnd + 9);
      } else {
        const dpts = wf.colours.map((c, i) => `<c:dPt><c:idx val="${i}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill>${OUTLINE()}</c:spPr></c:dPt>`).join('');
        ser = ser.replace('<c:dLbls>', dpts + '<c:dLbls>');
      }
      // labels: only on the visible bar series, one per bar
      const show = which === 1 && wf.labels;
      ser = ser.replace(/<c:dLbls>([\s\S]*?)<\/c:dLbls>/, (all, inner) => {
        inner = inner.replace(/<c:showVal val="[01]"\/>/, `<c:showVal val="${show ? 1 : 0}"/>`);
        if (!show) return '<c:dLbls>' + inner + '</c:dLbls>';
        const per = wf.points.map((pt, i) => {
          const run = (x) => `<a:r><a:rPr lang="en-GB" ${runProps(pt.colour)}</a:rPr><a:t>${xmlEsc(x)}</a:t></a:r>`;
          const para = (x) => `<a:p><a:pPr><a:defRPr ${runProps(pt.colour)}</a:defRPr></a:pPr>${run(x)}</a:p>`;   // one paragraph per line
          const tx = pt.text != null ? `<c:tx><c:rich><a:bodyPr/><a:lstStyle/>${String(pt.text).split('\n').map(para).join('')}</c:rich></c:tx>` : '';
          const txPr = pt.text != null ? '' : `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr ${runProps(pt.colour)}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>`;
          return `<c:dLbl><c:idx val="${i}"/>${tx}<c:numFmt formatCode="${xmlEsc(pt.fmt)}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:dLblPos val="ctr"/>${FLAGS(true)}</c:dLbl>`;
        }).join('');
        return '<c:dLbls>' + per + inner + '</c:dLbls>';
      });
      return ser;
    });
  }

  /* ---------- Copy: a compact payload for Slide Tidy's "Paste chart", and the table as text ----------
     One line per record, fields split by tabs. Values use '.' for decimals and nothing else, so VBA's Val reads them. */
  function chartSpec(t, type, s) {
    s = withAxis(t, type, s);
    const m = model(t, type, s), pct = t.pct, nSer = m.series.length;
    const fmt = formatCode(s, pct);
    const plan = labelPlan(m, type, s, t), pos = labelPos(type, s);
    const stackedish = type === 'stacked' || type === 'stacked100';
    // the kind Paste chart builds: sideways stacks, pie and 100% areas have names of their own (version 6)
    const kind = type === 'doughnut' && s.pie ? 'pie' : type === 'area' && s.area100 ? 'area100' : horizOf(type, s) && type !== 'bar' ? type + 'bar' : type;
    const spec = {
      kind, title: String(s.title || '').trim(), width: s.width || 16, height: s.height || 9,
      legend: !!(s.legend && (type === 'doughnut' || nSer > 1)), legendPos: legendPosOf(s, type),
      source: sourceText(s), totals: null,
      axis: !!s.axis, gridlines: !!s.gridlines, valFmt: (type === 'stacked100' || (type === 'area' && s.area100)) && !pct ? '0%' : fmt,
      gap: gapOf(s),
      overlap: type === 'waterfall' || stackedish || m.stackBars ? 100 : -10, reverseCats: horizOf(type, s), comboStack: !!m.stackBars,
      categories: m.categories.map(String), series: [], points: [], scales: null, hole: type === 'doughnut' ? (s.pie ? 0 : 60) : 0, pie: type === 'doughnut' && !!s.pie,
      highlight: s.highlight3 && s.box ? s.box : null, plot: s.highlight3 && s.box && s.plotLayout && type !== 'doughnut' ? s.plotLayout : null,
      panel: panelOf(s), axes: [], skip: 0, catLabels: true,
      markers: type === 'line' || (type === 'combo' && m.combo && m.combo.some((c) => c.kind === 'line')) ? markerOf(s) : null,
      lineWeight: lineWeightOf(s), ends: null
    };
    if (type === 'bubble') { spec.legend = false; return spec; }
    // names at the ends of the lines: the plot is pinned to leave room, and each name's colour travels
    if (type === 'line' && spec.legend && spec.legendPos === 'ends') {
      spec.ends = m.colours.list.slice(0, nSer).map(endInk);
      const ap0 = axisPlan(t, type, s, m);
      spec.plot = spec.plot || plotFrame(t, type, s, m, ap0.y1.max);
      spec.endsDy = ap0.y1.min != null && ap0.y1.max != null ? endSpread(m, s, spec.plot, ap0.y1.min, ap0.y1.max).map((e) => e.dy) : null;
      if (spec.endsDy && spec.endsDy.every((d) => Math.abs(d) < 1e-4)) spec.endsDy = null;
    }
    const ap = axisPlan(t, type, s, m);
    if (spec.valFmt === fmt) spec.valFmt = valueAxisFormat(s, pct, ap.y1.major, m, type);
    // labels moved outside their segments: the plot is pinned where the preview drew it, and each shift travels as a fraction of the chart
    if (Array.isArray(s.labelMoves) && s.labelMoves.length && String(s.smallLabels) === 'out' && (type === 'stacked' || type === 'stacked100')) {
      spec.moves = s.labelMoves.map((q) => ({ series: q.si + 1, cat: q.ci + 1, dx: q.dx, dy: q.dy }));
      if (s.plotLayout && !spec.plot) spec.plot = s.plotLayout;
    }
    // notes: the plot is pinned where the preview drew it (the axis is pinned too), and each note goes in cm from the chart's top-left
    if (Array.isArray(s.notePlaces) && s.notePlaces.length) {
      if (s.plotLayout && !spec.plot) spec.plot = s.plotLayout;
      const W = spec.width, H = spec.height;
      spec.notes = s.notePlaces.map((n) => ({ text: n.text, bold: !!n.bold, line: !!n.line, ax: n.ax * W, ay: n.ay * H, ex: n.ex * W, ey: n.ey * H, nx: n.nx * W, ny: n.ny * H, w: n.w * W + 0.15, h: n.h * H }));
    }
    if (type === 'scatter') {
      // X then Y as two series; each dot's colour and its name as a point record; both axes fixed by the shared rule, with titles
      const xs = m.series[0], ys = m.series[1] || m.series[0], cols = m.colours.list, ok = xs.values.map((v, i) => v != null && ys.values[i] != null);
      const rx = scatterRange(xs.values.filter((v, i) => ok[i])), ry = scatterRange(ys.values.filter((v, i) => ok[i]));
      spec.series.push({ name: xs.name, colour: cols[0] || MUTED, axis: 1, chart: 'x', label: false, pos: 'r', labelColour: STYLE.text, fmt: formatCode(s, xs.pct), noFill: false, values: xs.values.slice() });
      spec.series.push({ name: ys.name, colour: cols[0] || MUTED, axis: 1, chart: 'scatter', label: !!s.labels, pos, labelColour: STYLE.text, fmt: formatCode(s, ys.pct), noFill: false, values: ys.values.slice() });
      m.categories.forEach((c, j) => spec.points.push({ series: 1, cat: j + 1, fill: cols[j] || cols[0], label: !!s.labels && ok[j], labelColour: STYLE.text, fmt: '', text: String(c) }));
      spec.valFmt = formatCode(plainOf(s), ys.pct);
      spec.axes.push({ group: 1, min: ry[0], max: ry[1], major: ry[2] });
      spec.xaxis = { min: rx[0], max: rx[1], major: rx[2], fmt: formatCode(plainOf(s), xs.pct) };
      spec.titles = [xs.name, ys.name];
      spec.legend = false;
      return spec;
    }
    if (type !== 'doughnut') {
      spec.axes.push(Object.assign({ group: 1 }, ap.y1));
      if (ap.y2) spec.axes.push(Object.assign({ group: 2 }, ap.y2));
      spec.skip = ap.skip; spec.catLabels = ap.catLabels; spec.catRot = horizOf(type, s) ? 0 : ap.catRot || 0;
    }
    // the CAGR arrow: the plot is pinned so the arrow, drawn as slide shapes, lands on the bars. Geometry in cm from the chart's top-left
    if (ap.cagr && ap.cagr.mode === 'segments') {
      const L = spec.plot || s.plotLayout || plotFrame(t, type, s, m, ap.y1.max);
      spec.plot = L;
      spec.overlay = segOverlay(ap.cagr, m, L, ap, spec.width, spec.height);
    }
    if (ap.cagr && cagrArrows(ap.cagr).length) {
      const W = spec.width, H = spec.height, L = spec.plot || s.plotLayout || plotFrame(t, type, s, m, ap.y1.max);
      spec.plot = L;
      const gs = cagrGeoms(ap.cagr, { l: L.x * W, t: L.y * H, w: L.w * W, h: L.h * H }, ap.y1.min, ap.y1.max, STYLE.size / 72 * 2.54);
      const one = (g) => ({ label: g.label, x0: g.x0, x1: g.x1, y0: g.y0, y1: g.y1, lev: g.lev, lx: g.lx, ly: g.ly, lw: g.lw, lh: g.lh });
      spec.cagrs = gs.map(one); spec.cagr = spec.cagrs[0];
    }
    const serFmt = (x) => ((type === 'stacked100' || (type === 'area' && s.area100)) && !pct ? fmt : formatCode(s, x.pct));
    if (type === 'waterfall') {
      const parts = waterfallParts(m.steps), name = m.series[0].name, cols = m.colours.list;
      spec.series.push({ name: 'Base (hidden)', colour: MUTED, axis: 1, chart: 'bar', label: false, pos: 'ctr', labelColour: STYLE.text, fmt, noFill: true, values: parts.map((p) => p.base) });
      spec.series.push({ name, colour: cols[0], axis: 1, chart: 'bar', label: !!s.labels, pos: 'ctr', labelColour: STYLE.text, fmt, noFill: false, values: parts.map((p) => p.bar) });
      spec.series.push({ name: name + ' (below zero)', colour: cols[0], axis: 1, chart: 'bar', label: false, pos: 'ctr', labelColour: STYLE.text, fmt, noFill: false, values: parts.map((p) => p.below) });
      const L = wfLabels(m, s, pct);
      m.steps.forEach((st, i) => {
        const p = parts[i], seg = p.bar;
        const flip = !p.crosses && seg !== 0 && Math.sign(seg) !== Math.sign(st.value || seg);
        const lc = wfInk(cols[i]);
        spec.points.push({ series: 2, cat: i + 1, fill: cols[i], label: !!s.labels, labelColour: lc, fmt: flip ? flippedFormat(s, pct) : fmt, text: L[i] ? L[i].one : p.crosses ? formatValue(st.value, s, pct) : '' });
        spec.points.push({ series: 3, cat: i + 1, fill: cols[i], label: false, labelColour: lc, fmt, text: '' });
      });
      return spec;
    }
    const cols = m.colours.list;
    m.series.forEach((x, i) => {
      const cbi = m.combo && m.combo[i];
      const isLine = type === 'line' || !!(cbi && cbi.kind === 'line');
      const own = cols[m.colours.perPoint ? 0 : i] || MUTED;
      const inside = !isLine && type !== 'doughnut' && type !== 'area' && (type !== 'combo' || m.stackBars) && pos !== 'outEnd';
      spec.series.push({ name: x.name, colour: type === 'doughnut' ? MUTED : own, axis: cbi ? cbi.axis : 1, chart: isLine ? 'line' : 'bar',
        label: seriesLabelOn(s, x.name) && !(m.totalsOnly && !isLine) && !(type === 'area' && !s.labels), pos: type === 'combo' ? (isLine ? 't' : m.stackBars ? 'ctr' : 'outEnd') : type === 'doughnut' || type === 'area' ? 'ctr' : pos,
        labelColour: inside && !m.colours.perPoint ? labelOn(own) : STYLE.text, fmt: serFmt(x), noFill: false, values: x.values.slice() });
    });
    // totals above the stacks travel as their own record, after the series
    spec.totRot = !!(m.totals && s.totRot && !horizOf(type, s));
    if (m.totals) spec.totals = { fmt: serFmt(m.series[m.combo ? m.combo.findIndex((c) => c.kind === 'bar') : 0]), values: m.totals.slice() };
    if (type === 'doughnut') {
      const sum = m.series[0].values.reduce((a, v) => a + (v || 0), 0);
      const sumsTo100 = Math.abs(sum - (pct ? 1 : 100)) < (pct ? 0.03 : 3);
      spec.series[0].fmt = sumsTo100 ? fmt : '0%';
      spec.percentLabels = !sumsTo100;
      m.categories.forEach((c, j) => spec.points.push({ series: 1, cat: j + 1, fill: cols[j], label: plan[0][j], labelColour: labelOn(cols[j]), fmt: '', text: '' }));
    } else {
      m.series.forEach((x, i) => m.categories.forEach((c, j) => {
        const per = m.colours.perPoint && i === 0;
        if (per || (spec.series[i].label && !plan[i][j])) {
          const fill = per ? cols[j] : '';
          const inside = type !== 'line' && pos !== 'outEnd';
          spec.points.push({ series: i + 1, cat: j + 1, fill, label: plan[i][j], labelColour: per && inside ? labelOn(cols[j]) : '', fmt: '', text: '' });
        }
      }));
    }
    return spec;
  }

  const PAYLOAD_TAG = 'CHARTPICKER';
  const clean1 = (v) => String(v == null ? '' : v).replace(/[\t\r\n]+/g, ' ').trim();
  const num1 = (v) => (v == null || !isFinite(v) ? '' : String(Math.round(v * 1e9) / 1e9));
  const flag = (b) => (b ? '1' : '0');
  function payload(t, type, s) {
    if (type === 'bubble') return null;   // Paste chart doesn't draw bubbles yet: the picture and the .pptx carry them
    const sp = chartSpec(t, type, s), L = [];
    const r4 = (v) => String(Math.round(v * 1e4) / 1e4);
    // the lowest version that draws it right: 2 for totals, 3 for the CAGR arrow, 4 for any line (its markers)
    const v6 = /^(pie|area|area100|scatter|stackedbar|stacked100bar)$/.test(sp.kind) || !!(sp.notes && sp.notes.length);
    L.push([PAYLOAD_TAG, v6 ? '6' : sp.overlay || sp.endsDy ? '5' : sp.markers ? '4' : sp.cagr ? '3' : sp.totals ? '2' : '1'].join('\t'));
    L.push(['chart', sp.kind, clean1(sp.title), sp.width, sp.height, flag(sp.legend), sp.legendPos, flag(sp.axis), flag(sp.gridlines),
      sp.gap, sp.overlap, flag(sp.reverseCats), clean1(sp.valFmt), sp.hole, flag(sp.percentLabels), flag(sp.comboStack)].join('\t'));
    L.push(['cats'].concat(sp.categories.map(clean1)).join('\t'));
    sp.series.forEach((x) => L.push(['series', clean1(x.name), x.colour, x.axis, x.chart, flag(x.label), x.pos, x.labelColour, clean1(x.fmt), flag(x.noFill)]
      .concat(x.values.map(num1)).join('\t')));
    if (sp.totals) L.push(['totals', clean1(sp.totals.fmt)].concat(sp.totals.values.map(num1)).join('\t'));
    // totals turned to read upwards (18 Dec); a Paste chart from before then leaves them flat
    if (sp.totals && sp.totRot) L.push('totrot\t1');
    // labels moved outside (18 Dec): series, category, then the shift from the label's centred place as fractions of the chart's width and height
    (sp.moves || []).forEach((q) => L.push(['lblmove', q.series, q.cat, String(Math.round(q.dx * 1e5) / 1e5), String(Math.round(q.dy * 1e5) / 1e5)].join('\t')));
    if (sp.source) L.push(['source', clean1(sp.source)].join('\t'));
    sp.points.forEach((p) => L.push(['point', p.series, p.cat, p.fill, flag(p.label), p.labelColour, clean1(p.fmt), clean1(p.text)].join('\t')));
    sp.axes.forEach((a) => L.push(['axis', a.group, num1(a.min), num1(a.max), num1(a.major)].join('\t')));
    if (sp.skip || !sp.catLabels || sp.catRot) L.push(['cataxis', sp.skip || 0, flag(sp.catLabels), sp.catRot || 0].join('\t'));
    if (sp.panel) L.push(['panel', r4(sp.panel.x), r4(sp.panel.y), r4(sp.panel.w), r4(sp.panel.h)].join('\t'));
    if (sp.highlight) L.push(['highlight', r4(sp.highlight.x), r4(sp.highlight.y), r4(sp.highlight.w), r4(sp.highlight.h)].join('\t'));
    if (sp.plot) L.push(['plot', r4(sp.plot.x), r4(sp.plot.y), r4(sp.plot.w), r4(sp.plot.h)].join('\t'));
    // markers: style, size, outline weight (the line's own), fill, then the line weight
    if (sp.ends) L.push(['ends'].concat(sp.ends).join('\t'));
    // how far each end name moves, as a fraction of the chart's height (down is positive)
    if (sp.endsDy) L.push(['endsdy'].concat(sp.endsDy.map(r4)).join('\t'));
    // shapes over the chart in cm from its top-left: hairlines (x1 y1 x2 y2 colour pt) and text blocks (x y w h, then per paragraph its runs as text and bold)
    if (sp.overlay) {
      sp.overlay.lines.forEach((l) => L.push(['ovline', r4(l.x1), r4(l.y1), r4(l.x2), r4(l.y2), SEG_LINE.color, SEG_LINE.pt].join('\t')));
      sp.overlay.texts.forEach((b) => L.push(['ovtext', r4(b.x), r4(b.y), r4(b.w), r4(b.h), b.paras.length].concat(...b.paras.map((pa) => [pa.length].concat(...pa.map((r) => [clean1(r[0]), flag(r[1])])))).join('\t')));
    }
    if (sp.markers) L.push(['markers', sp.markers, MARKER.size, sp.lineWeight, MARKER.fill, sp.lineWeight].join('\t'));
    // the overall arrows: cagr, then cagr2 to cagr5 for more periods
    (sp.cagrs || []).forEach((c, j) => { L.push([j ? 'cagr' + (j + 1) : 'cagr', clean1(c.label)].concat([c.x0, c.x1, c.y0, c.y1, c.lev, c.lx, c.ly, c.lw, c.lh].map(r4)).join('\t')); });
    // version 6: a scatter's X axis (min, max, step, number format) and both axis titles
    if (sp.xaxis) L.push(['xaxis', num1(sp.xaxis.min), num1(sp.xaxis.max), num1(sp.xaxis.major), clean1(sp.xaxis.fmt)].join('\t'));
    if (sp.titles) L.push(['titles', clean1(sp.titles[0]), clean1(sp.titles[1])].join('\t'));
    // version 6: notes, in cm from the chart's top-left: text, bold, whether it has a line, the line's two ends, the box's centre and size
    (sp.notes || []).forEach((n) => L.push(['note', clean1(n.text), flag(n.bold), flag(n.line)].concat([n.ax, n.ay, n.ex, n.ey, n.nx, n.ny, n.w, n.h].map(r4)).join('\t')));
    L.push('end');
    return L.join('\r\n');
  }
  // reads a payload back (mirrors the VBA reader; used by the tests)
  function readPayload(txt) {
    const lines = String(txt).split(/\r?\n/).map((l) => l.split('\t'));
    if (!lines.length || lines[0][0] !== PAYLOAD_TAG) return null;
    const out = { series: [], points: [], axes: [], skip: 0, catLabels: true };
    for (const f of lines) {
      if (f[0] === 'chart') Object.assign(out, { kind: f[1], title: f[2], width: +f[3], height: +f[4], legend: f[5] === '1', legendPos: f[6], axis: f[7] === '1', gridlines: f[8] === '1', gap: +f[9], overlap: +f[10], reverseCats: f[11] === '1', valFmt: f[12], hole: +f[13], percentLabels: f[14] === '1', comboStack: f[15] === '1' });
      else if (f[0] === 'cats') out.categories = f.slice(1);
      else if (f[0] === 'totals') out.totals = { fmt: f[1], values: f.slice(2).map((v) => (v === '' ? null : parseFloat(v))) };
      else if (f[0] === 'source') out.source = f[1] || '';
      else if (f[0] === 'series') out.series.push({ name: f[1], colour: f[2], axis: +f[3], chart: f[4], label: f[5] === '1', pos: f[6], labelColour: f[7], fmt: f[8], noFill: f[9] === '1', values: f.slice(10).map((v) => (v === '' ? null : parseFloat(v))) });
      else if (f[0] === 'point') out.points.push({ series: +f[1], cat: +f[2], fill: f[3], label: f[4] === '1', labelColour: f[5], fmt: f[6], text: f[7] || '' });
      else if (f[0] === 'axis') out.axes.push({ group: +f[1], min: f[2] === '' ? null : parseFloat(f[2]), max: f[3] === '' ? null : parseFloat(f[3]), major: f[4] === '' ? null : parseFloat(f[4]) });
      else if (f[0] === 'cataxis') Object.assign(out, { skip: +f[1] || 0, catLabels: f[2] !== '0', catRot: +f[3] || 0 });
      else if (f[0] === 'panel') out.panel = { x: +f[1], y: +f[2], w: +f[3], h: +f[4] };
      else if (f[0] === 'highlight') out.highlight = { x: +f[1], y: +f[2], w: +f[3], h: +f[4] };
      else if (f[0] === 'plot') out.plot = { x: +f[1], y: +f[2], w: +f[3], h: +f[4] };
      else if (f[0] === 'ends') out.ends = f.slice(1);
      else if (f[0] === 'endsdy') out.endsDy = f.slice(1).map(Number);
      else if (f[0] === 'ovline') (out.ovLines = out.ovLines || []).push({ x1: +f[1], y1: +f[2], x2: +f[3], y2: +f[4], colour: f[5], pt: +f[6] });
      else if (f[0] === 'ovtext') {
        const b = { x: +f[1], y: +f[2], w: +f[3], h: +f[4], paras: [] }; let k = 6;
        for (let pi = 0; pi < +f[5]; pi++) { const n = +f[k++], pa = []; for (let ri = 0; ri < n; ri++) { pa.push([f[k], f[k + 1] === '1']); k += 2; } b.paras.push(pa); }
        (out.ovTexts = out.ovTexts || []).push(b);
      }
      else if (f[0] === 'markers') out.markers = { style: f[1], size: +f[2], pt: +f[3], fill: f[4], lineWeight: +f[5] || 1.5 };
      else if (f[0] === 'totrot') out.totRot = f[1] === '1';
      else if (f[0] === 'lblmove') (out.moves = out.moves || []).push({ series: +f[1], cat: +f[2], dx: +f[3], dy: +f[4] });
      else if (f[0] === 'xaxis') out.xaxis = { min: +f[1], max: +f[2], major: +f[3], fmt: f[4] };
      else if (f[0] === 'titles') out.titles = [f[1], f[2]];
      else if (f[0] === 'note') { const k = ['ax', 'ay', 'ex', 'ey', 'nx', 'ny', 'w', 'h'], o = { text: f[1], bold: f[2] === '1', line: f[3] === '1' }; k.forEach((n, i) => { o[n] = +f[4 + i]; }); (out.notes = out.notes || []).push(o); }
      else if (/^cagr[2-5]?$/.test(f[0])) { const k = ['x0', 'x1', 'y0', 'y1', 'lev', 'lx', 'ly', 'lw', 'lh'], o = out[f[0]] = { label: f[1] }; k.forEach((n, i) => { o[n] = +f[2 + i]; }); (out.cagrs = out.cagrs || []).push(o); }
    }
    return out;
  }
  // the cleaned table as tab-separated text, for pasting into Excel
  function tsv(t) {
    const rows = [[t.transposed ? '' : ''].concat(t.series.map((x) => clean1(x.name)))];
    t.categories.forEach((c, i) => rows.push([clean1(c)].concat(t.series.map((x) => num1(x.values[i])))));
    return rows.map((r) => r.join('\t')).join('\r\n');
  }

  // Build the deck as a JSZip with the chart XML already fixed
  async function pptxZip(PptxGenJS, JSZip, t, type, s) {
    const { pres, fix } = buildPptx(PptxGenJS, t, type, s);
    const raw = await pres.write({ outputType: 'arraybuffer' });
    const zip = await JSZip.loadAsync(raw);
    const names = Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    for (const n of names) zip.file(n, fixChartXml(await zip.file(n).async('string'), fix));
    // a bubble chart's workbook: the measures' own names on top, and each bubble's name in a column beside its numbers
    if (type === 'bubble') {
      const P = bubbleParts(model(t, type, withAxis(t, type, s))), names = t.categories.filter((_, i) => P.ok[i]);
      for (const n of Object.keys(zip.files).filter((x) => /^ppt\/embeddings\/[^/]+\.xlsx$/.test(x))) {
        const wb = await JSZip.loadAsync(await zip.file(n).async('uint8array'));
        const sst = wb.file('xl/sharedStrings.xml'), sh = wb.file('xl/worksheets/sheet1.xml');
        if (!sst || !sh) continue;
        wb.file('xl/sharedStrings.xml', (await sst.async('string')).replace('<t>X-Axis</t>', `<t>${xmlEsc(P.xs.name)}</t>`).replace('<t>Size1</t>', `<t>${xmlEsc(P.zs.name)}</t>`));
        const cell = (r, v) => `<c r="D${r}" t="inlineStr"><is><t>${xmlEsc(v)}</t></is></c>`;
        let x = await sh.async('string');
        x = x.replace(/<row r="(\d+)"([^>]*)>([\s\S]*?)<\/row>/g, (all, r, at, body) => { const k = +r; const v = k === 1 ? 'Name' : names[k - 2]; return v == null ? all : `<row r="${r}"${at.replace(/spans="1:3"/, 'spans="1:4"')}>${body}${cell(k, v)}</row>`; });
        x = x.replace(/<dimension ref="A1:C(\d+)"\/>/, '<dimension ref="A1:D$1"/>');
        wb.file('xl/worksheets/sheet1.xml', x);
        zip.file(n, await wb.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
      }
    }
    // the highlight box's dots are round, like PowerPoint's Round Dot (Cherry Box)
    if (s.highlight3 && s.box) {
      for (const n of Object.keys(zip.files).filter((x) => /^ppt\/slides\/slide\d+\.xml$/.test(x))) {
        const x = await zip.file(n).async('string');
        zip.file(n, x.replace(/<a:ln w="(\d+)"([^>]*)>(\s*<a:solidFill>\s*<a:srgbClr val="FF0000")/g, (all, w, rest, tail) => `<a:ln w="${w}"${rest.replace(/\s*cap="[a-z]+"/, '')} cap="rnd">${tail}`));
      }
    }
    return zip;
  }
  // Build the file: returns a Promise of an ArrayBuffer (browser) or Buffer (node: pass outputType)
  async function exportPptx(PptxGenJS, JSZip, t, type, s, outputType) {
    const zip = await pptxZip(PptxGenJS, JSZip, t, type, s);
    return zip.generateAsync({ type: outputType || 'arraybuffer', compression: 'DEFLATE' });
  }

  /* Excel: the same native chart, in the workbook that holds its data, with the cleaned table beside it.
     It reuses the chart PowerPoint gets, so both files match. */
  async function exportXlsx(PptxGenJS, JSZip, t, type, s, outputType) {
    s = withAxis(t, type, s);
    const deck = await pptxZip(PptxGenJS, JSZip, t, type, s);
    const chartName = Object.keys(deck.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    let chart = await deck.file(chartName).async('string');
    const rels = await deck.file(chartName.replace('charts/', 'charts/_rels/') + '.rels').async('string');
    const target = rels.match(/Target="\.\.\/embeddings\/([^"]+)"/)[1];
    const wb = await JSZip.loadAsync(await deck.file('ppt/embeddings/' + target).async('arraybuffer'));
    const SHEET = 'Chart';
    chart = chart.replace(/<c:externalData[\s\S]*?<\/c:externalData>|<c:externalData[^>]*\/>/, '').replace(/Sheet1!/g, SHEET + '!');
    // drop axis ids that point at no axis (Excel and other readers are stricter than PowerPoint)
    const axes = new Set([...chart.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"\/>/g)].map((m) => m[1]));
    chart = chart.replace(/<c:axId val="(\d+)"\/>/g, (all, id) => (axes.has(id) ? all : ''));
    wb.file('xl/charts/chart1.xml', chart);
    // sheet: rename, set column widths, keep the table
    let book = await wb.file('xl/workbook.xml').async('string');
    book = book.replace('<sheet name="Sheet1"', `<sheet name="${SHEET}"`);
    wb.file('xl/workbook.xml', book);
    for (const n of Object.keys(wb.files).filter((x) => /^xl\/tables\/table\d+\.xml$/.test(x))) {
      wb.file(n, (await wb.file(n).async('string')).replace(/Sheet1!/g, SHEET + '!'));
    }
    let sheet = await wb.file('xl/worksheets/sheet1.xml').async('string');
    const nCols = (sheet.match(/<dimension ref="A1:([A-Z]+)\d+"/) || [, 'B'])[1];
    const colCount = nCols.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
    const firstW = Math.min(40, Math.max(12, ...t.categories.map((c) => String(c).length + 2)));
    const colsXml = `<cols><col min="1" max="1" width="${firstW}" customWidth="1"/>${colCount > 1 ? `<col min="2" max="${colCount}" width="16" customWidth="1"/>` : ''}</cols>`;
    sheet = sheet.replace(/<cols>[\s\S]*?<\/cols>/, '').replace(/(<sheetFormatPr[^>]*\/>)/, '$1' + colsXml);
    const px = (w) => Math.floor(w * 7 + 5);
    let x0 = (px(firstW) + px(16) * (colCount - 1) + 24) * 9525, y0 = 20 * 9525;
    const EMU = 360000, cx = Math.round((s.width || 16) * EMU), cy = Math.round((s.height || 9) * EMU);
    const pnx = panelOf(s);
    if (pnx) { x0 += Math.max(0, -pnx.x) * cx; y0 += Math.max(0, -pnx.y) * cy; }
    const drawingRel = '<drawing r:id="rIdChart1"/>';
    sheet = /<tableParts/.test(sheet) ? sheet.replace(/<tableParts/, drawingRel + '<tableParts') : sheet.replace('</worksheet>', drawingRel + '</worksheet>');
    // house font, and each column's number format taken from its series' labels in the chart
    const colFmt = {}, codes = [];
    for (const m of chart.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
      const col = (m[1].match(/<c:tx>[\s\S]*?\$([A-Z]+)\$1/) || [])[1];
      const code = (m[1].match(/<c:numFmt formatCode="([^"]*)"/) || [])[1];
      if (col && code && !colFmt[col]) { if (!codes.includes(code)) codes.push(code); colFmt[col] = codes.indexOf(code); }
    }
    if (type === 'bubble') {
      const P = bubbleParts(model(t, type, s));
      [['A', P.xs.pct], ['B', P.ys.pct], ['C', P.zs.pct, 0]].forEach(([c, pc, d]) => { const code = xmlEsc(formatCode(Object.assign({}, plainOf(s), d != null ? { decimals: d } : {}), pc)); if (!codes.includes(code)) codes.push(code); colFmt[c] = codes.indexOf(code); });
    }
    if (!codes.length) codes.push(xmlEsc(formatCode(s)));
    const numFmts = codes.map((c, i) => `<numFmt numFmtId="${164 + i}" formatCode="${c}"/>`).join('');
    const xfs = codes.map((c, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('');
    wb.file('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${codes.length}">${numFmts}</numFmts><fonts count="2"><font><sz val="10"/><color rgb="FF000000"/><name val="${STYLE.font}"/></font><font><b/><sz val="10"/><color rgb="FF000000"/><name val="${STYLE.font}"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${2 + codes.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>${xfs}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleLight1" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`);
    sheet = sheet.replace(/<c r="([A-Z]+)(\d+)"([^>]*?)(\/?)>/g, (all, col, row, rest, close) => {
      rest = rest.replace(/\s*s="\d+"/, '');
      const st = row === '1' ? 1 : (/t="s"/.test(rest) ? 0 : 2 + (colFmt[col] || 0));
      return `<c r="${col}${row}"${rest}${st ? ` s="${st}"` : ''}${close}>`;
    });
    wb.file('xl/worksheets/sheet1.xml', sheet);
    const sRelsName = 'xl/worksheets/_rels/sheet1.xml.rels';
    let sRels = wb.file(sRelsName) ? await wb.file(sRelsName).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    sRels = sRels.replace('</Relationships>', '<Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
    wb.file(sRelsName, sRels);
    // drawing: optional highlight layers underneath, then the chart
    const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const anchor = (x, y, w, h, inner) => `<xdr:absoluteAnchor><xdr:pos x="${Math.round(x)}" y="${Math.round(y)}"/><xdr:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/>${inner}<xdr:clientData/></xdr:absoluteAnchor>`;
    const rect = (id, name, x, y, w, h, fill, line) => anchor(x, y, w, h, `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>${line}</xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></xdr:txBody></xdr:sp>`);
    let shapes = '';
    if (pnx) {
      const b = s.box;
      shapes += rect(2, 'Highlight panel', x0 + pnx.x * cx, y0 + pnx.y * cy, pnx.w * cx, pnx.h * cy, HIGHLIGHT.panel, '<a:ln><a:noFill/></a:ln>');
      if (b) shapes += rect(3, 'Highlight box', x0 + b.x * cx, y0 + b.y * cy, b.w * cx, b.h * cy, HIGHLIGHT.boxFill,
        `<a:ln w="${Math.round(HIGHLIGHT.linePt * 12700)}" cap="rnd"><a:solidFill><a:srgbClr val="${HIGHLIGHT.line}"/></a:solidFill><a:prstDash val="sysDot"/></a:ln>`);
    }
    const frame = anchor(x0, y0, cx, cy, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>`);
    const srcText = sourceText(s);
    const srcBox = srcText ? anchor(x0, y0 + cy + 0.1 * EMU, cx, 0.6 * EMU, `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="5" name="Source"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${Math.round(x0)}" y="${Math.round(y0 + cy + 0.1 * EMU)}"/><a:ext cx="${cx}" cy="${Math.round(0.6 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB" sz="900" i="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Roboto"/><a:cs typeface="Roboto"/></a:rPr><a:t>${xmlEsc(srcText)}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`) : '';
    // segment CAGRs: the same hairlines and text blocks as on the slide, over the chart
    let over = '';
    const sp = chartSpec(t, type, s);
    if (sp.overlay) {
      let id = 10;
      const E = (v) => Math.round(v * EMU);
      sp.overlay.lines.forEach((l) => { const x = x0 + E(l.x1), y = y0 + E(Math.min(l.y1, l.y2)), w = E(l.x2 - l.x1), h = E(Math.abs(l.y2 - l.y1));
        over += anchor(x, y, w, h, `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id++}" name="CAGR line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm${l.y2 < l.y1 ? ' flipV="1"' : ''}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${Math.round(SEG_LINE.pt * 12700)}"><a:solidFill><a:srgbClr val="${SEG_LINE.color}"/></a:solidFill></a:ln></xdr:spPr></xdr:cxnSp>`); });
      sp.overlay.texts.forEach((b) => { const x = x0 + E(b.x), y = y0 + E(b.y), w = E(b.w), h = E(b.h);
        const paras = b.paras.map((pa) => `<a:p>${pa.map((r) => `<a:r><a:rPr lang="en-GB" sz="${STYLE.size * 100}" b="${r[1] ? 1 : 0}"><a:solidFill><a:srgbClr val="${STYLE.text}"/></a:solidFill><a:latin typeface="${STYLE.font}"/><a:cs typeface="${STYLE.font}"/></a:rPr><a:t>${xmlEsc(r[0])}</a:t></a:r>`).join('')}</a:p>`).join('');
        over += anchor(x, y, w, h, `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id++}" name="CAGR text"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/><a:lstStyle/>${paras}</xdr:txBody></xdr:sp>`); });
    }
    wb.file('xl/drawings/drawing1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ${A}>${shapes}${frame}${over}${srcBox}</xdr:wsDr>`);
    wb.file('xl/drawings/_rels/drawing1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>');
    let ct = await wb.file('[Content_Types].xml').async('string');
    // a waterfall's chart sheet holds helper columns, so the cleaned table also goes on its own sheet
    if (type === 'waterfall') {
      const cell = (r, c, v, st) => typeof v === 'number' && isFinite(v)
        ? `<c r="${String.fromCharCode(65 + c)}${r}" s="${st}"><v>${v}</v></c>`
        : `<c r="${String.fromCharCode(65 + c)}${r}" t="inlineStr" s="${st}"><is><t>${xmlEsc(v == null ? '' : v)}</t></is></c>`;
      const rows = [`<row r="1">${cell(1, 0, 'Item', 1)}${t.series.map((x, j) => cell(1, j + 1, x.name, 1)).join('')}</row>`]
        .concat(t.categories.map((c, i) => `<row r="${i + 2}">${cell(i + 2, 0, c, 0)}${t.series.map((x, j) => cell(i + 2, j + 1, x.values[i], 2)).join('')}</row>`));
      wb.file('xl/worksheets/sheet2.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="${firstW}" customWidth="1"/><col min="2" max="${t.series.length + 1}" width="16" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData></worksheet>`);
      book = book.replace(/(<sheet name="Chart"[^>]*\/>)/, '$1<sheet name="Data" sheetId="2" r:id="rIdData"/>');
      if (!/xmlns:r=/.test(book)) book = book.replace('<workbook ', '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
      wb.file('xl/workbook.xml', book);
      let wRels = await wb.file('xl/_rels/workbook.xml.rels').async('string');
      wb.file('xl/_rels/workbook.xml.rels', wRels.replace('</Relationships>', '<Relationship Id="rIdData" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'));
      ct = ct.replace('</Types>', '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
    }
    ct = ct.replace('</Types>', '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>');
    wb.file('[Content_Types].xml', ct);
    return wb.generateAsync({ type: outputType || 'arraybuffer', compression: 'DEFLATE' });
  }


  /* ---------- Chart book: a whole workbook in, every table styled, one workbook out ---------- */
  const SOURCE_RE = /^\s*(?:data\s+)?sources?\s*[:：\-–—]\s*/i, SOURCE_ONLY = /^\s*(?:data\s+)?sources?\s*:?\s*$/i;
  const URL_RE = /https?:\/\/[^\s"'<>]+/i;
  function colName(c) { let s = ''; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colIndex(name) { return name.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1; }
  /* grid: the sheet's used range as rows of text; opts.origin {r, c}: where grid[0][0] sits (0-based);
     opts.dec: shown decimals per cell (or null); opts.links: hyperlink target per cell (or null).
     Finds each table, whether tables sit side by side (empty columns between) or stacked (empty rows between),
     with a title row above it and a "Source:" line near it. Returns the tables in reading order: left to right, then down. */
  function findTables(grid, opts) {
    opts = opts || {};
    const o = opts.origin || { r: 0, c: 0 }, H = grid.length, W = Math.max(0, ...grid.map((r) => r.length));
    const at = (r, c) => String(((grid[r] || [])[c] ?? '')).trim();
    const link = (r, c) => (opts.links && opts.links[r] && opts.links[r][c]) || '';
    const g = Array.from({ length: H }, (_, r) => Array.from({ length: W }, (_, c) => at(r, c)));
    const sources = [];
    for (let r = 0; r < H; r++) for (let c = 0; c < W; c++) {
      const v = g[r][c]; if (!v) continue;
      if (SOURCE_ONLY.test(v)) {        // "Source" in one cell, the text in the next one along
        let k = c + 1; while (k < W && !g[r][k]) k++;
        const txt = k < W ? g[r][k] : ''; const url = (k < W && link(r, k)) || (txt.match(URL_RE) || [])[0] || link(r, c) || '';
        sources.push({ r, c, text: txt || url, url }); g[r][c] = ''; if (k < W) g[r][k] = '';
      } else if (SOURCE_RE.test(v) || (/^https?:\/\//i.test(v) && !/\s/.test(v))) {
        const txt = v.replace(SOURCE_RE, '').trim();
        sources.push({ r, c, text: txt || v, url: link(r, c) || (v.match(URL_RE) || [])[0] || '' }); g[r][c] = '';
      }
    }
    const empty = (r, c) => !g[r][c];
    const leaves = [];
    (function split(r0, r1, c0, c1) {
      // trim empty edges
      while (r0 <= r1 && Array.from({ length: c1 - c0 + 1 }, (_, k) => c0 + k).every((c) => empty(r0, c))) r0++;
      while (r1 >= r0 && Array.from({ length: c1 - c0 + 1 }, (_, k) => c0 + k).every((c) => empty(r1, c))) r1--;
      if (r0 > r1) return;
      const colEmpty = (c) => { for (let r = r0; r <= r1; r++) if (!empty(r, c)) return false; return true; };
      while (c0 <= c1 && colEmpty(c0)) c0++;
      while (c1 >= c0 && colEmpty(c1)) c1--;
      if (c0 > c1) return;
      const runs = (n, isEmpty, base) => { const out = []; let s = -1; for (let i = 0; i < n; i++) { const e = isEmpty(base + i); if (!e && s < 0) s = base + i; if (e && s >= 0) { out.push([s, base + i - 1]); s = -1; } } if (s >= 0) out.push([s, base + n - 1]); return out; };
      const cr = runs(c1 - c0 + 1, colEmpty, c0);
      if (cr.length > 1) { cr.forEach(([a, b]) => split(r0, r1, a, b)); return; }
      const rowEmpty = (r) => { for (let c = c0; c <= c1; c++) if (!empty(r, c)) return false; return true; };
      let rr = runs(r1 - r0 + 1, rowEmpty, r0);
      // a single blank row inside a table (a spacer) doesn't split it: the part below starts with numbers, not a header
      const numRow = (r) => { for (let c = c0 + 1; c <= c1; c++) if (/^[\s(+\-\u2212]*[$\u00a3\u20ac]?\d[\d,.]*\s*%?\)?\s*$/.test(g[r][c])) return true; return false; };
      rr = rr.reduce((acc, run) => { const prev = acc[acc.length - 1]; if (prev && run[0] - prev[1] === 2 && numRow(run[0]) && prev[1] > prev[0]) prev[1] = run[1]; else acc.push(run.slice()); return acc; }, []);
      if (rr.length > 1) { rr.forEach(([a, b]) => split(a, b, c0, c1)); return; }
      leaves.push({ r0, r1, c0, c1 });
    })(0, H - 1, 0, W - 1);
    // a one-cell block straight above a table (with a blank row between) is its title
    const filled = (b) => { let n = 0; for (let r = b.r0; r <= b.r1; r++) for (let c = b.c0; c <= b.c1; c++) if (!empty(r, c)) n++; return n; };
    const tables = [];
    leaves.forEach((b, i) => {
      if (b.r1 - b.r0 < 1 || b.c1 - b.c0 < 1) return;   // a lone row or column is text, not a table
      const sub = []; for (let r = b.r0; r <= b.r1; r++) sub.push(g[r].slice(b.c0, b.c1 + 1));
      let t; try { t = parse(sub); } catch (e) { t = { error: String(e) }; }
      if (!t || t.error || !t.series.length || t.categories.length < 1) return;
      if (opts.dec) {   // decimals as the sheet shows them, not as stored
        let d = 0; for (let r = b.r0; r <= b.r1; r++) for (let c = b.c0; c <= b.c1; c++) { const v = (opts.dec[r] || [])[c]; if (v > d) d = v; }
        t.decimals = Math.min(2, d);
      }
      let title = t.title || '';
      if (!title) {
        const above = leaves.filter((x) => x !== b && x.r1 < b.r0 && b.r0 - x.r1 <= 3 && x.c0 <= b.c1 && x.c1 >= b.c0 && filled(x) === 1 && x.r0 === x.r1 && !/^\s*(notes?|\*|\(?[a-z]\)|e\s*=|f\s*=)\b/i.test(g[x.r0].slice(x.c0, x.c1 + 1).join('')))
          .sort((x, y) => y.r1 - x.r1)[0];
        if (above) { for (let c = above.c0; c <= above.c1; c++) if (g[above.r0][c]) title = g[above.r0][c]; }
      }
      tables.push({ t, title, range: { r0: b.r0 + o.r, c0: b.c0 + o.c, r1: b.r1 + o.r, c1: b.c1 + o.c }, box: b, source: null });
    });
    // each source line goes to the nearest table in its columns, above it first
    sources.forEach((s) => {
      const inCols = tables.filter((x) => s.c >= x.box.c0 - 1 && s.c <= x.box.c1 + 1);
      const pool = inCols.length ? inCols : tables;
      const above = pool.filter((x) => x.box.r1 < s.r).sort((x, y) => y.box.r1 - x.box.r1)[0];
      const pickT = above || pool.slice().sort((x, y) => Math.abs(x.box.r0 - s.r) - Math.abs(y.box.r0 - s.r))[0];
      if (pickT && !pickT.source) pickT.source = { text: s.text, url: s.url };
    });
    tables.forEach((x) => { x.from = colName(x.range.c0) + (x.range.r0 + 1) + ':' + colName(x.range.c1) + (x.range.r1 + 1); delete x.box; });
    return tables;
  }


  /* one SheetJS sheet as text rows, with the decimals each cell shows and any hyperlink, for findTables */
  function sheetGrid(XLSX, ws) {
    if (!ws || !ws['!ref']) return { grid: [], dec: [], links: [], origin: { r: 0, c: 0 } };
    const R = XLSX.utils.decode_range(ws['!ref']), grid = [], dec = [], links = [];
    for (let r = R.s.r; r <= R.e.r; r++) {
      const row = [], drow = [], lrow = [];
      for (let c = R.s.c; c <= R.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        let txt = '', d = null;
        if (cell && cell.v != null) {
          const fmt = String(cell.z || ''), w = cell.w != null ? String(cell.w) : '';
          if (cell.t === 'n' && !/[dmyhs]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, ''))) {
            const pct = /%/.test(fmt.replace(/"[^"]*"/g, '')) || /%\s*$/.test(w);
            const v = pct ? Number((cell.v * 100).toPrecision(12)) : cell.v;
            txt = String(v) + (pct ? '%' : '');
            const shown = (w || '').replace(/[^0-9.,]/g, '');
            const m = shown.match(/[.,](\d+)$/);
            d = m && !/^\d{1,3}(,\d{3})+$/.test(shown) ? m[1].length : (w ? 0 : null);
          } else txt = w || String(cell.v);
          if (cell.l && cell.l.Target) lrow[c - R.s.c] = String(cell.l.Target);
        }
        row.push(txt); drow.push(d);
      }
      grid.push(row); dec.push(drow); links.push(lrow);
    }
    return { grid, dec, links, origin: { r: R.s.r, c: R.s.c } };
  }
  /* pictures placed on each sheet of an .xlsx: { sheetName: [{ row, col, cx, cy, data, ext }] } (row and col 0-based) */
  function imageSize(b) {
    if (b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24 | b[17] << 16 | b[18] << 8 | b[19]) >>> 0, h: (b[20] << 24 | b[21] << 16 | b[22] << 8 | b[23]) >>> 0 };
    if (b[0] === 0x47 && b[1] === 0x49) return { w: b[6] | b[7] << 8, h: b[8] | b[9] << 8 };
    if (b[0] === 0xff && b[1] === 0xd8) {
      let i = 2; while (i + 9 < b.length) { if (b[i] !== 0xff) { i++; continue; } const m = b[i + 1], len = b[i + 2] << 8 | b[i + 3];
        if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: b[i + 5] << 8 | b[i + 6], w: b[i + 7] << 8 | b[i + 8] }; i += 2 + len; }
    }
    return null;
  }
  function resolvePath(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    target.split('/').forEach((p) => { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); });
    return parts.join('/');
  }
  async function workbookPictures(JSZip, buf) {
    const z = await JSZip.loadAsync(buf), out = {};
    const read = async (p) => (z.file(p) ? z.file(p).async('string') : null);
    const relsOf = async (p) => {
      const x = await read(p.replace(/([^/]+)$/, '_rels/$1.rels')); const m = {};
      if (x) for (const r of x.matchAll(/<Relationship\b[^>]*>/g)) { const id = (r[0].match(/\sId="([^"]+)"/) || [])[1], tg = (r[0].match(/Target="([^"]+)"/) || [])[1]; if (id && tg && !/TargetMode="External"/.test(r[0])) m[id] = resolvePath(p, tg); }
      return m;
    };
    const book = await read('xl/workbook.xml'); if (!book) return out;
    const wrels = await relsOf('xl/workbook.xml');
    for (const sh of book.matchAll(/<sheet\b[^>]*>/g)) {
      const name = ((sh[0].match(/name="([^"]*)"/) || [])[1] || '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'");
      const rid = (sh[0].match(/\s(?:\w+:)?id="([^"]+)"/) || [])[1], sp = wrels[rid]; if (!sp) continue;
      const sx = await read(sp); if (!sx) continue;
      const srels = await relsOf(sp), pics = [];
      for (const dm of sx.matchAll(/<(?:\w+:)?drawing\b[^>]*?\s(?:\w+:)?id="([^"]+)"/g)) {
        const dp = srels[dm[1]]; const dx = dp && await read(dp); if (!dx) continue;
        const drels = await relsOf(dp);
        for (const a of dx.matchAll(/<((?:\w+:)?)(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/\1\2>/g)) {
          const blk = a[0]; if (!/<(?:\w+:)?pic>/.test(blk)) continue;
          const emb = (blk.match(/(?:\w+:)?embed="([^"]+)"/) || [])[1], mp = drels[emb]; if (!mp || !z.file(mp)) continue;
          const from = (blk.match(/<(?:\w+:)?from>([\s\S]*?)<\/(?:\w+:)?from>/) || [])[1] || '';
          const col = +((from.match(/<(?:\w+:)?col>(\d+)</) || [])[1] || 0), row = +((from.match(/<(?:\w+:)?row>(\d+)</) || [])[1] || 0);
          const ext = blk.match(/<(?:\w+:)?ext cx="(\d+)" cy="(\d+)"/);
          const data = await z.file(mp).async('uint8array'), sz = imageSize(data);
          const kind = (mp.match(/\.(png|jpe?g|gif)$/i) || [])[1]; if (!kind) continue;
          let cx = ext ? +ext[1] : 0, cy = ext ? +ext[2] : 0;
          if ((!cx || !cy) && sz) { cx = sz.w * 9525; cy = sz.h * 9525; }
          pics.push({ row, col, cx, cy, data, ext: kind.toLowerCase().replace('jpg', 'jpeg') });
        }
      }
      if (pics.length) out[name] = pics;
    }
    return out;
  }
  /* give each picture to the table it sits under (same columns, nearest table above it) */
  function assignPictures(tables, pics) {
    (pics || []).forEach((p) => {
      if (!tables.length) return;
      const inCols = tables.filter((x) => p.col >= x.range.c0 - 1 && p.col <= x.range.c1 + 1);
      const pool = inCols.length ? inCols : tables.slice().sort((x, y) => Math.min(Math.abs(p.col - x.range.c0), Math.abs(p.col - x.range.c1)) - Math.min(Math.abs(p.col - y.range.c0), Math.abs(p.col - y.range.c1))).slice(0, 1);
      const above = pool.filter((x) => x.range.r0 <= p.row).sort((x, y) => y.range.r0 - x.range.r0)[0];
      const tgt = above || pool.slice().sort((x, y) => Math.abs(x.range.r0 - p.row) - Math.abs(y.range.r0 - p.row))[0];
      (tgt.pictures = tgt.pictures || []).push(p);
    });
    return tables;
  }

  /* items: [{ t, type, s, source: { text, url }, from, pictures: [{ data, ext, cx, cy }] }].
     Sheet 1 lists the charts; then one sheet per chart: title, source, where the table came from, the data,
     the original chart picture(s) and the styled native chart, side by side. */
  function bookTitle(it, n) {
    const t = it.t, s = it.s || {};
    const names = t.series.map((x) => x.name).filter((x) => x && !/^Series \d+$/.test(x));
    return String(s.title || '').trim() || defaultTitle(t) || (names.length && names.length <= 3 ? names.join(names.length === 2 ? ' and ' : ', ') : '') || ('Chart ' + (n || 1));
  }

  /* ---------- Your own workbook back, with a restyled chart beside each of your charts ----------
     Nothing of yours changes: each new chart is added to the same sheet's drawing, to the right of the original,
     clear of other charts and of filled cells, and reads the same cells as the original. */
  const colNum = (ref) => ref.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;   // 'A' -> 0
  const toLiteral = (x) => x
    .replace(/<c:numRef>\s*<c:f>[\s\S]*?<\/c:f>\s*<c:numCache>([\s\S]*?)<\/c:numCache>\s*<\/c:numRef>/g, '<c:numLit>$1</c:numLit>')
    .replace(/<c:strRef>\s*<c:f>[\s\S]*?<\/c:f>\s*<c:strCache>([\s\S]*?)<\/c:strCache>\s*<\/c:strRef>/g, '<c:strLit>$1</c:strLit>')
    .replace(/<c:tx>\s*<c:strLit>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>[\s\S]*?<\/c:strLit>\s*<\/c:tx>/g, '<c:tx><c:v>$1</c:v></c:tx>');
  // a series' own name, categories and values, as written in the chart
  function serParts(ser, Q) {
    Q = Q == null ? 'c:' : Q;
    const head = ser.split(new RegExp(`<${Q}(?:spPr|dPt|dLbls|marker|trendline|errBars|invertIfNegative|explosion|cat|val|smooth)\\b`))[0];
    const pick = (tag, from) => { const m = from.match(new RegExp(`<${Q}${tag}>[\\s\\S]*?<\\/${Q}${tag}>`)); return m ? m[0] : ''; };
    // written with the c: prefix, whatever the original used
    const norm = (x) => (Q === 'c:' ? x : Q ? x.split('<' + Q).join('<c:').split('</' + Q).join('</c:') : x.replace(/<(\/?)(?!\w+:)(\w+)/g, '<$1c:$2'));
    return { tx: norm(pick('tx', head)), cat: norm(pick('cat', ser)), val: norm(pick('val', ser)) };
  }
  // put an original series part in place of ours: the whole part when it carries its numbers, else just its cell reference
  function swapPart(inner, mine, o, inmost) {
    if (!mine || !o) return inner;
    if (/<c:(?:numCache|strCache|multiLvlStrCache)>/.test(o) && /<c:pt\b/.test(o)) return inner.replace(mine, () => o);
    let f = (o.match(/<c:f>([^<]*)<\/c:f>/) || [])[1];
    if (!f || !/<c:f>/.test(mine)) return inner;
    if (inmost) f = f.replace(/^(.*!)\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/, (all, sh, c1, r1, c2, r2) => (c1 !== c2 && r1 !== r2 ? `${sh}$${c2}$${r1}:$${c2}$${r2}` : all));
    return inner.replace(mine, () => mine.replace(/<c:f>[^<]*<\/c:f>/, () => '<c:f>' + f + '</c:f>'));
  }
  function anchorsOf(dx, P) {
    const out = [], Q = P ? P + ':' : '';
    const re = new RegExp(`<${Q}(twoCellAnchor|oneCellAnchor|absoluteAnchor)\\b[\\s\\S]*?<\\/${Q}\\1>`, 'g');
    const num = (blk, tag) => { const m = blk.match(new RegExp(`<${Q}${tag}>(-?\\d+)<\\/${Q}${tag}>`)); return m ? +m[1] : 0; };
    const part = (a, tag) => { const m = a.match(new RegExp(`<${Q}${tag}>([\\s\\S]*?)<\\/${Q}${tag}>`)); return m ? m[1] : ''; };
    for (const m of dx.matchAll(re)) {
      const a = m[0], kind = m[1], f = part(a, 'from');
      const from = { col: num(f, 'col'), colOff: num(f, 'colOff'), row: num(f, 'row'), rowOff: num(f, 'rowOff') };
      let to;
      if (kind === 'twoCellAnchor') { const t = part(a, 'to'); to = { col: num(t, 'col'), colOff: num(t, 'colOff'), row: num(t, 'row'), rowOff: num(t, 'rowOff') }; }
      else {   // sized in EMU: count default columns (64 px) and rows (20 px)
        const ext = a.match(/<(?:\w+:)?ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/) || [0, 4876800, 2743200];
        if (kind === 'absoluteAnchor') { const pos = a.match(/<(?:\w+:)?pos\b[^>]*x="(\d+)"[^>]*y="(\d+)"/) || [0, 0, 0]; from.col = Math.floor(pos[1] / 609600); from.row = Math.floor(pos[2] / 190500); }
        to = { col: from.col + Math.ceil(ext[1] / 609600), colOff: 0, row: from.row + Math.ceil(ext[2] / 190500), rowOff: 0 };
      }
      const rid = (a.match(/<(?:c|cx):chart\b[^>]*\br:id="([^"]+)"/) || [])[1];
      out.push({ kind, from, to, rid });
    }
    return out;
  }
  // link each series to the cells the original reads, where the two line up one for one
  function linkSeries(chart, orig, j, s) {
    let linked = false;
    const origSers = {};
    const OQ = (() => { const m = orig.match(/<(?:(\w+):)?chartSpace\b/); return m && m[1] ? m[1] + ':' : ''; })();
    for (const m of orig.matchAll(new RegExp(`<${OQ}ser>([\\s\\S]*?)<\\/${OQ}ser>`, 'g'))) { const o = (m[1].match(new RegExp(`<${OQ}order val="(\\d+)"`)) || [])[1]; if (o != null) origSers[+o] = serParts(m[1], OQ); }
    const refs = j.c.refs || [], m0 = model(j.t, j.type, s);
    const lineUp = j.type !== 'waterfall' && refs.length && m0.series.length === refs.length && m0.categories.length === j.c.nCat
      && (m0.series.every((x) => refs.some((r) => r.name === x.name && origSers[r.order])) || (refs.length === 1 && origSers[refs[0].order]));
    if (lineUp) {
      chart = chart.replace(/<c:ser>([\s\S]*?)<\/c:ser>/g, (all, inner) => {
        const nm = ((inner.match(/<c:tx>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>/) || [])[1] || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
        const r = refs.find((x) => x.name === nm) || (refs.length === 1 ? refs[0] : null), o = r && origSers[r.order];
        if (!o) return all;
        const mine = serParts(inner);
        if (o.tx && /<c:v>/.test(o.tx) && !/<c:f>/.test(o.tx)) inner = inner.replace(mine.tx, () => o.tx);
        else inner = swapPart(inner, mine.tx, o.tx);
        if (j.c.cats && o.cat && /<c:numRef>/.test(o.cat) && !/<c:pt\b/.test(o.cat) && mine.cat) {
          // categories that are numbers or dates, saved without their values: a number reference, as the original
          const f = (o.cat.match(/<c:f>([^<]*)<\/c:f>/) || [])[1] || '', k = j.c.cats;
          inner = inner.replace(mine.cat, () => `<c:cat><c:numRef><c:f>${f}</c:f><c:numCache><c:formatCode>${xmlEsc(k.fmt)}</c:formatCode><c:ptCount val="${k.n}"/>${k.pts.map((p) => `<c:pt idx="${p.i}"><c:v>${p.v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:cat>`);
        } else inner = swapPart(inner, mine.cat, o.cat, true);
        inner = swapPart(inner, mine.val, o.val);
        return '<c:ser>' + inner + '</c:ser>';
      });
      linked = true;
      // dates and numbers along the bottom keep the format of their cells
      if (j.c.cats) chart = chart.replace(/(<c:catAx>[\s\S]*?)<c:numFmt formatCode="[^"]*" sourceLinked="[01]"\/>/, (all, a) => `${a}<c:numFmt formatCode="${xmlEsc(j.c.cats.fmt)}" sourceLinked="1"/>`);
    }
    return { chart, linked };
  }
  async function exportBeside(PptxGenJS, JSZip, buf, jobs, outputType) {
    const zip = await JSZip.loadAsync(buf);
    const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
    let ct = await read('[Content_Types].xml');
    let next = Math.max(0, ...Object.keys(zip.files).map((n) => +((n.match(/^xl\/charts\/chart(\d+)\.xml$/) || [])[1] || 0))) + 1;
    const report = [];
    const drawings = [...new Set(jobs.filter((j) => j.c.drawing).map((j) => j.c.drawing))];
    jobs.filter((j) => !j.c.drawing).forEach((j) => report.push({ where: j.c.where, skipped: 'It sits on a chart sheet of its own, so it was left as it is.' }));
    for (const d of drawings) {
      let dx = await read(d);
      const P = (dx.match(/<(?:(\w+):)?wsDr\b/) || [])[1] || '', Q = P ? P + ':' : '';
      const relsName = relsPath(d);
      let drels = (await read(relsName)) || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      const anchors = anchorsOf(dx, P);
      // filled cells on the sheet, by row: the new chart stays clear of them
      const sheetPath = jobs.find((j) => j.c.drawing === d).c.sheet;
      const sx = (sheetPath && (await read(sheetPath))) || '';
      const filled = {};
      for (const m of sx.matchAll(/<c r="([A-Z]+)(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        if (!m[3] || !/<(?:v|is|f)\b/.test(m[3])) continue;
        const r = +m[2] - 1, c = colNum(m[1]); filled[r] = Math.max(filled[r] == null ? -1 : filled[r], c);
      }
      let nextId = Math.max(1, ...[...dx.matchAll(/<(?:\w+:)?cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => +m[1])) + 1;
      let nextRid = 1; while (drels.includes(`Id="rIdCurator${nextRid}"`)) nextRid++;
      let add = '';
      for (const j of jobs.filter((x) => x.c.drawing === d)) {
        const A = anchors.find((a) => a.rid === j.c.rid);
        if (!A) { report.push({ where: j.c.where, skipped: 'Its place on the sheet couldn’t be found.' }); continue; }
        // chart XML in house style, from the same route as the PowerPoint download
        const s = Object.assign({}, j.s, { sort: false });
        const deck = await pptxZip(PptxGenJS, JSZip, j.t, j.type, s);
        const chartName = Object.keys(deck.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
        let chart = await deck.file(chartName).async('string');
        chart = chart.replace(/<c:externalData[\s\S]*?<\/c:externalData>|<c:externalData[^>]*\/>/, '');
        const axes = new Set([...chart.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"\/>/g)].map((m) => m[1]));
        chart = chart.replace(/<c:axId val="(\d+)"\/>/g, (all, id) => (axes.has(id) ? all : ''));
        const orig = /chartEx/i.test(j.c.path) ? '' : (await read(j.c.path)) || '';
        let linked;
        ({ chart, linked } = linkSeries(chart, orig, j, s));
        chart = chart.replace(/<c:(numRef|strRef)>\s*<c:f>[^<]*Sheet1![\s\S]*?<\/c:\1>/g, (x) => toLiteral(x));   // anything still pointing at the page's own data
        chart = chart.replace(/<c:tx>\s*<c:strLit>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>[\s\S]*?<\/c:strLit>\s*<\/c:tx>/g, '<c:tx><c:v>$1</c:v></c:tx>');
        const n = next++, rid = 'rIdCurator' + nextRid++;
        zip.file(`xl/charts/chart${n}.xml`, chart);
        ct = ct.replace('</Types>', `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
        drels = drels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${n}.xml"/></Relationships>`);
        // place: one empty column to the right, moved on past any chart or filled cell in the way
        const w = Math.max(1, A.to.col - A.from.col), rows = [A.from.row, A.to.row];
        let col = A.to.col + 2;
        for (let guard = 0; guard < 200; guard++) {
          let moved = false;
          for (const b of anchors) {
            if (b.to.row < rows[0] || b.from.row > rows[1] || b.to.col < col || b.from.col > col + w) continue;
            col = b.to.col + 2; moved = true;
          }
          for (let r = rows[0]; r <= rows[1]; r++) if (filled[r] != null && filled[r] >= col && filled[r] <= col + w) { col = filled[r] + 2; moved = true; }
          if (!moved) break;
        }
        const span = A.kind === 'twoCellAnchor' ? A.to.colOff - A.from.colOff : 0;
        const nA = { from: { col, colOff: 0, row: A.from.row, rowOff: A.from.rowOff }, to: { col: col + w + (span < 0 ? -1 : 0), colOff: span < 0 ? 609600 + span : span, row: A.to.row, rowOff: A.to.rowOff } };
        anchors.push(Object.assign({ kind: 'twoCellAnchor' }, nA));
        const cell = (tag, c) => `<${Q}${tag}><${Q}col>${c.col}</${Q}col><${Q}colOff>${Math.max(0, c.colOff)}</${Q}colOff><${Q}row>${c.row}</${Q}row><${Q}rowOff>${Math.max(0, c.rowOff)}</${Q}rowOff></${Q}${tag}>`;
        const name = xmlEsc('Restyled: ' + (j.s.title || j.c.title || j.c.where)).slice(0, 120);
        add += `<${Q}twoCellAnchor editAs="oneCell">${cell('from', nA.from)}${cell('to', nA.to)}<${Q}graphicFrame macro=""><${Q}nvGraphicFramePr><${Q}cNvPr id="${nextId++}" name="${name}"/><${Q}cNvGraphicFramePr/></${Q}nvGraphicFramePr><${Q}xfrm><a:off xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" x="0" y="0"/><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" cx="0" cy="0"/></${Q}xfrm><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rid}"/></a:graphicData></a:graphic></${Q}graphicFrame><${Q}clientData/></${Q}twoCellAnchor>`;
        report.push({ where: j.c.where, linked, col: colName(col) });
      }
      if (add) {
        dx = dx.replace(new RegExp(`</${Q}wsDr>\\s*$`), add + `</${Q}wsDr>`);
        zip.file(d, dx); zip.file(relsName, drels);
      }
    }
    zip.file('[Content_Types].xml', ct);
    const file = await zip.generateAsync({ type: outputType || 'arraybuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { file, report };
  }

  /* A whole deck restyled (Imran, 13 Dec): each chart this page reads is rebuilt in house style in its own frame on its own slide,
     at that frame's size. Where the series line up one for one the new chart reads the deck's own embedded workbook, so Edit Data
     still opens your numbers; otherwise it carries the cleaned table in a workbook of its own. Nothing else in the deck changes.
     Shapes the page adds beside a chart (source line, highlight panel, CAGR arrows, notes) stay out: the report names them */
  async function exportDeck(PptxGenJS, JSZip, buf, jobs, outputType) {
    const zip = await JSZip.loadAsync(buf);
    const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
    let ct = await read('[Content_Types].xml');
    const report = [];
    // each chart's frame: its size in cm (a frame inside a group is scaled by the group)
    const size = {};
    for (const sp of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
      const sx = (await read(sp)) || '', rel = relsOf(await read(relsPath(sp)));
      for (const m of sx.matchAll(/<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/g)) {
        const id = (m[0].match(/<c:chart\b[^>]*\br:id="([^"]+)"/) || [])[1];
        if (!id || !rel[id]) continue;
        const ext = m[0].match(/<p:xfrm\b[^>]*>[\s\S]*?<a:ext\b([^>]*)\/>/);
        const cx = ext && +((ext[1].match(/\bcx="(\d+)"/) || [])[1]), cy = ext && +((ext[1].match(/\bcy="(\d+)"/) || [])[1]);
        if (cx > 0 && cy > 0) size[joinPath(sp, rel[id])] = { w: cx / 360000, h: cy / 360000 };
      }
    }
    let nEmb = 1;
    for (const j of jobs) {
      const where = j.c.where;
      if (/chartEx/i.test(j.c.path)) { report.push({ where, skipped: 'It is one of Excel’s newer charts, so it was left as it is.' }); continue; }
      const orig = await read(j.c.path);
      if (!orig) { report.push({ where, skipped: 'Its chart couldn’t be found in the deck.' }); continue; }
      const sz = size[j.c.path];
      const s = Object.assign({}, j.s, { sort: false }, sz ? { width: Math.round(sz.w * 100) / 100, height: Math.round(sz.h * 100) / 100 } : {});
      const left = [];
      if (sourceText(s)) left.push('source line');
      if (panelOf(s)) left.push('highlight panel');
      try { const sp = chartSpec(j.t, j.type, s); if ((sp.cagrs && sp.cagrs.length) || sp.overlay) left.push('CAGR'); if (sp.notes && sp.notes.length) left.push('notes'); } catch (e) { /* the chart itself still builds */ }
      const deck = await pptxZip(PptxGenJS, JSZip, j.t, j.type, s);
      const chartName = Object.keys(deck.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
      let chart = await deck.file(chartName).async('string');
      const axes = new Set([...chart.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"\/>/g)].map((m) => m[1]));
      chart = chart.replace(/<c:axId val="(\d+)"\/>/g, (all, id) => (axes.has(id) ? all : ''));
      const relName = relsPath(j.c.path);
      let rels = (await read(relName)) || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      // the page's own cells are marked, so after linking anything still pointing at them is told apart from the deck's own Sheet1
      chart = chart.replace(/<c:f>Sheet1!/g, '<c:f>CuratorOwn!');
      const plain = chart;
      let linked = false;
      if (j.type !== 'bubble' && j.type !== 'scatter') ({ chart, linked } = linkSeries(chart, orig, j, s));
      const origExt = (orig.match(/<(?:\w+:)?externalData\b[^>]*\/>|<(?:\w+:)?externalData\b[\s\S]*?<\/(?:\w+:)?externalData>/) || [])[0];
      if (linked && origExt && !/CuratorOwn!/.test(chart)) {
        // reads the deck's own workbook, as the chart did before
        const rid = (origExt.match(/\bid="([^"]+)"/) || [])[1];
        chart = chart.replace(/<c:externalData[\s\S]*?<\/c:externalData>|<c:externalData[^>]*\/>/, () => `<c:externalData r:id="${rid}"><c:autoUpdate val="0"/></c:externalData>`);
      } else {
        // its own workbook: the cleaned table, as the PowerPoint download carries it
        chart = plain.replace(/<c:f>CuratorOwn!/g, '<c:f>Sheet1!');
        const dRels = await deck.file(chartName.replace('charts/', 'charts/_rels/') + '.rels').async('string');
        const target = (dRels.match(/Target="\.\.\/embeddings\/([^"]+)"/) || [])[1];
        let id = 1; while (rels.includes(`Id="rIdCurator${id}"`)) id++;
        const rid = 'rIdCurator' + id;
        if (target) {
          let name; do { name = `Curator_chart_data_${nEmb++}.xlsx`; } while (zip.file('ppt/embeddings/' + name));
          zip.file('ppt/embeddings/' + name, await deck.file('ppt/embeddings/' + target).async('uint8array'));
          rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/${name}"/></Relationships>`);
          chart = chart.replace(/<c:externalData r:id="[^"]+"/, `<c:externalData r:id="${rid}"`);
        } else chart = chart.replace(/<c:externalData[\s\S]*?<\/c:externalData>|<c:externalData[^>]*\/>/, '');
        linked = false;
      }
      zip.file(j.c.path, chart);
      zip.file(relName, rels);
      report.push({ where, linked, left, size: sz ? [Math.round(sz.w * 10) / 10, Math.round(sz.h * 10) / 10] : null });
    }
    if (!/<Default\s+Extension="xlsx"/i.test(ct)) ct = ct.replace('</Types>', '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>');
    zip.file('[Content_Types].xml', ct);
    const file = await zip.generateAsync({ type: outputType || 'arraybuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
    return { file, report };
  }

  async function exportBook(PptxGenJS, JSZip, items, opts, outputType) {
    opts = opts || {};
    const EMU = 360000, COLPX = 64, colEmu = COLPX * 9525, OFF = 4;   // data starts on row 5
    const zip = new JSZip(), codes = [], used = new Set(['contents']);
    const codeIdx = (c) => { if (!codes.includes(c)) codes.push(c); return codes.indexOf(c); };
    const XF = { normal: 0, head: 1, title: 2, link: 3, label: 4, sub: 5 }, NUMXF = 6;
    const cellXml = (ref, v, st) => (typeof v === 'number' && isFinite(v))
      ? `<c r="${ref}"${st ? ` s="${st}"` : ''}><v>${v}</v></c>`
      : `<c r="${ref}" t="inlineStr"${st ? ` s="${st}"` : ''}><is><t xml:space="preserve">${xmlEsc(v == null ? '' : String(v))}</t></is></c>`;
    const sheetName = (i, title) => {
      let base = (String(i).padStart(2, '0') + ' ' + String(title || 'Chart')).replace(/[\[\]:*?\/\\]/g, ' ').replace(/^'+|'+$/g, '').replace(/\s+/g, ' ').trim().slice(0, 31).trim();
      let n = base, k = 2; while (used.has(n.toLowerCase())) { n = base.slice(0, 28) + ' ' + k++; } used.add(n.toLowerCase()); return n;
    };
    const q = (name) => "'" + name.replace(/'/g, "''") + "'";
    const sheets = [], contentsRows = [], ctOver = [], media = [];
    for (let i = 0; i < items.length; i++) {
      const it = items[i], s = it.s, t = it.t, type = it.type, n = i + 1;
      const title = bookTitle(it, n);
      const name = sheetName(n, title);
      const deck = await pptxZip(PptxGenJS, JSZip, t, type, s);
      const chartName = Object.keys(deck.files).find((f) => /^ppt\/charts\/chart\d+\.xml$/.test(f));
      let chart = await deck.file(chartName).async('string');
      const rels = await deck.file(chartName.replace('charts/', 'charts/_rels/') + '.rels').async('string');
      const emb = await JSZip.loadAsync(await deck.file('ppt/embeddings/' + rels.match(/Target="\.\.\/embeddings\/([^"]+)"/)[1]).async('arraybuffer'));
      const sx = await emb.file('xl/worksheets/sheet1.xml').async('string');
      const sstX = emb.file('xl/sharedStrings.xml') ? await emb.file('xl/sharedStrings.xml').async('string') : '';
      const sst = [...sstX.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => [...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'));
      // the chart's own data, as cells
      const cells = [];
      for (const m of sx.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const v = ((m[4] || '').match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        if (v == null) continue;
        cells.push({ c: colIndex(m[1]), r: +m[2] - 1, v: /t="s"/.test(m[3]) ? sst[+v] : +v });
      }
      const wf = type === 'waterfall';
      const COFF = wf ? t.series.length + 2 : 0;             // a waterfall keeps its helper columns beside the clean table
      // number format per data column, from the chart's own series
      const colFmt = {};
      for (const m of chart.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
        const col = (m[1].match(/<c:val>[\s\S]*?\$([A-Z]+)\$\d+/) || [])[1];
        const code = (m[1].match(/<c:numFmt formatCode="([^"]*)"/) || [])[1];
        if (col && code && colFmt[col] == null) colFmt[col] = codeIdx(code);
      }
      const defFmt = codeIdx(xmlEsc(formatCode(s, t.pct)));
      // the chart reads this sheet: shift its references to where the data now sits
      chart = chart.replace(/<c:externalData[\s\S]*?<\/c:externalData>|<c:externalData[^>]*\/>/, '');
      const axes = new Set([...chart.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"\/>/g)].map((m) => m[1]));
      chart = chart.replace(/<c:axId val="(\d+)"\/>/g, (all, id) => (axes.has(id) ? all : ''));
      chart = chart.replace(/<c:f>([^<]*)<\/c:f>/g, (all, f) => '<c:f>' + xmlEsc(q(name)) + '!' + f.replace(/^[^!]*!/, '').replace(/\$([A-Z]+)\$(\d+)/g, (a, c, r) => '$' + colName(colIndex(c) + COFF) + '$' + (+r + OFF)) + '</c:f>');
      // rows: title, source, where it came from, blank, then the data
      const rows = {};
      const put = (r, c, v, st) => { (rows[r] = rows[r] || []).push({ c, x: cellXml(colName(c) + (r + 1), v, st) }); };
      put(0, 0, title, XF.title);
      put(1, 0, 'Source', XF.label);
      const src = it.source || {}, srcText = String(src.text || '').trim(), srcUrl = /^https?:\/\//i.test(src.url || '') ? src.url : '';
      put(1, 1, srcText || srcUrl || 'Not given', srcUrl ? XF.link : srcText ? XF.normal : XF.sub);
      put(2, 0, 'Table from', XF.label); put(2, 1, it.from || 'Pasted', XF.normal);
      put(2, 3, 'Chart', XF.label); put(2, 4, TYPES[type] || type, XF.normal);
      let maxCol = 0, maxRow = 0;
      cells.forEach((cl) => {
        const col = cl.c + COFF, row = cl.r + OFF; maxCol = Math.max(maxCol, col); maxRow = Math.max(maxRow, row);
        const st = cl.r === 0 ? XF.head : typeof cl.v === 'number' ? NUMXF + (colFmt[colName(cl.c)] ?? defFmt) : XF.normal;
        put(row, col, cl.r === 0 && cl.c === 0 && !cl.v ? '' : cl.v, st);
      });
      if (wf) {   // the clean table, and a label over the helper columns
        put(OFF, 0, t.corner || 'Item', XF.head);
        t.series.forEach((x, j) => put(OFF, j + 1, x.name, XF.head));
        t.categories.forEach((c, k) => { put(OFF + 1 + k, 0, c, XF.normal); t.series.forEach((x, j) => put(OFF + 1 + k, j + 1, x.values[k] == null ? '' : x.values[k], NUMXF + defFmt)); });
        put(OFF - 1, COFF, 'The chart reads these columns (the hidden base keeps each bar floating)', XF.sub);
        maxRow = Math.max(maxRow, OFF + t.categories.length);
      }
      // pictures, then the chart, to the right of the data
      const cx = Math.round((s.width || 16) * EMU), cy = Math.round((s.height || 9) * EMU);
      const firstW = Math.min(40, Math.max(12, ...t.categories.map((c) => String(c).length + 2), String(title).length > 40 ? 12 : 0));
      const dataCols = maxCol + 1, picCol = dataCols + 1;
      const pics = (it.pictures || []).map((p) => {
        const k = cy / (p.cy || cy), w = Math.min(cx * 1.8, Math.round((p.cx || cx) * k)), h = Math.round((p.cy || cy) * (w / ((p.cx || cx) * k)) * k);
        return Object.assign({}, p, { w, h });
      });
      const picW = pics.length ? Math.max(...pics.map((p) => p.w)) : 0;
      const chartCol = pics.length ? picCol + Math.ceil(picW / colEmu) + 1 : picCol;
      if (pics.length) put(OFF - 1, picCol, pics.length > 1 ? 'Original charts' : 'Original chart', XF.label);
      put(OFF - 1, chartCol, 'Styled in house', XF.label);
      const sheetRows = Object.keys(rows).map(Number).sort((a, b) => a - b)
        .map((r) => `<row r="${r + 1}"${r === 0 ? ' ht="21" customHeight="1"' : ''}>${rows[r].sort((a, b) => a.c - b.c).map((x) => x.x).join('')}</row>`).join('');
      const sIdx = sheets.length + 2;   // sheet1 is the contents
      const anchors = [], drels = [];
      let rowAt = OFF;
      pics.forEach((p, k) => {
        media.push({ name: `image${media.length + 1}.${p.ext}`, data: p.data });
        const rid = 'rIdP' + (k + 1); drels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${media[media.length - 1].name}"/>`);
        anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${picCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${rowAt}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${p.w}" cy="${p.h}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${10 + k}" name="Original chart ${k + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${p.w}" cy="${p.h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
        rowAt += Math.ceil(p.h / (20 * 9525)) + 1;
      });
      anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${chartCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${OFF}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart ${n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`);
      drels.push(`<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${n}.xml"/>`);
      zip.file(`xl/charts/chart${n}.xml`, chart);
      zip.file(`xl/drawings/drawing${n}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors.join('')}</xdr:wsDr>`);
      zip.file(`xl/drawings/_rels/drawing${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drels.join('')}</Relationships>`);
      const hl = srcUrl ? `<hyperlinks><hyperlink ref="B2" r:id="rIdL1"/></hyperlinks>` : '';
      const cols = `<cols><col min="1" max="1" width="${firstW}" customWidth="1"/>${dataCols > 1 ? `<col min="2" max="${dataCols}" width="14" customWidth="1"/>` : ''}</cols>`;
      zip.file(`xl/worksheets/sheet${sIdx}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${sheetRows}</sheetData>${hl}<drawing r:id="rIdD1"/></worksheet>`);
      zip.file(`xl/worksheets/_rels/sheet${sIdx}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${n}.xml"/>${srcUrl ? `<Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xmlEsc(srcUrl)}" TargetMode="External"/>` : ''}</Relationships>`);
      ctOver.push(`<Override PartName="/xl/worksheets/sheet${sIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      sheets.push({ name, idx: sIdx });
      contentsRows.push({ n, name, title, type: TYPES[type] || type, from: it.from || 'Pasted', srcText, srcUrl, pics: pics.length });
    }
    // contents
    const crow = {}, cput = (r, c, v, st) => { (crow[r] = crow[r] || []).push({ c, x: cellXml(colName(c) + (r + 1), v, st) }); };
    cput(0, 0, opts.title || 'Chart book', XF.title);
    cput(1, 0, (opts.note || '') + 'Click a chart to open its sheet.', XF.sub);
    ['No.', 'Chart', 'Type', 'Table from', 'Original', 'Source'].forEach((h, c) => cput(3, c, h, XF.head));
    const links = [], extRels = [];
    contentsRows.forEach((x, k) => {
      const r = 4 + k;
      cput(r, 0, x.n, XF.normal); cput(r, 1, x.title, XF.link); cput(r, 2, x.type, XF.normal); cput(r, 3, x.from, XF.normal);
      cput(r, 4, x.pics ? (x.pics > 1 ? x.pics + ' pictures' : 'Picture') : '', XF.normal);
      cput(r, 5, x.srcText || x.srcUrl || '', x.srcUrl ? XF.link : XF.normal);
      links.push(`<hyperlink ref="B${r + 1}" location="${xmlEsc(q(x.name))}!A1" display="${xmlEsc(x.title)}"/>`);
      if (x.srcUrl) { const id = 'rIdS' + (extRels.length + 1); extRels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xmlEsc(x.srcUrl)}" TargetMode="External"/>`); links.push(`<hyperlink ref="F${r + 1}" r:id="${id}"/>`); }
    });
    const cRows = Object.keys(crow).map(Number).sort((a, b) => a - b).map((r) => `<row r="${r + 1}"${r === 0 ? ' ht="21" customHeight="1"' : ''}>${crow[r].sort((a, b) => a.c - b.c).map((x) => x.x).join('')}</row>`).join('');
    zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" tabSelected="1" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="6" customWidth="1"/><col min="2" max="2" width="48" customWidth="1"/><col min="3" max="3" width="20" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/><col min="5" max="5" width="11" customWidth="1"/><col min="6" max="6" width="50" customWidth="1"/></cols><sheetData>${cRows}</sheetData>${links.length ? `<hyperlinks>${links.join('')}</hyperlinks>` : ''}</worksheet>`);
    if (extRels.length) zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${extRels.join('')}</Relationships>`);
    media.forEach((m) => zip.file('xl/media/' + m.name, m.data));
    // workbook, styles, package parts
    const allSheets = [{ name: 'Contents', idx: 1 }].concat(sheets);
    zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${allSheets.map((x) => `<sheet name="${xmlEsc(x.name)}" sheetId="${x.idx}" r:id="rIdW${x.idx}"/>`).join('')}</sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${allSheets.map((x) => `<Relationship Id="rIdW${x.idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${x.idx}.xml"/>`).join('')}<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    if (!codes.length) codes.push('General');
    const F = STYLE.font;
    zip.file('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${codes.length}">${codes.map((c, k) => `<numFmt numFmtId="${164 + k}" formatCode="${c}"/>`).join('')}</numFmts><fonts count="5"><font><sz val="10"/><color rgb="FF000000"/><name val="${F}"/></font><font><b/><sz val="10"/><color rgb="FF000000"/><name val="${F}"/></font><font><b/><sz val="14"/><color rgb="FF000000"/><name val="${F}"/></font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="${F}"/></font><font><sz val="10"/><color rgb="FF7F7F7F"/><name val="${F}"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${NUMXF + codes.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>${codes.map((c, k) => `<xf numFmtId="${164 + k}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0"/></styleSheet>`);
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${ctOver.join('')}</Types>`);
    return zip.generateAsync({ type: outputType || 'arraybuffer', compression: 'DEFLATE' });
  }

  // a sensible starting title: the single series' name, or a descriptive corner cell
  function defaultTitle(t) {
    const c = String(t.corner || '').trim();
    const generic = (x) => /^(?:values?|amounts?|series\s*\d*|data|figures?|numbers?|total|y)$/i.test(String(x || '').trim());
    if (t.series.length === 1) return generic(t.series[0].name) && c && !generic(c) && !/^(?:year|date|period|month|quarter|category|item|name)s?$/i.test(c) ? c : generic(t.series[0].name) ? '' : t.series[0].name;
    if (c && (c.length > 6 || /\s/.test(c)) && !/^(?:year|date|period|month|quarter|company|name|category|segment|item|series)s?$/i.test(c)) return c;
    return '';
  }

  /* Default settings for a chart type, given the data */
  function defaults(t, type) {
    const p = profile(t);
    const s = {
      palette: 'distinct',
      ramp: 'navy', reverse: false, highlight: 0,
      labels: type === 'scatter' || type === 'bubble' ? true : type === 'area' ? false : type === 'line' ? p.nCat <= 8 && p.nSer <= 2 : true,
      axis: type === 'area' || type === 'scatter' || type === 'bubble' ? true : type === 'line' ? !(p.nCat <= 8 && p.nSer <= 2) : false,
      gridlines: false, legend: true, sort: type === 'bar', decimals: t.decimals,
      suffix: t.suffix || '', brackets: false, width: 16, height: 9, title: t.title || defaultTitle(t),
      others: 'grey', scale: 0, smallLabels: 'auto', overrides: {}, labelSeries: {},
      ticks: {}, combo: {}, comboStack: false, gap: GAP_DEFAULT,
      legendPos: 'top', totals: 'off', source: t.source || '', markers: 'none', lineWeight: 1.5
    };
    // a table that had a total row: show the totals above the stacks instead of as a segment
    if ((type === 'stacked' || type === 'combo') && t.totalSeries) s.totals = 'only';
    if (type === 'combo') {
      const cb = comboDefault(t), bars = cb.filter((c) => c.kind === 'bar').length;
      if (p.onePct && bars >= 3) s.comboStack = true;
      if (s.totals !== 'off' && bars < 2) s.totals = 'off';
      // a line on its own right-hand axis (a growth rate, say) starts without labels, so the columns' labels stay clear
      if (bars) t.series.forEach((x, i) => { if (cb[i].kind === 'line' && cb[i].axis === 2) s.labelSeries[x.name] = false; });
    }
    if (type === 'scatter') { s.legend = false; s.labelPos = 'r'; }
    if (type === 'bubble') { s.legend = false; s.labelPos = 'auto'; s.gridlines = false; }
    if (type === 'waterfall') { s.legend = false; s.wfTotals = wfTotalsMode(t); s.wfPct = true; }
    if ((type === 'line' || type === 'area') && s.axis) s.gridlines = true;
    return s;
  }

  /* ---------- Charts you built: read the charts inside an .xlsx or .pptx ----------
     Each chart keeps its own data as cached values in its XML, so the type, series, categories,
     axis and combo choices can be read without the sheet. Returns one entry per chart. */
  function xmlTree(xml) {
    const ent = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (m, e) => e[0] === '#'
      ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1))
      : { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[e.toLowerCase()]);
    const root = { n: '#root', a: {}, c: [], t: '' }, stack = [root];
    const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    let m;
    while ((m = re.exec(xml))) {
      const top = stack[stack.length - 1];
      if (m[1] != null) { top.t += m[1]; continue; }
      if (m[6] != null) { top.t += ent(m[6]); continue; }
      if (!m[3]) continue;
      const local = m[3].replace(/^.*:/, '');
      if (m[2]) { if (stack.length > 1) stack.pop(); continue; }
      const a = {}; (m[4] || '').replace(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (x, k, v1, v2) => { a[k.replace(/^.*:/, '')] = ent(v1 != null ? v1 : v2); });
      const node = { n: local, a, c: [], t: '' };
      top.c.push(node);
      if (!m[5]) stack.push(node);
    }
    return root;
  }
  const kid = (nd, n) => (nd && nd.c.find((x) => x.n === n)) || null;
  const kids = (nd, n) => (nd ? nd.c.filter((x) => x.n === n) : []);
  const path = (nd, ...ns) => ns.reduce((a, n) => kid(a, n), nd);
  const deep = (nd, n, out = []) => { if (nd) nd.c.forEach((x) => { if (x.n === n) out.push(x); deep(x, n, out); }); return out; };
  const val = (nd, n) => { const k = kid(nd, n); return k ? k.a.val : undefined; };

  // points of a cache or literal: { n, pts: [{ i, v }], fmt }
  function ptsOf(nd) {
    if (!nd) return null;
    const cache = kid(nd, 'numCache') || kid(nd, 'strCache') || (nd.n === 'numLit' || nd.n === 'strLit' ? nd : null);
    if (!cache) return null;
    const pts = kids(cache, 'pt').map((p) => ({ i: +p.a.idx, v: (kid(p, 'v') || { t: '' }).t, fmt: p.a.formatCode }));
    const pc = val(cache, 'ptCount');
    return { n: pc != null ? +pc : pts.reduce((a, p) => Math.max(a, p.i + 1), 0), pts, fmt: (kid(cache, 'formatCode') || { t: '' }).t || 'General' };
  }
  function refPts(holder) {
    if (!holder) return null;
    for (const k of ['numRef', 'strRef', 'numLit', 'strLit']) { const r = kid(holder, k); if (r) return Object.assign(ptsOf(r) || { n: 0, pts: [], fmt: 'General' }, { ref: (kid(r, 'f') || { t: '' }).t, num: /^num/.test(k) }); }
    const ml = kid(holder, 'multiLvlStrRef');
    if (ml) {   // several label rows: the innermost level is the one beside the bars
      const c = kid(ml, 'multiLvlStrCache'), lv = kids(c, 'lvl')[0];
      const pts = kids(lv, 'pt').map((p) => ({ i: +p.a.idx, v: (kid(p, 'v') || { t: '' }).t }));
      return { n: +(val(c, 'ptCount') || pts.length), pts, fmt: 'General', ref: (kid(ml, 'f') || { t: '' }).t };
    }
    return null;
  }
  const richText = (nd) => deep(nd, 't').map((x) => x.t).join('').replace(/\s+/g, ' ').trim();
  function titleOf(chart) {
    const t = kid(chart, 'title');
    if (!t) return '';
    const tx = kid(t, 'tx');
    if (tx) { const r = kid(tx, 'rich'); if (r) return richText(r); const p = refPts(tx); if (p) return p.pts.map((x) => x.v).join(' ').trim(); }
    return '';
  }
  function fmtInfo(code) {
    const f = String(code || 'General').split(';')[0];
    if (/^general$/i.test(f) || !f) return { pct: false, dec: null, suffix: '' };
    const bare = f.replace(/"[^"]*"|\\./g, '').replace(/\[[^\]]*\]/g, '');
    const dm = bare.match(/\.([0#?]+)/), q = f.match(/"([^"]{1,6})"\s*$/);
    return { pct: /%/.test(bare), dec: dm ? dm[1].length : 0, suffix: q ? q[1].trim() : '' };
  }
  // Excel serial dates as the chart shows them, for the common formats
  function serialLabel(v, code) {
    const f = String(code || '').split(';')[0].replace(/\[[^\]]*\]/g, '').replace(/\\(.)/g, '$1').replace(/"([^"]*)"/g, '$1');
    if (!/[ymd]/i.test(f) || /^general$/i.test(f)) return null;
    const d = new Date(Math.round((+v - 25569) * 864e5));
    if (isNaN(d)) return null;
    const M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    const y = d.getUTCFullYear(), mo = d.getUTCMonth(), da = d.getUTCDate(), p2 = (x) => String(x).padStart(2, '0');
    return f.replace(/yyyy|yy|mmmm|mmm|mm|m|dd|d/gi, (tk) => {
      const k = tk.toLowerCase();
      return k === 'yyyy' ? y : k === 'yy' ? p2(y % 100) : k === 'mmmm' ? M[mo] : k === 'mmm' ? M[mo].slice(0, 3) : k === 'mm' ? p2(mo + 1) : k === 'm' ? mo + 1 : k === 'dd' ? p2(da) : da;
    });
  }
  const numText = (x) => { const v = +x; return isFinite(v) ? String(+v.toPrecision(12)) : ''; };

  const GROUPS = { barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
    pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'pie', ofPieChart: 'pie',
    scatterChart: 'scatter', bubbleChart: 'bubble', radarChart: 'radar', stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface' };
  const NO_KIND = { radar: 'a radar chart', stock: 'a stock chart', surface: 'a surface chart' };

  // one c:chartSpace -> { type, grid, title, combo, comboStack, decimals, suffix, notes } or { unsupported }
  function readChartXml(xml, resolve) {
    // a chart saved without its numbers (some tools write only the cell references): read them from the cells
    const fill = (r) => {
      if (!r || r.pts.length || !r.ref || !resolve) return r;
      const cells = resolve(r.ref);
      if (!cells) return r;
      const f = (cells.find((c) => c.fmt && c.fmt !== 'General') || {}).fmt || 'General';
      return Object.assign(r, { n: cells.length, num: cells.length > 0 && cells.every((c) => c.v === '' || c.num), fmt: f,
        pts: cells.map((c, i) => ({ i, v: String(c.v), fmt: c.fmt })).filter((p) => p.v !== '') });
    };
    const root = xmlTree(xml), cs = kid(root, 'chartSpace'), chart = kid(cs, 'chart'), plot = kid(chart, 'plotArea');
    if (!plot) return { unsupported: 'This chart has no plot area to read.' };
    const notes = [];
    const groups = plot.c.filter((g) => GROUPS[g.n]).map((g) => ({ g, kind: GROUPS[g.n], axIds: kids(g, 'axId').map((a) => a.a.val) }));
    if (!groups.length) return { unsupported: 'No chart type this page knows was found in it.' };
    const odd = groups.find((x) => NO_KIND[x.kind]);
    // bubbles and scatters: each point is a row, named by its label (Imran, 20 Dec: so a whole deck can be restyled)
    const xy = groups.find((x) => x.kind === 'bubble' || x.kind === 'scatter');
    if (!odd && xy) {
      if (groups.some((x) => x.kind !== xy.kind)) return { unsupported: `It mixes ${xy.kind === 'bubble' ? 'bubbles' : 'a scatter'} with another chart type, which the house style doesn’t cover.` };
      return readBubbles(plot, groups, chart, fill, xy.kind === 'bubble');
    }
    if (odd) return { unsupported: `It is ${NO_KIND[odd.kind]}, which the house style doesn’t cover.` };
    const valIds = new Set(kids(plot, 'valAx').map((a) => val(a, 'axId')));
    const primary = groups[0].axIds.find((id) => valIds.has(id));
    const series = [];
    groups.forEach((gr) => {
      const secondary = gr.axIds.some((id) => valIds.has(id) && id !== primary);
      kids(gr.g, 'ser').forEach((s) => {
        const tx = kid(s, 'tx'), name = tx ? (kid(tx, 'v') ? kid(tx, 'v').t : (fill(refPts(tx)) || { pts: [] }).pts.map((p) => p.v).join(' ')) : '';
        series.push({ order: +(val(s, 'order') != null ? val(s, 'order') : val(s, 'idx') || 0), name: String(name || '').trim(),
          cat: fill(refPts(kid(s, 'cat'))), val: fill(refPts(kid(s, 'val'))), kind: gr.kind, axis: secondary ? 2 : 1,
          dir: val(gr.g, 'barDir') || 'col', grouping: val(gr.g, 'grouping') || 'clustered' });
      });
    });
    series.sort((a, b) => a.order - b.order);
    if (!series.length) return { unsupported: 'It has no data series.' };
    let use = series;
    const kinds = new Set(series.map((x) => x.kind));
    if (kinds.has('pie')) { use = series.filter((x) => x.kind === 'pie').slice(0, 1); if (series.length > 1) notes.push('A doughnut shows one series, so only the first is kept.'); }
    // categories: the first series that has them, else 1, 2, 3
    const n = Math.max(...use.map((x) => (x.val ? x.val.n : 0)), 0);
    if (!n) return { unsupported: 'Its series hold no numbers.' };
    const catSrc = use.find((x) => x.cat && x.cat.pts.length);
    const cats = Array.from({ length: n }, (_, i) => String(i + 1));
    if (catSrc) catSrc.cat.pts.forEach((p) => {
      if (p.i >= n) return;
      const lab = catSrc.cat.num ? serialLabel(p.v, p.fmt || catSrc.cat.fmt) : null;
      cats[p.i] = lab != null ? lab : catSrc.cat.num ? numText(p.v) || p.v : p.v;
    });
    // names: blank or repeated names get "Series n", as Excel does
    const seen = {};
    const names = use.map((x, i) => { let nm = x.name || 'Series ' + (i + 1); if (seen[nm]) nm += ' (' + (++seen[nm]) + ')'; else seen[nm] = 1; return nm; });
    const infos = use.map((x) => fmtInfo(x.val && x.val.fmt));
    const cols = use.map((x, si) => {
      const out = Array(n).fill('');
      (x.val ? x.val.pts : []).forEach((p) => {
        if (p.i >= n || p.v === '' || !isFinite(+p.v)) return;
        const pc = infos[si].pct || /%/.test(String(p.fmt || '').split(';')[0].replace(/"[^"]*"/g, ''));
        out[p.i] = pc ? numText(+p.v * 100) + '%' : numText(p.v);
      });
      return out;
    });
    const grid = [[''].concat(names)].concat(cats.map((c, i) => [c].concat(cols.map((col) => col[i]))));
    // type, as you built it
    let type, combo = null, comboStack = false;
    const has = (k) => kinds.has(k), bars = use.filter((x) => x.kind === 'bar');
    if (has('pie')) type = 'doughnut';
    else if (has('bar') && (has('line') || has('area'))) {
      type = 'combo'; combo = {};
      use.forEach((x, i) => { combo[names[i]] = x.kind === 'bar' ? { kind: 'bar', axis: 1 } : { kind: 'line', axis: x.axis }; });
      comboStack = bars.some((x) => x.grouping === 'stacked' || x.grouping === 'percentStacked');
      if (use.some((x) => x.kind === 'bar' && x.axis === 2)) notes.push('Bars on the right-hand axis are drawn on the left axis.');
      if (has('area')) notes.push('Areas are drawn as lines.');
    } else if (has('bar')) {
      const g = bars[0].grouping, horiz = bars[0].dir === 'bar';
      if (horiz && g === 'clustered') type = use.length === 1 ? 'bar' : 'column';
      else type = g === 'percentStacked' ? 'stacked100' : g === 'stacked' ? 'stacked' : 'column';
      if (horiz && type !== 'bar') notes.push('Horizontal bars with more than one series are drawn upright, as the house style has no horizontal version.');
      if (use.some((x) => x.axis === 2)) notes.push('Bars on a second axis share one axis here.');
      if (g === 'stacked' && use.length === 2 && use[0].kind === 'bar' && /\b(?:base|blank|invisible|spacer|helper)\b/i.test(names[0])) notes.push('This looks like a waterfall built from stacked bars. Paste its step values instead to get a true waterfall.');
    } else {
      type = 'line';
      if (has('area')) notes.push('Areas are drawn as lines.');
      if (use.some((x) => x.axis === 2)) { type = 'combo'; combo = {}; use.forEach((x, i) => { combo[names[i]] = { kind: 'line', axis: x.axis }; }); notes.push('Lines on two axes come in as a combo, all drawn as lines.'); }
    }
    const decs = infos.map((x) => x.dec).filter((x) => x != null);
    const sfx = infos.map((x) => x.suffix).find(Boolean) || '';
    const autoDel = val(chart, 'autoTitleDeleted');
    let title = titleOf(chart);
    if (!title && autoDel !== '1' && kid(chart, 'title') == null && use.length === 1 && type !== 'doughnut') title = '';
    const pie = type === 'doughnut' && groups.some((x) => x.kind === 'pie' && x.g.n !== 'doughnutChart');
    return { type, pie, grid, title, combo, comboStack, decimals: decs.length ? Math.min(3, Math.max(...decs)) : null, suffix: sfx, notes, nCat: n, nSer: use.length,
      refs: use.map((x, i) => ({ name: names[i], order: x.order })),
      cats: catSrc && catSrc.cat.num ? { fmt: catSrc.cat.fmt || 'General', n, pts: catSrc.cat.pts.filter((p) => p.i < n && p.v !== '' && isFinite(+p.v)).map((p) => ({ i: p.i, v: +p.v })) } : null };
  }

  // a bubble chart: every point of every series becomes a row (its name, then X, Y and size)
  function readBubbles(plot, groups, chart, fill, sized) {
    const notes = [], rows = [], snames = [];
    let anyName = false;
    const sers = [].concat(...groups.map((gr) => kids(gr.g, 'ser')));
    const axTitle = (pos) => { const ax = kids(plot, 'valAx').find((a) => val(a, 'axPos') === pos); const t = ax && kid(ax, 'title'); return t ? richText(t) : ''; };
    let fx = null, fy = null, fz = null;
    sers.forEach((sr, si) => {
      const tx = kid(sr, 'tx'), sname = String(tx ? (kid(tx, 'v') ? kid(tx, 'v').t : (fill(refPts(tx)) || { pts: [] }).pts.map((p) => p.v).join(' ')) : '').trim() || 'Series ' + (si + 1);
      const xr = fill(refPts(kid(sr, 'xVal'))), yr = fill(refPts(kid(sr, 'yVal'))), zr = fill(refPts(kid(sr, 'bubbleSize')));
      snames.push(sname);
      if (!yr || !yr.pts.length) return;
      fx = fx || (xr && xr.num ? xr.fmt : null); fy = fy || yr.fmt; fz = fz || (zr ? zr.fmt : null);
      const at = (r, i) => { const p = r && r.pts.find((q) => q.i === i); return p ? p.v : ''; };
      // names: the label cells (Excel's "Value From Cells"), else each label's own text, else the X labels when they are text
      const cache = deep(sr, 'dlblRangeCache')[0], fromCells = cache ? kids(cache, 'pt').map((p) => ({ i: +p.a.idx, v: (kid(p, 'v') || { t: '' }).t })) : [];
      const own = {}; kids(kid(sr, 'dLbls'), 'dLbl').forEach((d) => { const t = kid(d, 'tx'); if (t && kid(t, 'rich')) own[+val(d, 'idx')] = richText(t); });
      const n = Math.max(yr.n, ...yr.pts.map((p) => p.i + 1));
      for (let i = 0; i < n; i++) {
        const yv = at(yr, i); if (yv === '' || !isFinite(+yv)) continue;
        const xt = at(xr, i), xNum = xr && xr.num && xt !== '' && isFinite(+xt);
        let named = (fromCells.find((q) => q.i === i) || {}).v || own[i] || (xr && !xr.num ? xt : '');
        if (named) anyName = true; else named = n === 1 ? sname : sers.length > 1 ? sname + ' ' + (i + 1) : 'Point ' + (i + 1);
        const z = zr ? at(zr, i) : '1';
        const row = [String(named).trim(), xNum ? numText(xt) : String(i + 1), numText(yv)];
        rows.push(sized ? row.concat(z === '' || !isFinite(+z) ? '' : numText(z)) : row);
      }
    });
    if (!rows.length) return { unsupported: 'Its series hold no numbers.' };
    if (sers.length > 1) notes.push(`The ${sized ? 'bubbles' : 'points'} of ${sers.length} series come in as one set, in one colour.`);
    const pctOf = (f) => !!f && /%/.test(String(f).split(';')[0].replace(/"[^"]*"/g, ''));
    const fix = (col, f) => { if (pctOf(f)) rows.forEach((r) => { if (r[col] !== '') r[col] = numText(+r[col] * 100) + '%'; }); };
    fix(1, fx); fix(2, fy);
    // names that repeat get a number, so each bubble keeps its own row
    const seen = {}; rows.forEach((r) => { if (seen[r[0]]) r[0] += ' (' + (++seen[r[0]]) + ')'; else seen[r[0]] = 1; });
    const xn = axTitle('b') || 'X', yn = axTitle('l') || (snames.length === 1 && !/^Series \d+$/.test(snames[0]) ? snames[0] : '') || 'Y';
    const grid = [['', xn, yn].concat(sized ? ['Bubble size'] : [])].concat(rows);
    const decs = [fx, fy].map((f) => fmtInfo(f)).map((x) => x.dec).filter((x) => x != null);
    return { type: sized ? 'bubble' : 'scatter', grid, title: titleOf(chart), combo: null, comboStack: false, decimals: decs.length ? Math.min(3, Math.max(...decs)) : null, suffix: '', notes,
      nCat: rows.length, nSer: sized ? 3 : 2, refs: [], cats: null, unnamed: !anyName && rows.length > 1 };
  }

  // Excel's own waterfall (chartEx)
  function readChartExXml(xml) {
    const root = xmlTree(xml), cs = kid(root, 'chartSpace');
    const ser = deep(cs, 'series')[0];
    if (!ser) return { unsupported: 'It has no data series.' };
    const layout = ser.a.layoutId || '';
    if (layout !== 'waterfall') return { unsupported: `It is a ${layout || 'newer'} chart, which the house style doesn’t cover.` };
    const dataId = val(ser, 'dataId') || '0';
    const data = deep(cs, 'data').find((d) => (d.a.id || '0') === dataId) || deep(cs, 'data')[0];
    const lvl = (dim) => { const l = kid(dim, 'lvl'); return l ? { fmt: l.a.formatCode, pts: kids(l, 'pt').map((p) => ({ i: +p.a.idx, v: p.t })), n: +(l.a.ptCount || 0) } : null; };
    const cat = lvl(kids(data, 'strDim').find((d) => d.a.type === 'cat') || kids(data, 'numDim').find((d) => d.a.type === 'cat'));
    const vals = lvl(kids(data, 'numDim').find((d) => d.a.type === 'val'));
    if (!vals) return { unsupported: 'Its series hold no numbers.' };
    const n = Math.max(vals.n, cat ? cat.n : 0, ...vals.pts.map((p) => p.i + 1));
    const cats = Array.from({ length: n }, (_, i) => String(i + 1)); if (cat) cat.pts.forEach((p) => { if (p.i < n) cats[p.i] = p.v; });
    const fi = fmtInfo(vals.fmt), col = Array(n).fill('');
    vals.pts.forEach((p) => { if (p.i < n && isFinite(+p.v) && p.v !== '') col[p.i] = fi.pct ? numText(+p.v * 100) + '%' : numText(p.v); });
    const txv = deep(kid(ser, 'tx'), 'v')[0], name = (txv && txv.t.trim()) || 'Series 1';
    const subs = new Set(kids(path(ser, 'layoutPr', 'subtotals'), 'idx').map((x) => +x.a.val));
    const notes = [];
    let wfTotals = 'none';
    if (subs.has(0) && subs.has(n - 1)) wfTotals = 'firstlast'; else if (subs.has(0)) wfTotals = 'first';
    const lost = [...subs].filter((i) => i !== 0 && !(i === n - 1 && subs.has(0)) && !TOTAL_RE.test(cats[i]));
    if (lost.length) notes.push('Totals in the middle need “total” in their name to stay totals: ' + lost.map((i) => cats[i]).join(', ') + '.');
    const titleNd = path(cs, 'chart', 'title');
    return { type: 'waterfall', grid: [['', name]].concat(cats.map((c, i) => [c, col[i]])), title: titleNd ? richText(titleNd) : '', combo: null, comboStack: false,
      decimals: fi.dec, suffix: fi.suffix, wfTotals, notes, nCat: n, nSer: 1 };
  }

  const relsOf = (xml) => { const out = {}; if (xml) kids(kid(xmlTree(xml), 'Relationships'), 'Relationship').forEach((r) => { out[r.a.Id] = r.a.Target; }); return out; };
  const joinPath = (base, target) => {
    if (/^\//.test(target)) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    target.split('/').forEach((p) => { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); });
    return parts.join('/');
  };
  const relsPath = (p) => p.replace(/([^/]+)$/, '_rels/$1.rels');

  // all charts in a workbook or deck, in sheet or slide order
  // cell values for a reference such as 'My sheet'!$B$2:$B$9, with each cell's number format
  async function cellReader(read, sheets) {
    const ent = (x) => x.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (m, e) => e[0] === '#'
      ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1)) : { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[e.toLowerCase()]);
    const sstX = (await read('xl/sharedStrings.xml')) || '';
    const sst = [...sstX.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => ent([...m[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')));
    const stX = (await read('xl/styles.xml')) || '';
    const codes = { 0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 14: 'd/m/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 22: 'd/m/yyyy h:mm' };
    for (const m of stX.matchAll(/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g)) codes[m[1]] = ent(m[2]);
    const xfs = ((stX.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || '').match(/<xf\b[^>]*>/g) || [];
    const fmtOf = (si) => { const x = xfs[+si || 0]; const id = x ? (x.match(/numFmtId="(\d+)"/) || [])[1] : 0; return codes[id || 0] || 'General'; };
    const raw = {}, cells = {};
    for (const sh of sheets) raw[sh.name] = (await read(sh.path)) || '';
    const grid = (name) => {
      if (cells[name]) return cells[name];
      const g = {};
      for (const m of (raw[name] || '').matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = m[3], body = m[4] || '', t = (attrs.match(/\bt="(\w+)"/) || [])[1], si = (attrs.match(/\bs="(\d+)"/) || [])[1];
        const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        let out;
        if (t === 's') out = { v: sst[+v] == null ? '' : sst[+v], num: false };
        else if (t === 'inlineStr') out = { v: ent([...body.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')), num: false };
        else if (t === 'str' || t === 'e') out = { v: v == null ? '' : ent(v), num: false };
        else if (t === 'b') out = { v: v === '1' ? 'TRUE' : 'FALSE', num: false };
        else if (v != null) out = { v: +v, num: true };
        else continue;
        out.fmt = fmtOf(si);
        g[m[1] + m[2]] = out;
      }
      return (cells[name] = g);
    };
    const cn = (c) => c.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
    const cl = (n) => { let x = ''; while (n > 0) { const m = (n - 1) % 26; x = String.fromCharCode(65 + m) + x; n = Math.floor((n - 1) / 26); } return x; };
    return (ref) => {
      const m = String(ref).trim().match(/^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
      if (!m) return null;
      const name = m[1] != null ? m[1].replace(/''/g, "'") : m[2];
      if (!(name in raw)) return null;
      const g = grid(name);
      let c1 = cn(m[3]), r1 = +m[4], c2 = m[5] ? cn(m[5]) : c1, r2 = m[6] ? +m[6] : r1;
      const out = [];
      // a block of several columns and rows: read along the longer side, from its last row or column (the labels beside the bars)
      if (r2 - r1 >= c2 - c1) for (let r = r1; r <= r2; r++) out.push(g[cl(c2) + r] || { v: '', num: false });
      else for (let c = c1; c <= c2; c++) out.push(g[cl(c) + r2] || { v: '', num: false });
      return out;
    };
  }
  async function readCharts(JSZip, buf) {
    const zip = await JSZip.loadAsync(buf);
    const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
    const isChart = (p) => /\/charts\/chart(?:Ex)?\d+\.xml$/i.test(p);
    let resolve = null;
    const where = [];   // { path, label }
    if (zip.file('ppt/presentation.xml')) {
      const pres = xmlTree(await read('ppt/presentation.xml')), prels = relsOf(await read('ppt/_rels/presentation.xml.rels'));
      const slides = kids(path(pres, 'presentation', 'sldIdLst'), 'sldId').map((s) => joinPath('ppt/presentation.xml', prels[s.a.id] || ''));
      for (let i = 0; i < slides.length; i++) {
        const rel = relsOf(await read(relsPath(slides[i])));
        const sx = (await read(slides[i])) || '';
        // charts in the order they sit in the slide's XML
        const ids = []; sx.replace(/<c(?:x)?:chart\b[^>]*\br:id="([^"]+)"|<cx:chart\b[^>]*\br:id="([^"]+)"/g, (m, a, b) => { ids.push(a || b); });
        Object.keys(rel).forEach((id) => { if (!ids.includes(id)) ids.push(id); });
        let k = 0;
        ids.forEach((id) => { const p = rel[id] && joinPath(slides[i], rel[id]); if (p && isChart(p) && !where.some((w) => w.path === p)) where.push({ path: p, label: 'Slide ' + (i + 1) + (++k > 1 ? ', chart ' + k : '') }); });
      }
    } else if (zip.file('xl/workbook.xml')) {
      const wb = xmlTree(await read('xl/workbook.xml')), wrels = relsOf(await read('xl/_rels/workbook.xml.rels'));
      const sheets = kids(path(wb, 'workbook', 'sheets'), 'sheet').map((s) => ({ name: s.a.name, path: joinPath('xl/workbook.xml', wrels[s.a.id] || '') }));
      resolve = await cellReader(read, sheets);
      for (const sh of sheets) {
        const srel = relsOf(await read(relsPath(sh.path)));
        let k = 0;
        for (const t of Object.values(srel)) {
          const p = joinPath(sh.path, t);
          if (isChart(p)) { where.push({ path: p, label: sh.name + (++k > 1 ? ', chart ' + k : ''), chartSheet: true }); continue; }   // a chart sheet
          if (!/\/drawings\/drawing\d+\.xml$/.test(p)) continue;
          const dx = (await read(p)) || '', drel = relsOf(await read(relsPath(p)));
          const ids = []; dx.replace(/<(?:c|cx):chart\b[^>]*\br:id="([^"]+)"/g, (m, a) => { ids.push(a); });
          Object.keys(drel).forEach((id) => { if (!ids.includes(id)) ids.push(id); });
          ids.forEach((id) => { const cp = drel[id] && joinPath(p, drel[id]); if (cp && isChart(cp) && !where.some((w) => w.path === cp)) where.push({ path: cp, label: sh.name + (++k > 1 ? ', chart ' + k : ''), sheet: sh.path, drawing: p, rid: id }); });
        }
      }
    }
    // charts not reached through a sheet or slide still count
    Object.keys(zip.files).filter((p) => isChart(p) && !where.some((w) => w.path === p)).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .forEach((p, i) => where.push({ path: p, label: 'Chart ' + (where.length + 1) }));
    // a chart counts once per label set: some sheets give every chart the same label
    const seen = {};
    where.forEach((w) => { seen[w.label] = (seen[w.label] || 0) + 1; });
    const out = [];
    for (const w of where) {
      const xml = await read(w.path);
      let r;
      try { r = /chartEx/i.test(w.path) ? readChartExXml(xml) : readChartXml(xml, resolve); } catch (e) { r = { unsupported: 'Its chart data couldn’t be read.' }; }
      out.push(Object.assign({ where: w.label, path: w.path, sheet: w.sheet, drawing: w.drawing, rid: w.rid, chartSheet: !!w.chartSheet }, r));
    }
    return out;
  }

  return { BUBBLE, bubbleOk, bubbleParts, bubbleGeom, bubbleFrame, onWhite, scatterRange, NOTE, horizOf, readDate, dateInfo, formatCats, DATE_FMTS, THEME, RAMPS, DISTINCT, LINE_DISTINCT, MUTED, STYLE, TYPES, toGrid, parse, parseNum, profile, suggest, colours, sequential,
    totalRow, keepSeries, yearOf, cagrCats, cagrPlan, cagrGeom, cagrGeoms, cagrArrows, CAGR_MAX, cagrSegGeom, cagrSegsOn, cagrRoom, labelDp, valueAxisFormat, withAxis, axisModeOf, catLabelPlan, CAT_ROTS, axisAutoOn, allLabelled, AXIS_MODES, grouped, periodSpan, growthText, spreadY, endSpread, SEG_LINE, plotFrame, CAGR_STYLE, sourceText, axisFormat, tickDecimals, niceStep, wfZoom,
    labelOn, endInk, LEGEND_POS, legendPosOf, stackedLegend, sideRoom, luminance, MARKER, MARKERS, markerOf, LINE_WEIGHTS, lineWeightOf, formatCode, excelFormat, HIGHLIGHT, waterfallSteps, waterfallParts, wfTotalsMode, bridges, WF, defaultTitle, formatValue, model, comboScales, comboOf, comboDefault, axisPlan, panelOf, gapOf, GAP_DEFAULT, niceCeil, buildPptx, fixChartXml, exportPptx, exportXlsx, defaults, isTimeLabel, cleanGrid, labelPlan, labelPos, LABEL_POS, POS_NAMES, isOthers, otherOf, hiList, HI_GREYS, OTHERS, chartSpec, payload, readPayload, tsv, findTables, sheetGrid, bookTitle, workbookPictures, assignPictures, exportBook, imageSize, colName, xmlTree, readChartXml, readChartExXml, readCharts, exportBeside, exportDeck, linkSeries, wfLabels, wfInk };
});
