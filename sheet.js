// Pure helpers for reading the tracker layout. No network or DOM here,
// so this file can be tested on its own.
//
// Layout: column A = day, column B = date (plain values), one row per day,
// Sunday to Saturday. The heading row is repeated through the sheet and its
// columns have changed over time, so each day is read using the nearest
// heading row above it.
(function (root) {
  const DAY_LABELS = ['Sun', 'M', 'T', 'W', 'TH', 'F', 'S'];
  const DATE_COL = 1; // B

  function colToIndex(letters) {
    let n = 0;
    for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function indexToCol(i) {
    let s = '';
    i += 1;
    while (i > 0) {
      const m = (i - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      i = Math.floor((i - 1) / 26);
    }
    return s;
  }
  function parseAddress(address) {
    const ref = address.includes('!') ? address.split('!').pop() : address;
    const m = /^\$?([A-Z]+)\$?(\d+)/i.exec(ref);
    return { col: colToIndex(m[1]), row: parseInt(m[2], 10) };
  }

  // Excel serial date <-> ISO yyyy-mm-dd (dates treated as UTC days).
  function serialToISO(serial) {
    return new Date(Math.round((Math.floor(serial) - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  function isoToSerial(iso) {
    return Date.parse(iso + 'T00:00:00Z') / 86400000 + 25569;
  }
  function addDays(iso, n) {
    const d = new Date(iso + 'T00:00:00Z');
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
  }
  function diffDays(a, b) {
    return Math.round((Date.parse(a + 'T00:00:00Z') - Date.parse(b + 'T00:00:00Z')) / 86400000);
  }
  function weekday(iso) { return new Date(iso + 'T00:00:00Z').getUTCDay(); }
  function dayLabel(iso) { return DAY_LABELS[weekday(iso)]; }
  function localTodayISO() {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  }
  function isDateSerial(v) { return typeof v === 'number' && v > 30000 && v < 80000; }

  function fieldFor(heading, defs) {
    const h = heading.toLowerCase().replace(/\./g, '').replace(/\s+/g, ' ').trim();
    const f = defs.fields.find((d) => d.match.test(h));
    return f ? Object.assign({}, f) : null;
  }

  function parseSheet(range, defs) {
    const start = parseAddress(range.address);
    const values = range.values || [];
    const texts = range.text || values;
    const formulas = range.formulas || values;
    const width = values.length ? values[0].length : 0;
    const cell = (grid, r, c) => {
      const row = grid[r - start.row];
      const v = row ? row[c - start.col] : '';
      return v === undefined || v === null ? '' : v;
    };
    const lastRow = start.row + values.length - 1;
    const lastIdx = start.col + width - 1;

    let columns = null; // columns in force for the rows being read
    const days = [];
    for (let r = start.row; r <= lastRow; r++) {
      const date = cell(values, r, DATE_COL);
      if (!isDateSerial(date)) {
        const next = readHeadings(r);
        if (next) columns = next;
        continue;
      }
      if (!columns) continue;
      const vals = {};
      const dayCols = columns.slice();
      const known = new Set(columns.map((c) => c.index));
      for (let c = DATE_COL + 1; c <= lastIdx; c++) {
        const col = known.has(c) ? columns.find((x) => x.index === c) : null;
        let v = col && col.def.type === 'bp' ? cell(texts, r, c) : cell(values, r, c);
        if (typeof v === 'string') v = v.trim();
        if (col) vals[col.letter] = v;
        else if (v !== '') {
          // A value under no heading: show it rather than hide it.
          const letter = indexToCol(c);
          dayCols.push({ letter, index: c, header: '', def: Object.assign({ label: 'Column ' + letter }, defs.unlabelled) });
          vals[letter] = v;
        }
        const f = cell(formulas, r, c);
        if (typeof f === 'string' && f.startsWith('=')) vals['_f_' + indexToCol(c)] = f;
      }
      days.push({ row: r, iso: serialToISO(date), values: vals, columns: dayCols });
    }
    if (!columns || !days.length) throw new Error('This tab does not look like the daily tracker (no heading row with dates under it).');
    days.sort((a, b) => (a.iso < b.iso ? -1 : a.iso > b.iso ? 1 : a.row - b.row));

    function readHeadings(r) {
      const found = [];
      let recognised = 0;
      for (let c = DATE_COL + 1; c <= lastIdx; c++) {
        const h = String(cell(values, r, c)).trim();
        if (!h) continue;
        const f = fieldFor(h, defs);
        if (f) recognised++;
        found.push({ letter: indexToCol(c), index: c, header: h, def: f || Object.assign({ label: h }, defs.dose) });
      }
      if (recognised < 3) return null; // a banner or blank row, not headings
      const out = new Map(found.map((c) => [c.index, c]));
      for (const c of columns || []) {
        if (!defs.inherited.includes(c.def.key)) continue;
        if (found.some((n) => n.def.key === c.def.key)) continue;
        const here = out.get(c.index);
        if (!here || here.def.key === 'dose') out.set(c.index, c);
      }
      return [...out.values()].sort((a, b) => a.index - b.index);
    }

    const byDate = {};
    for (const d of days) if (!byDate[d.iso]) byDate[d.iso] = d;
    return {
      columns, // current headings, used for new days
      days,
      byDate,
      firstDay: days[0],
      lastDay: days[days.length - 1],
      lastRow: Math.max(...days.map((d) => d.row)),
      lastCol: columns[columns.length - 1].letter,
    };
  }

  function colByKey(columns, key) { return columns.find((c) => c.def.key === key) || null; }
  function valueByKey(day, key) {
    const c = colByKey(day.columns, key);
    return c ? day.values[c.letter] : '';
  }

  // Dates needed to go from the day after lastISO through the end of that
  // Sunday-to-Saturday week.
  function nextWeek(lastISO) {
    const out = [];
    let d = addDays(lastISO, 1);
    do { out.push(d); d = addDays(d, 1); } while (weekday(d) !== 0);
    return out;
  }

  // Weights far from the usual range are typing slips; leave them off charts.
  function plausible(points) {
    if (points.length < 5) return points;
    const s = points.map((p) => p.v).sort((a, b) => a - b);
    const mid = s[Math.floor(s.length / 2)];
    return points.filter((p) => p.v > mid * 0.7 && p.v < mid * 1.3);
  }

  // Stop Excel turning typed text into a formula or a date ("30-15").
  function safeCellValue(v) {
    if (typeof v === 'string' && (/^[=+\-@]/.test(v) || /^\d{1,2}[-/]\d{1,2}([-/]\d{2,4})?$/.test(v))) return "'" + v;
    return v;
  }

  const api = {
    DAY_LABELS, colToIndex, indexToCol, parseAddress, serialToISO, isoToSerial, addDays, diffDays, weekday,
    dayLabel, localTodayISO, isDateSerial, parseSheet, colByKey, valueByKey, nextWeek, plausible, safeCellValue,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Sheet = api;
})(typeof window !== 'undefined' ? window : globalThis);
