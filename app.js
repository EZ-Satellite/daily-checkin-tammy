(function () {
  const S = window.Sheet;
  const CFG = window.APP_CONFIG;
  const DEFS = window.FIELD_DEFS;
  const $ = (sel, el = document) => el.querySelector(sel);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const params = new URLSearchParams(location.search);
  const demo = !CFG.clientId || params.has('demo') || localStorage.getItem('hc.demo') === '1';

  const state = {
    backend: null,
    model: null,
    loadedAt: 0,
    view: 'entry',
    date: S.localTodayISO(),
    form: {},
    original: {},
    range: '6w',
    historyCount: 60,
    showAll: {},
    saving: false,
    error: null,
    account: null,
    sheetName: localStorage.getItem('hc.sheetName') || CFG.sheetName,
  };

  // ---------- Outbox (saves made while offline) ----------
  const OUTBOX = 'hc.outbox';
  const outbox = {
    all() { try { return JSON.parse(localStorage.getItem(OUTBOX)) || []; } catch (_) { return []; } },
    put(iso, cells) {
      const list = this.all().filter((e) => e.iso !== iso);
      const prev = this.all().find((e) => e.iso === iso);
      const merged = new Map([...(prev ? prev.cells : []), ...cells].map((c) => [c.letter, c]));
      list.push({ iso, cells: [...merged.values()] });
      localStorage.setItem(OUTBOX, JSON.stringify(list));
    },
    remove(iso) { localStorage.setItem(OUTBOX, JSON.stringify(this.all().filter((e) => e.iso !== iso))); },
    get(iso) { return this.all().find((e) => e.iso === iso); },
  };

  // ---------- Helpers ----------
  const str = (v) => (v === null || v === undefined ? '' : String(v));
  function fmtDate(iso, opts) {
    return new Date(iso + 'T12:00:00').toLocaleDateString(undefined, opts || { weekday: 'short', month: 'short', day: 'numeric' });
  }
  function relDay(iso) {
    const d = S.diffDays(iso, S.localTodayISO());
    if (d === 0) return 'Today';
    if (d === -1) return 'Yesterday';
    if (d === 1) return 'Tomorrow';
    return d < 0 ? `${-d} days ago` : `In ${d} days`;
  }
  function toCellValue(raw, def) {
    const s = str(raw).trim();
    if (s === '') return '';
    if ((def.type === 'number' || def.type === 'dose') && /^-?\d*\.?\d+$/.test(s)) return Number(s);
    return s;
  }
  // Columns for a date: the headings that were in force for that day, or the
  // newest headings for days not in the sheet yet.
  function columnsFor(iso) {
    const day = state.model.byDate[iso];
    return day ? day.columns : state.model.columns;
  }
  function canAdd(iso) { return !!state.model.byDate[iso] || iso > state.model.lastDay.iso; }
  // Same kind of column on another day, even if it moved or was renamed.
  function sameField(col, day) {
    if (col.def.key === 'dose') return day.columns.find((c) => c.def.key === 'dose' && c.header.toLowerCase() === col.header.toLowerCase());
    if (col.def.key === 'unlabelled') return null;
    return S.colByKey(day.columns, col.def.key);
  }
  function fieldOn(col, day) {
    const c = sameField(col, day);
    return c ? str(day.values[c.letter]).trim() : '';
  }
  function lastEntry(col, iso, maxDays) {
    const days = state.model.days;
    for (let i = days.length - 1; i >= 0; i--) {
      if (days[i].iso >= iso) continue;
      if (maxDays && S.diffDays(iso, days[i].iso) > maxDays) return null;
      const v = fieldOn(col, days[i]);
      if (v !== '') return { iso: days[i].iso, v };
    }
    return null;
  }
  const norm = (v) => str(v).toLowerCase().replace(/[^a-z0-9]/g, '');
  // Most used entries lately, treating "Non Training" and "NonTraining " as one.
  function commonValues(col, iso, limit) {
    const seen = new Map();
    for (const d of state.model.days) {
      if (Math.abs(S.diffDays(iso, d.iso)) > 45) continue;
      const v = fieldOn(col, d);
      if (!v || /^steps/i.test(v)) continue;
      const e = seen.get(norm(v)) || { n: 0, forms: {} };
      e.n++;
      e.forms[v] = (e.forms[v] || 0) + 1;
      seen.set(norm(v), e);
    }
    return [...seen.values()].filter((e) => e.n > 1).sort((a, b) => b.n - a.n).slice(0, limit)
      .map((e) => Object.entries(e.forms).sort((a, b) => b[1] - a[1])[0][0]);
  }
  function isDirty() {
    return Object.keys(state.form).some((k) => str(state.form[k]) !== str(state.original[k]));
  }
  function toast(msg, kind) {
    const t = $('#toast');
    t.textContent = msg;
    t.className = 'toast show ' + (kind || '');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => (t.className = 'toast'), 2600);
  }

  // ---------- Loading ----------
  async function load(opts) {
    state.error = null;
    if (!state.backend.itemId) return renderPicker();
    if (!opts || !opts.quiet) renderLoading('Opening your tracker…');
    try {
      const range = await state.backend.loadRange(state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      state.loadedAt = Date.now();
      localStorage.setItem('hc.cache', JSON.stringify({ range, at: state.loadedAt }));
      await flushOutbox();
    } catch (e) {
      const cached = JSON.parse(localStorage.getItem('hc.cache') || 'null');
      if (cached && !state.model) {
        state.model = S.parseSheet(cached.range, DEFS);
        state.offline = true;
        toast('Offline: showing your last synced copy', 'warn');
      } else if (!state.model) {
        state.error = e.message || String(e);
        return renderError();
      } else {
        toast('Could not refresh: ' + (e.message || e), 'warn');
      }
    }
    openDate(state.date);
  }

  async function flushOutbox() {
    const items = outbox.all();
    if (!items.length) return;
    let sent = 0;
    for (const item of items) {
      try {
        const cols = columnsFor(item.iso);
        await writeDay(item.iso, item.cells.map((c) => {
          const same = cols.find((x) => x.letter === c.letter && x.header === c.header) || cols.find((x) => c.header && x.header === c.header);
          return { letter: same ? same.letter : c.letter, value: c.value };
        }));
        outbox.remove(item.iso);
        sent++;
      } catch (e) {
        break;
      }
    }
    if (sent) {
      const range = await state.backend.loadRange(state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      toast(`Synced ${sent} saved ${sent === 1 ? 'entry' : 'entries'} to Excel`, 'ok');
    }
  }

  async function refresh() {
    const range = await state.backend.loadRange(state.sheetName);
    state.model = S.parseSheet(range, DEFS);
    return state.model;
  }

  // The sheet may have been edited in Excel since it was loaded, which can
  // move rows. Check the date beside a row before touching it.
  async function rowIsStill(row, iso) {
    const v = await state.backend.dateAt(row);
    return S.isDateSerial(v) && S.serialToISO(v) === iso;
  }

  // Make sure a row exists for iso, adding weeks after the last day if needed.
  async function ensureRow(iso) {
    let m = state.model;
    if (m.byDate[iso]) {
      if (!(await rowIsStill(m.byDate[iso].row, iso))) m = await refresh();
      if (m.byDate[iso]) return m.byDate[iso].row;
    }
    if (iso <= m.lastDay.iso) throw new Error('That date has no row in the spreadsheet.');
    if (!(await rowIsStill(m.lastDay.row, m.lastDay.iso))) m = await refresh();
    for (let i = 0; i < 9 && !m.byDate[iso]; i++) {
      const isos = S.nextWeek(m.lastDay.iso);
      const twin = m.byDate[S.addDays(isos[0], -28)];
      state.backend.colourRow = twin ? twin.row : null;
      await state.backend.addDays(m.lastRow, isos, m.lastCol);
      m = await refresh();
    }
    if (!m.byDate[iso]) throw new Error('Could not add rows for that date.');
    return m.byDate[iso].row;
  }

  async function writeDay(iso, cells) {
    const before = columnsFor(iso);
    const row = await ensureRow(iso);
    // If the refresh showed that columns moved too, stop rather than guess.
    const after = columnsFor(iso);
    for (const c of cells) {
      const a = before.find((x) => x.letter === c.letter);
      const b = after.find((x) => x.letter === c.letter);
      if (a && a.header && (!b || b.header !== a.header)) throw new Error('The columns changed in Excel. Reload from Settings, then try again.');
    }
    await state.backend.writeCells(row, cells);
  }

  // ---------- Entry ----------
  function openDate(iso) {
    state.date = iso;
    const m = state.model;
    const day = m.byDate[iso];
    state.form = {};
    state.original = {};
    for (const c of columnsFor(iso)) {
      const v = day ? day.values[c.letter] : '';
      state.original[c.letter] = str(v);
      state.form[c.letter] = str(v);
    }
    // Unsynced edits for this date win over the sheet.
    const pending = outbox.get(iso);
    if (pending) for (const c of pending.cells) state.form[c.letter] = str(c.value);

    state.showAll = {};
    state.view = 'entry';
    render();
  }

  async function save() {
    if (state.saving || !canAdd(state.date)) return;
    const cells = [];
    for (const c of columnsFor(state.date)) {
      if (str(state.form[c.letter]) !== str(state.original[c.letter])) {
        cells.push({ letter: c.letter, header: c.header, value: toCellValue(state.form[c.letter], c.def) });
      }
    }
    if (!cells.length) return toast('Nothing to save');
    state.saving = true;
    renderSaveBar();
    const iso = state.date;
    // Keep a copy first: if Microsoft wants a new sign-in, the page leaves
    // and this entry is sent when it comes back.
    const earlier = outbox.get(iso);
    outbox.put(iso, cells);
    try {
      await writeDay(iso, cells);
      outbox.remove(iso);
      const range = await state.backend.loadRange(state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      state.saving = false;
      toast('Saved to Excel', 'ok');
      openDate(iso);
    } catch (e) {
      state.saving = false;
      const offline = !navigator.onLine || e instanceof TypeError;
      if (offline) {
        Object.assign(state.original, Object.fromEntries(cells.map((c) => [c.letter, str(c.value)])));
        toast('No connection. Saved on your phone and will sync later.', 'warn');
        render();
      } else {
        outbox.remove(iso);
        if (earlier) outbox.put(iso, earlier.cells);
        toast('Save failed: ' + (e.message || e), 'err');
        renderSaveBar();
      }
    }
  }

  // ---------- Rendering ----------
  function renderLoading(msg) {
    $('#main').innerHTML = `<div class="center"><div class="spinner"></div><p class="muted">${esc(msg)}</p></div>`;
    $('#tabs').hidden = true;
    $('#savebar').hidden = true;
  }
  function renderError() {
    $('#tabs').hidden = true;
    $('#savebar').hidden = true;
    $('#main').innerHTML = `
      <div class="card pad">
        <h2>Couldn't open the tracker</h2>
        <p class="muted">${esc(state.error)}</p>
        <p class="muted small">Looking in <b>${esc((state.backend.file || {}).name || 'your spreadsheet')}</b>, tab <b>${esc(state.sheetName)}</b>.</p>
        <div class="row"><button class="btn primary" id="retry">Try again</button>
        <button class="btn ghost" id="repick">Choose a spreadsheet</button></div>
      </div>`;
    $('#retry').onclick = () => location.reload();
    $('#repick').onclick = () => renderPicker();
  }
  function renderSignIn(known) {
    $('#tabs').hidden = true;
    $('#savebar').hidden = true;
    $('#main').innerHTML = `
      <div class="welcome">
        <div class="logo">✓</div>
        <h1>Tammy's Check-in</h1>
        <p class="muted">Log your check-ins straight into your Excel tracker in OneDrive.</p>
        <button class="btn primary big" id="signin">${known ? 'Continue as ' + esc(known) : 'Sign in with Microsoft'}</button>
        ${known ? '<button class="btn link" id="other">Use a different account</button>' : ''}
        <p class="muted small">The app only asks for access to your OneDrive files. Your sign-in stays on this phone.</p>
        <button class="btn link" id="trydemo">Try it with sample data</button>
      </div>`;
    $('#signin').onclick = () => (known ? state.backend.resume() : state.backend.signIn());
    if (known) $('#other').onclick = () => state.backend.signIn();
    $('#trydemo').onclick = () => { localStorage.setItem('hc.demo', '1'); location.reload(); };
  }

  // ---------- Choosing the spreadsheet ----------
  async function renderPicker(query) {
    renderLoading('Looking for your spreadsheets…');
    let files = [];
    let problem = '';
    try { files = await state.backend.listFiles(query); } catch (e) { problem = e.message || String(e); }
    const folder = (f) => {
      const p = (f.parentReference && f.parentReference.path) || '';
      return decodeURIComponent(p.split('root:')[1] || '').replace(/^\//, '') || 'OneDrive';
    };
    $('#main').innerHTML = `
      <h2 class="title">Choose your tracker</h2>
      <p class="muted small pick">Pick the spreadsheet you log in every day. You only do this once.</p>
      <form id="find" class="findbar"><input id="q" value="${esc(query || '')}" placeholder="Search by name" autocomplete="off"><button class="btn">Search</button></form>
      ${problem ? `<div class="notice warn">${esc(problem)}</div>` : ''}
      <section class="card list">${files.map((f, i) => `<button class="hrow" data-i="${i}">
        <div class="hbody"><b>${esc(f.name)}</b><div class="muted small">${esc(folder(f))}${f.lastModifiedDateTime ? ' · changed ' + esc(new Date(f.lastModifiedDateTime).toLocaleDateString(undefined, { month: 'short', day: 'numeric' })) : ''}</div></div>
        <div class="hstat">›</div></button>`).join('') || '<p class="pad muted">No Excel files found.</p>'}</section>
      ${state.model ? '<button class="btn ghost" id="cancelpick">Cancel</button>' : '<button class="btn link" id="otheracct">Use a different Microsoft account</button>'}`;
    $('#find').onsubmit = (e) => { e.preventDefault(); renderPicker($('#q').value.trim()); };
    const cancel = $('#cancelpick'); if (cancel) cancel.onclick = () => render();
    const oa = $('#otheracct'); if (oa) oa.onclick = () => state.backend.signIn();
    $('#main').querySelectorAll('[data-i]').forEach((b) => (b.onclick = () => pickFile(files[+b.dataset.i])));
  }

  async function pickFile(file) {
    renderLoading('Opening ' + file.name + '…');
    try {
      const tabs = await state.backend.listSheets(file.id);
      if (tabs.includes(CFG.sheetName)) return openTracker(file, CFG.sheetName);
      if (tabs.length === 1) return openTracker(file, tabs[0]);
      $('#main').innerHTML = `<h2 class="title">Which tab?</h2>
        <section class="card list">${tabs.map((t, i) => `<button class="hrow" data-i="${i}"><div class="hbody">${esc(t)}</div><div class="hstat">›</div></button>`).join('')}</section>
        <button class="btn ghost" id="back">Back</button>`;
      $('#main').querySelectorAll('[data-i]').forEach((b) => (b.onclick = () => openTracker(file, tabs[+b.dataset.i])));
      $('#back').onclick = () => renderPicker();
    } catch (e) {
      toast('Could not open that file: ' + (e.message || e), 'err');
      renderPicker();
    }
  }

  function openTracker(file, sheetName) {
    if (outbox.all().length && file.id !== state.backend.itemId && !confirm('Entries waiting to sync belong to the old spreadsheet and will be dropped. Continue?')) return render();
    if (file.id !== state.backend.itemId) localStorage.removeItem(OUTBOX);
    state.backend.chooseFile(file);
    state.sheetName = sheetName;
    localStorage.setItem('hc.sheetName', sheetName);
    localStorage.removeItem('hc.cache');
    state.model = null;
    return load();
  }

  function render() {
    $('#tabs').hidden = false;
    document.querySelectorAll('#tabs button').forEach((b) => b.classList.toggle('on', b.dataset.view === state.view));
    if (state.view === 'entry') renderEntry();
    else if (state.view === 'history') renderHistory();
    else renderSettings();
    window.scrollTo(0, 0);
  }

  function fieldHTML(c) {
    const d = c.def;
    const v = state.form[c.letter];
    const id = 'f_' + c.letter;
    if (d.type === 'bp') {
      const [sys, dia] = str(v).split('/');
      return `<div class="field bp" data-letter="${c.letter}">
        <label>${esc(d.label)}</label>
        <div class="bpin"><input inputmode="numeric" pattern="[0-9]*" placeholder="sys" data-bp="sys" value="${esc(sys || '')}" aria-label="${esc(d.label)} systolic">
        <span>/</span><input inputmode="numeric" pattern="[0-9]*" placeholder="dia" data-bp="dia" value="${esc(dia || '')}" aria-label="${esc(d.label)} diastolic"></div>
      </div>`;
    }
    if (d.type === 'dose') {
      const last = lastEntry(c, state.date, 60);
      const plus = /\+/.test(v + (last ? last.v : ''));
      return `<div class="field num">
        <label for="${id}">${esc(d.label)}</label>
        <input id="${id}" class="dose" data-letter="${c.letter}" inputmode="${plus ? 'text' : 'decimal'}" value="${esc(v)}" placeholder="–" autocomplete="off">
        ${last ? `<button type="button" class="lastdose" data-fill="${c.letter}" data-val="${esc(last.v)}">Last: ${esc(last.v)} · ${esc(fmtDate(last.iso))}</button>` : ''}
      </div>`;
    }
    if (d.type === 'number') {
      const hint = `<span data-hint="${c.letter}">${deltaHint(c)}</span>`;
      return `<div class="field num">
        <label for="${id}">${esc(d.label)}${hint}</label>
        <div class="numin"><input id="${id}" data-letter="${c.letter}" inputmode="decimal" value="${esc(v)}" placeholder="–">${d.unit ? `<span class="unit">${esc(d.unit)}</span>` : ''}</div>
      </div>`;
    }
    if (d.type === 'choice') {
      const opts = commonValues(c, state.date, d.chips || 6);
      return `<div class="field stack">
        <label for="${id}">${esc(d.label)}</label>
        <div class="chips">${opts.map((o) => `<button type="button" class="chip${norm(o) === norm(v) ? ' on' : ''}" data-chip="${c.letter}" data-val="${esc(o)}">${esc(o)}</button>`).join('')}</div>
        <input id="${id}" data-letter="${c.letter}" value="${esc(v)}" placeholder="Type or pick one" autocomplete="off">
      </div>`;
    }
    if (d.type === 'textarea') {
      return `<div class="field stack"><label for="${id}">${esc(d.label)}</label>
        <textarea id="${id}" data-letter="${c.letter}" rows="3" placeholder="How did today go?">${esc(v)}</textarea></div>`;
    }
    return `<div class="field stack"><label for="${id}">${esc(d.label)}</label>
      <input id="${id}" data-letter="${c.letter}" value="${esc(v)}" autocomplete="off"></div>`;
  }

  function deltaHint(c) {
    if (c.def.group !== 'body') return '';
    const cur = parseFloat(state.form[c.letter]);
    const prev = lastEntry(c, state.date, 30);
    const p = prev ? parseFloat(prev.v) : NaN;
    if (isNaN(cur) || isNaN(p)) return '';
    if (cur < p * 0.85 || cur > p * 1.15) return ` <span class="delta warn">Check this: was ${p}</span>`;
    const d = Math.round((cur - p) * 10) / 10;
    return ` <span class="delta">${d > 0 ? '+' : ''}${d} vs ${fmtDate(prev.iso, { month: 'short', day: 'numeric' })}</span>`;
  }

  function renderEntry() {
    const m = state.model;
    const iso = state.date;
    const day = m.byDate[iso];
    const cols = columnsFor(iso);
    const today = S.localTodayISO();
    const maxDate = m.lastDay.iso > S.addDays(today, 14) ? m.lastDay.iso : S.addDays(today, 14);
    let notice = '';
    if (!canAdd(iso)) notice = `<div class="notice warn">This date has no row in the spreadsheet, so it can't be filled in here.</div>`;
    else if (!day) notice = `<div class="notice">This week isn't in the spreadsheet yet. Saving will add it.</div>`;
    if (outbox.get(iso)) notice += `<div class="notice warn">Saved on this phone, waiting to sync to Excel.</div>`;

    const recent = m.days.filter((d) => Math.abs(S.diffDays(iso, d.iso)) <= 45);
    const sections = !canAdd(iso) ? '' : DEFS.groups.map((g) => {
      let list = cols.filter((c) => c.def.group === g.id);
      if (!list.length) return '';
      let more = '';
      if (g.hideUnused && !state.showAll[g.id]) {
        const active = list.filter((c) => DEFS.alwaysShow.includes(c.def.key) || str(state.form[c.letter]) !== '' || recent.some((d) => fieldOn(c, d) !== ''));
        if (active.length < list.length) {
          more = `<button type="button" class="btn small ghost wide" data-more="${g.id}">Show ${list.length - active.length} more not used lately</button>`;
          list = active;
        }
      }
      return `<section class="card"><header><h3>${esc(g.title)}</h3></header>
        <div class="fields ${g.stack ? '' : 'grid'}">${list.map(fieldHTML).join('')}</div>${more}</section>`;
    }).join('');

    $('#main').innerHTML = `
      <div class="datebar">
        <button class="iconbtn" id="prev" aria-label="Previous day">‹</button>
        <div class="datemid">
          <label class="datepick"><span class="big">${esc(fmtDate(iso))}</span>
            <input type="date" id="datein" value="${iso}" max="${maxDate}"></label>
          <div class="muted small">${relDay(iso)}${iso !== today ? ` · <a href="#" id="gotoday">Go to today</a>` : ''}</div>
        </div>
        <button class="iconbtn" id="next" aria-label="Next day" ${iso >= maxDate ? 'disabled' : ''}>›</button>
      </div>
      ${notice}
      <form id="entry" autocomplete="off">${sections}</form>
      <div class="spacer"></div>`;

    $('#prev').onclick = () => guard(() => openDate(S.addDays(iso, -1)));
    $('#next').onclick = () => guard(() => openDate(S.addDays(iso, 1)));
    $('#datein').onchange = (e) => e.target.value && guard(() => openDate(e.target.value), () => (e.target.value = iso));
    const gt = $('#gotoday');
    if (gt) gt.onclick = (e) => { e.preventDefault(); guard(() => openDate(today)); };
    $('#main').querySelectorAll('[data-more]').forEach((b) => (b.onclick = () => {
      const y = window.scrollY;
      state.showAll[b.dataset.more] = true;
      renderEntry();
      window.scrollTo(0, y);
    }));

    const form = $('#entry');
    form.addEventListener('submit', (e) => e.preventDefault());
    form.addEventListener('input', (e) => {
      const t = e.target;
      if (t.dataset.bp) {
        const wrap = t.closest('[data-letter]');
        const sys = $('[data-bp=sys]', wrap).value.trim();
        const dia = $('[data-bp=dia]', wrap).value.trim();
        state.form[wrap.dataset.letter] = sys || dia ? `${sys}/${dia}` : '';
        if (t.dataset.bp === 'sys' && sys.length >= 3) $('[data-bp=dia]', wrap).focus();
      } else if (t.dataset.letter) {
        state.form[t.dataset.letter] = t.value;
        if (t.closest('.chips') === null) {
          const chips = form.querySelectorAll(`[data-chip="${t.dataset.letter}"]`);
          chips.forEach((ch) => ch.classList.toggle('on', norm(ch.dataset.val) === norm(t.value)));
        }
        const hint = form.querySelector(`[data-hint="${t.dataset.letter}"]`);
        if (hint) hint.innerHTML = deltaHint(cols.find((c) => c.letter === t.dataset.letter));
      }
      renderSaveBar();
    });
    form.addEventListener('click', (e) => {
      const fill = e.target.closest('[data-fill]');
      if (fill) {
        const target = $('#f_' + fill.dataset.fill);
        target.value = fill.dataset.val;
        target.dispatchEvent(new Event('input', { bubbles: true }));
        return;
      }
      const ch = e.target.closest('[data-chip]');
      if (!ch) return;
      const letter = ch.dataset.chip;
      const input = $('#f_' + letter);
      const on = !ch.classList.contains('on');
      input.value = on ? ch.dataset.val : '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    renderSaveBar();
  }

  function renderSaveBar() {
    const bar = $('#savebar');
    if (state.view !== 'entry' || !canAdd(state.date)) { bar.hidden = true; return; }
    bar.hidden = false;
    const dirty = isDirty();
    const btn = $('#savebtn');
    btn.disabled = state.saving || !dirty;
    btn.textContent = state.saving ? 'Saving…' : dirty ? 'Save to Excel' : outbox.get(state.date) ? 'Waiting to sync' : 'All saved ✓';
    btn.classList.toggle('primary', dirty);
  }

  function guard(fn, onCancel) {
    if (state.view === 'entry' && isDirty() && !state.saving) {
      if (!confirm('You have unsaved changes for this day. Discard them?')) { if (onCancel) onCancel(); return; }
    }
    fn();
  }

  function sparkline(points) {
    if (points.length < 2) return '<p class="muted small">Not enough weigh-ins yet for a chart.</p>';
    const W = 340, H = 140, P = 22;
    const xs = points.map((p) => S.diffDays(p.iso, points[0].iso));
    const ys = points.map((p) => p.v);
    const minY = Math.min(...ys), maxY = Math.max(...ys);
    const spanY = maxY - minY || 1, spanX = xs[xs.length - 1] || 1;
    const X = (x) => P + (x / spanX) * (W - 2 * P);
    const Y = (y) => H - P - ((y - minY) / spanY) * (H - 2 * P);
    const avg = points.map((p, i) => {
      const win = points.filter((q) => S.diffDays(p.iso, q.iso) >= 0 && S.diffDays(p.iso, q.iso) < 7);
      return { x: xs[i], y: win.reduce((s, q) => s + q.v, 0) / win.length };
    });
    const dense = points.length > 70;
    const line = (pts) => pts.map((p, i) => `${i ? 'L' : 'M'}${X(p.x).toFixed(1)},${Y(p.y).toFixed(1)}`).join('');
    const raw = points.map((p, i) => ({ x: xs[i], y: p.v }));
    return `<svg viewBox="0 0 ${W} ${H}" class="chart" role="img" aria-label="Morning weight trend">
      <text x="${P}" y="12" class="axis">${maxY.toFixed(1)}</text>
      <text x="${P}" y="${H - 4}" class="axis">${minY.toFixed(1)}</text>
      <path d="${line(raw)}" class="raw"/>
      ${dense ? '' : raw.map((p) => `<circle cx="${X(p.x).toFixed(1)}" cy="${Y(p.y).toFixed(1)}" r="2.2" class="dot"/>`).join('')}
      <path d="${line(avg)}" class="avg"/>
    </svg>
    <div class="legend"><span class="k raw"></span>Morning weight <span class="k avg"></span>7-day average</div>`;
  }

  function renderHistory() {
    const m = state.model;
    const today = S.localTodayISO();
    const past = m.days.filter((d) => d.iso <= today);
    const all = S.plausible(past.map((d) => ({ iso: d.iso, v: S.valueByKey(d, 'wtam') })).filter((p) => typeof p.v === 'number'));
    const span = { '6w': 42, '6m': 183, all: 100000 }[state.range];
    const pts = all.filter((p) => S.diffDays(today, p.iso) < span);
    const mean = (from, to) => {
      const w = all.filter((p) => { const n = S.diffDays(today, p.iso); return n >= from && n < to; });
      return w.length ? w.reduce((a, p) => a + p.v, 0) / w.length : null;
    };
    const now = mean(0, 7), before = mean(7, 14);
    const summary = now === null ? '' : `<div class="avgline"><b>${now.toFixed(1)}</b> lb <span class="muted small">7-day average${before === null ? '' : ` · ${now - before >= 0 ? '+' : ''}${(now - before).toFixed(1)} vs the week before`}</span></div>`;
    const pending = new Set(outbox.all().map((e) => e.iso));
    const planOnly = ['nutrition', 'training', 'cardio'];
    const rows = past.slice().reverse().slice(0, state.historyCount).map((d) => {
      const g = (k) => str(S.valueByKey(d, k)).trim();
      const logged = d.columns.some((c) => !planOnly.includes(c.def.key) && str(d.values[c.letter]) !== '');
      const bits = [
        /\d/.test(g('wtam')) ? `<b>${esc(g('wtam'))}</b>${/\d/.test(g('wtpm')) ? ' / ' + esc(g('wtpm')) : ''} lb` : '',
        g('bpam') ? `BP ${esc(g('bpam'))}` : '',
        g('bgam') ? `BG ${esc(g('bgam'))}` : '',
      ].filter(Boolean).join(' · ');
      const sub = [g('nutrition'), g('training'), g('cardio'), g('notes')].filter(Boolean).map(esc).join(' · ');
      return `<button class="hrow" data-iso="${d.iso}">
        <div class="hdate"><span>${esc(fmtDate(d.iso, { weekday: 'short' }))}</span><b>${esc(fmtDate(d.iso, { month: 'short', day: 'numeric' }))}</b></div>
        <div class="hbody">${bits || `<span class="muted">${logged ? 'No weigh-in' : 'Nothing logged yet'}</span>`}<div class="muted small">${sub}</div></div>
        <div class="hstat">${pending.has(d.iso) ? '<span class="pill warn">sync</span>' : ''}›</div>
      </button>`;
    }).join('');
    $('#main').innerHTML = `
      <h2 class="title">History</h2>
      <section class="card pad">${summary}
        <div class="seg">${[['6w', '6 weeks'], ['6m', '6 months'], ['all', 'All']].map(([k, t]) => `<button data-range="${k}" class="${state.range === k ? 'on' : ''}">${t}</button>`).join('')}</div>
        ${sparkline(pts)}</section>
      <section class="card list">${rows || '<p class="pad muted">No days yet.</p>'}</section>
      ${past.length > state.historyCount ? '<button class="btn ghost big" id="older">Show older days</button>' : ''}
      <div class="spacer"></div>`;
    $('#main').querySelectorAll('.hrow').forEach((b) => (b.onclick = () => openDate(b.dataset.iso)));
    $('#main').querySelectorAll('[data-range]').forEach((b) => (b.onclick = () => { state.range = b.dataset.range; renderHistory(); }));
    const older = $('#older'); if (older) older.onclick = () => { const y = window.scrollY; state.historyCount += 90; renderHistory(); window.scrollTo(0, y); };
  }

  function renderSettings() {
    const b = state.backend;
    const ago = state.loadedAt ? Math.round((Date.now() - state.loadedAt) / 60000) : null;
    $('#main').innerHTML = `
      <h2 class="title">Settings</h2>
      <section class="card pad">
        <h3>Account</h3>
        <p>${esc(state.account || '')}${b.mode === 'demo' ? ' <span class="pill warn">sample data</span>' : ''}</p>
        ${b.mode === 'demo'
          ? `<p class="muted small">Demo mode keeps sample data on this phone only.</p>
             ${CFG.clientId ? '<button class="btn" id="leavedemo">Use my real tracker</button>' : ''}
             <button class="btn ghost" id="resetdemo">Reset sample data</button>`
          : '<button class="btn" id="signout">Sign out</button>'}
      </section>
      <section class="card pad">
        <h3>Spreadsheet</h3>
        <p>${esc((b.file || {}).name || '')}<br><span class="muted small">Tab: ${esc(state.sheetName)}</span></p>
        <div class="row">${b.mode === 'demo' ? '' : '<button class="btn" id="repick">Change spreadsheet</button>'}
        ${b.file && b.file.webUrl ? `<a class="btn ghost" href="${esc(b.file.webUrl)}" target="_blank" rel="noopener">Open in Excel</a>` : ''}</div>
        <p class="muted small">${ago === null ? '' : `Last synced ${ago < 1 ? 'just now' : ago + ' min ago'}.`} ${outbox.all().length ? `${outbox.all().length} entries waiting to sync.` : ''}</p>
        <button class="btn ghost" id="reload">Reload from Excel</button>
      </section>
      <section class="card pad">
        <h3>About</h3>
        <p class="muted small">Tammy's Check-in v${esc(CFG.version)}. Fields come from the headings in the spreadsheet, so a column added in Excel shows up here on its own.</p>
      </section>`;
    const rp = $('#repick'); if (rp) rp.onclick = () => renderPicker();
    $('#reload').onclick = () => load();
    const so = $('#signout'); if (so) so.onclick = () => confirm('Sign out of Microsoft on this phone?') && b.signOut();
    const rd = $('#resetdemo'); if (rd) rd.onclick = () => b.signOut();
    const ld = $('#leavedemo'); if (ld) ld.onclick = () => { localStorage.removeItem('hc.demo'); location.href = location.pathname; };
  }

  // ---------- Boot ----------
  async function boot() {
    document.querySelectorAll('#tabs button').forEach((btn) => {
      btn.onclick = () => guard(() => {
        if (!state.model) return;
        if (btn.dataset.view === 'entry') openDate(state.view === 'entry' ? S.localTodayISO() : state.date);
        else { state.view = btn.dataset.view; render(); renderSaveBar(); }
      });
    });
    $('#savebtn').onclick = save;
    window.addEventListener('online', () => state.model && !isDirty() && flushOutbox().then(() => state.view === 'entry' && !isDirty() && openDate(state.date)));
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible' && state.model && Date.now() - state.loadedAt > 5 * 60000 && !isDirty()) {
        load({ quiet: true });
      }
    });
    window.addEventListener('beforeunload', (e) => { if (isDirty() && !state.leaving) { e.preventDefault(); e.returnValue = ''; } });

    state.backend = demo ? new Data.DemoBackend() : new Data.GraphBackend(CFG);
    state.backend.onLeave = () => { state.leaving = true; };
    renderLoading('Starting…');
    try {
      const st = await state.backend.init();
      state.account = st.name;
      if (!st.signedIn) {
        if (!st.known) return renderSignIn();
        if (navigator.onLine) {
          if (!state.backend.canResume()) return renderSignIn(st.known);
          renderLoading('Signing you back in…');
          return await state.backend.resume();
        }
      }
      await load();
    } catch (e) {
      state.error = (e && (e.errorCode || e.message)) || String(e);
      renderError();
    }
  }

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').then((reg) => {
      reg.addEventListener('updatefound', () => {
        const nw = reg.installing;
        nw && nw.addEventListener('statechange', () => {
          if (nw.state === 'installed' && navigator.serviceWorker.controller) {
            const b = $('#updatebar');
            b.hidden = false;
            b.onclick = () => { if (!isDirty() || confirm('Discard unsaved changes and update?')) location.reload(); };
          }
        });
      });
    });
  }

  boot();
})();
