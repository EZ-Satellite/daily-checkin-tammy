// Data backends. GraphBackend talks to the Excel file in OneDrive through
// Microsoft Graph. DemoBackend keeps a sample sheet in this browser so the
// app can be tried without signing in.
(function () {
  const S = window.Sheet;
  const GRAPH = 'https://graph.microsoft.com/v1.0';

  function runsOf(cells) {
    // Group [{letter, value}] into runs of adjacent columns.
    const sorted = cells
      .map((c) => ({ ...c, i: S.colToIndex(c.letter) }))
      .sort((a, b) => a.i - b.i);
    const runs = [];
    for (const c of sorted) {
      const last = runs[runs.length - 1];
      if (last && last.end === c.i - 1) {
        last.values.push(c.value);
        last.end = c.i;
      } else runs.push({ start: c.i, end: c.i, values: [c.value] });
    }
    return runs;
  }

  class GraphBackend {
    constructor(cfg) {
      this.cfg = cfg;
      this.mode = 'graph';
      this.account = null;
      this.itemId = localStorage.getItem('hc.itemId') || null;
      try { this.file = JSON.parse(localStorage.getItem('hc.file')); } catch (_) { this.file = null; }
    }

    get redirectUri() {
      return location.origin + location.pathname.replace(/index\.html$/, '');
    }

    async init() {
      this.pca = new msal.PublicClientApplication({
        auth: { clientId: this.cfg.clientId, authority: this.cfg.authority, redirectUri: this.redirectUri },
        cache: { cacheLocation: 'localStorage' },
      });
      await this.pca.initialize();
      const res = await this.pca.handleRedirectPromise({ navigateToLoginRequestUrl: false });
      // Only use the account that signed in to this app. Another app on the
      // same web address may have left a different person's account here.
      if (res && res.account) {
        localStorage.setItem('hc.account', res.account.homeAccountId);
        sessionStorage.removeItem('hc.resuming');
      }
      const mine = localStorage.getItem('hc.account');
      this.account = (mine && this.pca.getAllAccounts().find((a) => a.homeAccountId === mine)) || null;
      if (this.account) {
        this.pca.setActiveAccount(this.account);
        localStorage.setItem('hc.hint', JSON.stringify({ user: this.account.username, tenant: this.account.tenantId }));
      }
      const hint = this.hint();
      return {
        signedIn: !!this.account,
        known: hint && hint.user,
        name: this.account ? this.account.name || this.account.username : hint && hint.user,
      };
    }

    // Who signed in here last. MSAL forgets the account when the app is fully
    // closed (unless Microsoft reports "Keep me signed in"), and Microsoft
    // ends a web app's sign-in after 24 hours. Knowing the name lets us go
    // back through Microsoft without the account picker; if the person chose
    // to stay signed in there, it usually returns with nothing to type.
    hint() {
      try { return JSON.parse(localStorage.getItem('hc.hint')); } catch (_) { return null; }
    }

    // Tried once per opening, so a problem at Microsoft cannot cause a loop.
    canResume() { return !!this.hint() && !sessionStorage.getItem('hc.resuming'); }

    async resume() {
      const hint = this.hint();
      sessionStorage.setItem('hc.resuming', '1');
      if (this.onLeave) this.onLeave();
      const req = { scopes: this.cfg.scopes, loginHint: hint.user };
      if (hint.tenant === '9188040d-6c67-4c5b-b112-36a304b66dad') req.domainHint = 'consumers';
      await this.pca.loginRedirect(req);
      return new Promise(() => {}); // page is leaving
    }

    signIn() {
      return this.pca.loginRedirect({ scopes: this.cfg.scopes, prompt: 'select_account' });
    }

    async signOut() {
      Object.keys(localStorage).filter((k) => k.startsWith('hc.')).forEach((k) => localStorage.removeItem(k));
      await this.pca.logoutRedirect({ account: this.account, postLogoutRedirectUri: this.redirectUri });
    }

    async token(force) {
      if (!navigator.onLine) throw new TypeError('No connection');
      if (!this.account) return this.resume();
      try {
        const r = await this.pca.acquireTokenSilent({ scopes: this.cfg.scopes, account: this.account, forceRefresh: !!force });
        return r.accessToken;
      } catch (e) {
        if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || '')) {
          return this.resume();
        }
        throw e;
      }
    }

    async api(method, path, body, retried) {
      const tok = await this.token(retried);
      const res = await fetch(GRAPH + path, {
        method,
        headers: Object.assign({ Authorization: 'Bearer ' + tok }, body ? { 'Content-Type': 'application/json' } : {}),
        body: body ? JSON.stringify(body) : undefined,
      });
      if (res.status === 401 && !retried) return this.api(method, path, body, true);
      if ((res.status === 429 || res.status === 503 || res.status === 504) && !retried) {
        await new Promise((r) => setTimeout(r, 1500));
        return this.api(method, path, body, true);
      }
      if (!res.ok) {
        let msg = res.status + ' ' + res.statusText;
        try { const j = await res.json(); if (j.error) msg = j.error.message || j.error.code || msg; } catch (_) {}
        const err = new Error(msg);
        err.status = res.status;
        throw err;
      }
      if (res.status === 204) return null;
      return res.json();
    }

    chooseFile(item) {
      this.itemId = item.id;
      this.file = { name: item.name, webUrl: item.webUrl };
      localStorage.setItem('hc.itemId', item.id);
      localStorage.setItem('hc.file', JSON.stringify(this.file));
    }

    // Excel files in this person's OneDrive, newest first.
    async listFiles(query) {
      const q = encodeURIComponent((query || 'xlsx').replace(/'/g, "''"));
      const r = await this.api('GET', `/me/drive/root/search(q='${q}')?$select=id,name,webUrl,lastModifiedDateTime,parentReference&$top=100`);
      return (r.value || [])
        .filter((f) => /\.xlsx$/i.test(f.name || ''))
        .sort((a, b) => ((a.lastModifiedDateTime || '') < (b.lastModifiedDateTime || '') ? 1 : -1));
    }

    async listSheets(itemId) {
      const r = await this.api('GET', `/me/drive/items/${itemId}/workbook/worksheets?$select=name,visibility`);
      return (r.value || []).filter((w) => w.visibility !== 'Hidden' && w.visibility !== 'VeryHidden').map((w) => w.name);
    }

    ws() {
      return `/me/drive/items/${this.itemId}/workbook/worksheets('${encodeURIComponent(this.sheetName)}')`;
    }

    async usedRange() {
      try {
        return await this.api('GET', this.ws() + '/usedRange(valuesOnly=false)?$select=address,values,text,formulas');
      } catch (e) {
        if (e.status === 400) return this.api('GET', this.ws() + '/usedRange(valuesOnly=false)');
        throw e;
      }
    }

    async loadRange(sheetName) {
      this.sheetName = sheetName;
      return this.usedRange();
    }

    async dateAt(row) {
      const r = await this.api('GET', this.ws() + `/range(address='B${row}')?$select=values`);
      return r.values[0][0];
    }

    async writeCells(row, cells) {
      for (const run of runsOf(cells)) {
        const addr = S.indexToCol(run.start) + row + ':' + S.indexToCol(run.end) + row;
        await this.api('PATCH', this.ws() + `/range(address='${addr}')`, { values: [run.values.map(S.safeCellValue)] });
      }
    }

    // Add rows for the given dates below `afterRow`. Inserting (rather than
    // writing over the rows below) means nothing already there is lost.
    async addDays(afterRow, isos, lastCol) {
      const a = afterRow + 1;
      const b = afterRow + isos.length;
      await this.api('POST', this.ws() + `/range(address='${a}:${b}')/insert`, { shift: 'Down' });
      await this.api('PATCH', this.ws() + `/range(address='A${a}:B${b}')`, { values: isos.map((d) => [S.dayLabel(d), S.isoToSerial(d)]) });
      await this.formatWeek(a, b, lastCol);
    }

    // Match the sheet's look: weeks cycle through four colours, so take the
    // colour from four weeks back; thin lines between days, medium around the
    // week. Formatting problems never block saving.
    async formatWeek(a, b, lastCol) {
      const block = this.ws() + `/range(address='A${a}:${lastCol}${b}')/format`;
      const quiet = (method, path, body) => this.api(method, path, body).catch(() => null);
      await quiet('PATCH', this.ws() + `/range(address='B${a}:B${b}')`, { numberFormat: Array.from({ length: b - a + 1 }, () => ['[$-409]d\\-mmm;@']) });
      const src = this.colourRow ? await quiet('GET', this.ws() + `/range(address='A${this.colourRow}')/format/fill`) : null;
      if (src && /^#[0-9a-f]{6}$/i.test(src.color || '')) await quiet('PATCH', block + '/fill', { color: src.color });
      const line = (weight) => ({ style: 'Continuous', weight, color: '#000000' });
      await quiet('PATCH', block + '/borders/InsideHorizontal', line('Thin'));
      await quiet('PATCH', block + '/borders/EdgeTop', line('Medium'));
      await quiet('PATCH', block + '/borders/EdgeBottom', line('Medium'));
    }
  }

  // ---------- Demo ----------
  const DEMO_KEY = 'hc.demoSheet';
  const DEMO_HEADERS = { C: 'WT AM', D: 'WT PM', E: 'BP ', F: 'BP PM', G: 'BG ', H: 'BG PM', I: 'HR', J: 'Nutrition', K: 'Training',
    L: 'Cardio', M: 'Dose 1', N: 'Dose 2', O: 'Dose 3', P: 'Notes' };

  function buildDemo() {
    const today = S.localTodayISO();
    const start = S.addDays(today, -S.weekday(today) - 42);
    const width = 16;
    const head = new Array(width).fill('');
    head[0] = 'Day'; head[1] = 'Date';
    for (const [l, h] of Object.entries(DEMO_HEADERS)) head[S.colToIndex(l)] = h;
    const values = [head];
    const plan = [['Training', 'Quads & Hamstrings', '25 min stairs'], ['Non Training', '', 'Outdoor walk'], ['Training', "Back & Bi's", '25 min stairs'],
      ['Training', 'Glutes', '25 min stairs'], ['Training', "Chest, Delts, Tri's", '25 min stairs'], ['Non Training', '', ''], ['Training', 'Arms & Glutes', 'Outdoor walk']];
    for (let i = 0; i < 49; i++) {
      const iso = S.addDays(start, i);
      const r = new Array(width).fill('');
      const wd = i % 7;
      r[0] = S.dayLabel(iso); r[1] = S.isoToSerial(iso);
      [r[9], r[10], r[11]] = plan[wd];
      if (iso <= today) r[2] = Math.round((141 - i * 0.05 + Math.sin(i * 1.7) * 0.9) * 10) / 10;
      if (iso < today) {
        r[3] = Math.round((145.5 - i * 0.05 + Math.cos(i * 1.3)) * 10) / 10;
        if (wd === 0) { r[4] = `${114 + (i % 5)}/${72 + (i % 4)}`; r[6] = 88 + (i % 6); r[8] = 64 + (i % 5); r[15] = 'Steps: 11,2' + (10 + i); }
        if (wd === 1 || wd === 5) r[12] = 5;
      }
      values.push(r);
    }
    return { address: `Sheet!A1:P${values.length}`, values };
  }

  class DemoBackend {
    constructor() { this.mode = 'demo'; this.itemId = 'demo'; this.file = { name: 'Sample tracker', webUrl: null }; }
    async init() { return { signedIn: true, name: 'Sample data' }; }
    signIn() {}
    async signOut() { localStorage.removeItem(DEMO_KEY); location.reload(); }
    grid() {
      let g = null;
      try { g = JSON.parse(localStorage.getItem(DEMO_KEY)); } catch (_) {}
      if (!g) { g = buildDemo(); this.save(g); }
      return g;
    }
    save(g) { localStorage.setItem(DEMO_KEY, JSON.stringify(g)); }
    async loadRange() {
      const g = this.grid();
      return { address: g.address, values: g.values, text: g.values.map((r) => r.map(String)), formulas: g.values };
    }
    async dateAt(row) { return this.grid().values[row - 1][1]; }
    async writeCells(row, cells) {
      const g = this.grid();
      for (const c of cells) g.values[row - 1][S.colToIndex(c.letter)] = c.value;
      this.save(g);
    }
    async addDays(afterRow, isos) {
      const g = this.grid();
      const width = g.values[0].length;
      g.values.splice(afterRow, 0, ...isos.map((d) => [S.dayLabel(d), S.isoToSerial(d)].concat(new Array(width - 2).fill(''))));
      g.address = `Sheet!A1:${S.indexToCol(width - 1)}${g.values.length}`;
      this.save(g);
    }
  }

  window.Data = { GraphBackend, DemoBackend, runsOf };
})();
