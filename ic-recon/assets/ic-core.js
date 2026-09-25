/*
 * ic-core.js — SOP IC-01 Intercompany Ledger Reconciliation engine.
 *
 * Browser port of the ic_recon.py engine described in the SOP. DOM-free, so the
 * same file runs in the page and under Node for the regression tests.
 *
 *   parseLedgerMatrix(matrix, fileName)  -> { ledgers, errors, warnings }
 *   run(ledgers, opts)                   -> full result (the SOP "run log" + detail)
 *
 * Amounts are signed as they appear on each ledger. For a pair (A, B) the sign
 * factor f restates book B into book A's sign: restated = f × B amount.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ICCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const TOL = 0.005;
  const round2 = (n) => Math.round((n + (n >= 0 ? 1 : -1) * 1e-9) * 100) / 100;
  const cents = (n) => Math.round(n * 100);
  const eq = (a, b) => Math.abs(a - b) < TOL;

  // ---------------------------------------------------------------- dates
  function dayFromYMD(y, m, d) { return Math.floor(Date.UTC(y, m - 1, d) / 86400000); }
  function ymd(day) {
    const dt = new Date(day * 86400000);
    return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
  }
  const pad = (n) => (n < 10 ? '0' : '') + n;
  function fmtDate(day) {
    if (day == null) return '';
    const t = ymd(day); return pad(t.m) + '/' + pad(t.d) + '/' + t.y;
  }
  function isoDate(day) {
    if (day == null) return '';
    const t = ymd(day); return t.y + '-' + pad(t.m) + '-' + pad(t.d);
  }
  const monthKey = (day) => { const t = ymd(day); return t.y * 12 + (t.m - 1); };
  function monthEnd(day) { const t = ymd(day); return dayFromYMD(t.y, t.m + 1, 1) - 1; }
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const MONTH_FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  function monLabel(day) { const t = ymd(day); return MON[t.m - 1] + ' ' + t.y; }

  function parseDateCell(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date && !isNaN(v)) return dayFromYMD(v.getFullYear(), v.getMonth() + 1, v.getDate());
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) return Math.floor(v) - 25569; // Excel serial -> unix day
      return null;
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})(?:\s.*)?$/);
    if (m) {
      let y = +m[3]; if (y < 100) y += 2000;
      const mo = +m[1], d = +m[2];
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return dayFromYMD(y, mo, d);
      return null;
    }
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return dayFromYMD(+m[1], +m[2], +m[3]);
    return null;
  }
  function parseISO(s) {
    if (!s) return null;
    return parseDateCell(String(s).trim());
  }

  function parseAmount(v) {
    if (v == null) return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim();
    if (!s) return null;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.startsWith('-')) { neg = !neg; s = s.slice(1); }
    if (!/^\d*\.?\d+$/.test(s)) return null;
    const n = parseFloat(s);
    return neg ? -n : n;
  }

  // ---------------------------------------------------------------- text
  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const lc = (s) => norm(s).toLowerCase();

  function lev(a, b) {
    if (a === b) return 0;
    const m = a.length, n = b.length;
    if (!m) return n; if (!n) return m;
    let prev = new Array(n + 1), cur = new Array(n + 1);
    for (let j = 0; j <= n; j++) prev[j] = j;
    for (let i = 1; i <= m; i++) {
      cur[0] = i;
      for (let j = 1; j <= n; j++) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      }
      [prev, cur] = [cur, prev];
    }
    return prev[n];
  }
  const sim = (a, b) => 1 - lev(a, b) / Math.max(a.length, b.length, 1);

  const ENTITY_SUFFIX = new Set(['llc', 'l.l.c', 'inc', 'inc.', 'pllc', 'pc', 'p.c', 'pa', 'corp', 'corporation', 'co', 'company', 'ltd', 'lp', 'llp', 'the', 'of', 'and', '&']);
  const TITLE_STOP = new Set(['due', 'to', 'from', 'loan', 'loans', 'related', 'party', 'parties', 'intercompany', 'inter', 'ic', 'receivable', 'payable', 'account', 'accounts', 'advance', 'advances', 'rp', 'ar', 'ap', 'notes', 'note', 'balance', 'ledger', 'report', 'transaction', 'detail', 'by', 'xls', 'xlsx', 'csv']);
  function words(s) { return lc(s).split(/[^a-z0-9&.]+/).map((w) => w.replace(/\.+$/, '')).filter(Boolean); }
  function nameTokens(name) { return words(name).filter((w) => !ENTITY_SUFFIX.has(w) && !/^\d+$/.test(w)); }
  function titleTokens(title) { return words(title).filter((w) => !TITLE_STOP.has(w) && !ENTITY_SUFFIX.has(w) && !/^\d+$/.test(w) && w.length >= 2); }

  function defaultCode(name) {
    const t = nameTokens(name);
    if (!t.length) return 'ENT';
    return t[0].replace(/[^a-z0-9]/g, '').slice(0, 3).toUpperCase() || 'ENT';
  }
  function initials(name) { return nameTokens(name).map((w) => w[0]).join('').toUpperCase(); }
  // Abbreviation letters appear in order in the name, first letter matching.
  function abbrevFits(abbr, name) {
    const s = nameTokens(name).join(' ');
    const a = abbr.toLowerCase();
    if (!s || s[0] !== a[0]) return false;
    let i = 0;
    for (const ch of s) { if (ch === a[i]) i++; if (i === a.length) return true; }
    return false;
  }

  // ---------------------------------------------------------------- parsing
  const HEADERS = {
    date: ['transaction date', 'date', 'txn date', 'trans date'],
    type: ['transaction type', 'type', 'txn type'],
    num: ['num', 'no.', 'ref no.', 'ref no', 'ref #', 'number', 'doc num', 'doc number'],
    name: ['name', 'payee', 'customer/vendor', 'vendor', 'customer'],
    memo: ['memo/description', 'description', 'memo', 'line description', 'memo/desc'],
    split: ['split account', 'split', 'offset account'],
    amount: ['amount', 'net amount', 'amt'],
    increase: ['increase'],
    decrease: ['decrease'],
    debit: ['debit', 'debits', 'dr'],
    credit: ['credit', 'credits', 'cr'],
    balance: ['balance', 'running balance', 'open balance'],
    account: ['account', 'account name', 'account full name'],
  };

  function mapHeader(row) {
    const cells = row.map((c) => lc(c));
    const used = new Set(), col = {};
    for (const pass of ['exact', 'prefix']) {
      for (const f of Object.keys(HEADERS)) {
        if (col[f] != null) continue;
        for (const cand of HEADERS[f]) {
          const idx = cells.findIndex((c, i) => !used.has(i) && c && (pass === 'exact' ? c === cand : c.startsWith(cand + ' ') || c.startsWith(cand + '/')));
          if (idx !== -1) { col[f] = idx; used.add(idx); break; }
        }
      }
    }
    return col;
  }

  function findHeaderRow(matrix) {
    for (let r = 0; r < Math.min(matrix.length, 40); r++) {
      const col = mapHeader(matrix[r] || []);
      if (col.date != null && (col.amount != null || col.increase != null || col.debit != null || col.balance != null)) return { r, col };
    }
    return null;
  }

  function firstText(row) {
    for (const c of row) { const s = norm(c); if (s) return s; }
    return '';
  }
  const nonEmpty = (row) => row.filter((c) => norm(c) !== '');

  /**
   * Parse one exported QBO report (as a 2-D array of cell values) into ledgers.
   * A file normally holds one intercompany account; several account sections
   * are supported and each becomes its own ledger.
   */
  function parseLedgerMatrix(matrix, fileName) {
    const errors = [], warnings = [];
    matrix = (matrix || []).map((r) => (Array.isArray(r) ? r : []));
    const hdr = findHeaderRow(matrix);
    if (!hdr) {
      errors.push(fileName + ': no header row with a Date column and Amount / Increase-Decrease / Debit-Credit / Balance columns was found.');
      return { ledgers: [], errors, warnings };
    }
    const { col } = hdr;
    const mode = col.amount != null ? 'amount' : col.increase != null ? 'incdec' : col.debit != null ? 'drcr' : 'balance';

    // Entity legal name = row 1 (first non-empty row above the header).
    let entity = '', reportTitle = '', period = '';
    const pre = [];
    for (let r = 0; r < hdr.r; r++) { const t = firstText(matrix[r]); if (t) pre.push(t); }
    if (pre.length) entity = pre[0];
    for (const t of pre.slice(1)) {
      if (!reportTitle && /transaction|detail|ledger|report/i.test(t)) reportTitle = t;
      else if (!period && /\d{4}/.test(t)) period = t;
    }
    if (!entity) warnings.push(fileName + ': row 1 does not hold an entity name; using the file name.');

    const sections = [];
    let cur = null, pendingTitle = '';
    const labelCols = new Set([0, 1, col.date].filter((x) => x != null));
    const open = (title) => {
      cur = { title: title || '', opening: null, openingFound: false, rows: [], totalBal: null, totalAmt: null, closed: false };
      sections.push(cur);
    };

    for (let r = hdr.r + 1; r < matrix.length; r++) {
      const row = matrix[r];
      const ne = nonEmpty(row);
      if (!ne.length) continue;
      const head = lc(firstText(row));

      const val = (f) => (col[f] != null ? row[col[f]] : null);
      const rowAmount = () => {
        if (mode === 'amount') return parseAmount(val('amount'));
        if (mode === 'incdec') {
          const i = parseAmount(val('increase')), d = parseAmount(val('decrease'));
          if (i == null && d == null) return null; return (i || 0) - (d || 0);
        }
        if (mode === 'drcr') {
          const dr = parseAmount(val('debit')), cr = parseAmount(val('credit'));
          if (dr == null && cr == null) return null; return (dr || 0) - (cr || 0);
        }
        return null;
      };

      if (/^beginning balance/.test(head) || /^opening balance/.test(head)) {
        if (!cur || cur.rows.length || cur.openingFound) open(pendingTitle);
        pendingTitle = '';
        let b = parseAmount(val('balance'));
        if (b == null) b = rowAmount();
        cur.opening = b == null ? 0 : b; cur.openingFound = true;
        continue;
      }
      if (/^total for /.test(head)) {
        if (cur) { cur.totalBal = parseAmount(val('balance')); cur.totalAmt = rowAmount(); cur.closed = true; }
        continue;
      }
      if (/^total\b/.test(head) || /(accrual|cash) basis/.test(head) || /^net income/.test(head)) continue;

      const day = parseDateCell(val('date'));
      const amt = rowAmount();
      if (day != null && (amt != null || mode === 'balance')) {
        if (!cur || cur.closed) open(pendingTitle);
        pendingTitle = '';
        cur.rows.push({
          day, date: fmtDate(day),
          type: norm(val('type')), num: norm(val('num')), name: norm(val('name')),
          memo: norm(val('memo')), split: norm(val('split')),
          amount: amt == null ? 0 : amt, balance: parseAmount(val('balance')),
          account: norm(val('account')),
          src: r + 1,
        });
        continue;
      }
      // A lone text cell in a label column = account section title.
      if (ne.length === 1 && day == null) {
        const idx = row.findIndex((c) => norm(c) !== '');
        if (labelCols.has(idx) || idx <= 2) {
          if (cur && (cur.rows.length || cur.openingFound) && !cur.closed) cur.closed = true;
          pendingTitle = norm(row[idx]);
        }
      }
    }

    const ledgers = [];
    let n = 0;
    for (const s of sections) {
      if (!s.rows.length && !s.openingFound) continue;
      n++;
      let title = s.title;
      if (!title) {
        const accts = [...new Set(s.rows.map((x) => x.account).filter(Boolean))];
        title = accts.length === 1 ? accts[0] : '';
      }
      if (!title) { title = String(fileName).replace(/\.[^.]+$/, ''); warnings.push(fileName + ': no account title row found; using the file name as the account title.'); }

      const hasBal = s.rows.some((x) => x.balance != null) || s.totalBal != null;
      if (!s.openingFound) {
        const first = s.rows.find((x) => x.balance != null);
        if (first && mode !== 'balance') { s.opening = round2(first.balance - first.amount); warnings.push(fileName + ' / ' + title + ': no "Beginning Balance" row; opening inferred from the first running balance.'); }
        else s.opening = 0;
      }
      if (mode === 'balance') {
        // Only running balance: derive each amount as the change in balance.
        let prev = s.opening;
        for (const x of s.rows) { if (x.balance != null) { x.amount = round2(x.balance - prev); prev = x.balance; } }
      }
      const statedFrom = () => {
        if (s.totalBal != null) return s.totalBal;
        for (let i = s.rows.length - 1; i >= 0; i--) if (s.rows[i].balance != null) return s.rows[i].balance;
        return hasBal ? s.opening : null;
      };
      let stated = statedFrom();
      const sum = s.rows.reduce((a, x) => a + x.amount, 0);
      let rebuilt = round2(s.opening + sum);
      let signNote = '';
      if (stated != null && !eq(rebuilt, stated) && (mode === 'incdec' || mode === 'drcr')) {
        const flipped = round2(s.opening - sum);
        if (eq(flipped, stated)) {
          s.rows.forEach((x) => { x.amount = -x.amount; });
          rebuilt = flipped;
          signNote = mode === 'incdec' ? 'Amount = Decrease − Increase (matches running balance)' : 'Amount = Credit − Debit (matches running balance)';
        }
      }
      let firstBreak = null;
      if (stated != null && !eq(rebuilt, stated)) {
        let run = s.opening;
        for (const x of s.rows) {
          run = round2(run + x.amount);
          if (x.balance != null && !eq(run, x.balance)) { firstBreak = x.src; break; }
        }
      }
      const noProof = stated == null;
      if (noProof) { stated = rebuilt; warnings.push(fileName + ' / ' + title + ': no Balance column — the closing balance cannot be proven independently.'); }
      const id = String(fileName) + (n > 1 ? '#' + n : '');
      ledgers.push({
        id, file: fileName, entityRaw: entity || String(fileName).replace(/\.[^.]+$/, ''), title,
        reportTitle, period, mode, signNote,
        opening: round2(s.opening), end: round2(stated), rebuiltEnd: rebuilt,
        ok: eq(rebuilt, stated), noProof, firstBreak,
        n: s.rows.length,
        rows: s.rows.map((x, i) => Object.assign(x, { amount: round2(x.amount), i })),
      });
    }
    if (!ledgers.length) errors.push(fileName + ': header found but no Beginning Balance or transaction rows could be read.');
    return { ledgers, errors, warnings };
  }

  // ---------------------------------------------------------------- aliases
  function parseAliases(text) {
    const out = [];
    String(text || '').split(/[\n;]+/).forEach((line) => {
      const m = line.match(/^\s*([^=]+?)\s*=\s*(.+?)\s*$/);
      if (m) out.push({ code: m[1].trim(), name: m[2].trim() });
    });
    return out;
  }

  // ---------------------------------------------------------------- entities
  function buildEntities(ledgers, aliases, codeOverrides) {
    const warnings = [];
    const list = []; // {name, code, raws:Set}
    const findByName = (nm) => {
      const t = lc(nm);
      for (const e of list) if (lc(e.name) === t) return e;
      for (const e of list) if (sim(nameTokens(e.name).join(' '), nameTokens(nm).join(' ')) >= 0.9) return e;
      return null;
    };
    const resolveRaw = (raw) => {
      for (const a of aliases) if (lc(a.code) === lc(raw)) return a.name;
      for (const a of aliases) if (sim(nameTokens(a.name).join(' '), nameTokens(raw).join(' ')) >= 0.85) return a.name;
      return raw;
    };
    for (const L of ledgers) {
      const nm = resolveRaw(L.entityRaw);
      let e = findByName(nm);
      if (!e) { e = { name: nm, code: null, raws: new Set() }; list.push(e); }
      if (lc(e.name) !== lc(L.entityRaw)) e.raws.add(L.entityRaw);
      L.entity = e.name;
    }
    const used = new Set();
    for (const e of list) {
      const al = aliases.find((a) => lc(a.name) === lc(e.name) || sim(nameTokens(a.name).join(' '), nameTokens(e.name).join(' ')) >= 0.85);
      if (codeOverrides && codeOverrides[e.name]) e.code = String(codeOverrides[e.name]).toUpperCase().trim();
      else if (al) e.code = al.code.toUpperCase();
    }
    for (const e of list) if (e.code) used.add(e.code);
    for (const e of list) {
      if (e.code) continue;
      let c = defaultCode(e.name);
      if (used.has(c)) { const ini = initials(e.name); c = ini && !used.has(ini) ? ini : c; }
      let k = 2, base = c;
      while (used.has(c)) c = base + (k++);
      e.code = c; used.add(c);
    }
    list.forEach((e) => { if (e.raws.size) warnings.push('Entity "' + [...e.raws].join('", "') + '" read as ' + e.name + ' (' + e.code + ').'); });
    return { entities: list, warnings };
  }

  // Map a text (account title or file name) to one counterparty entity.
  function mapText(text, own, entities, aliases) {
    if (!text) return null;
    const cands = entities.filter((e) => e !== own);
    // (a) alias codes / entity codes appearing as whole words
    const caps = (String(text).match(/\b[A-Z][A-Z0-9]{1,6}\b/g) || []).filter((w) => !TITLE_STOP.has(w.toLowerCase()) && !ENTITY_SUFFIX.has(w.toLowerCase()));
    for (const a of aliases) {
      const re = new RegExp('\\b' + a.code.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b', 'i');
      if (re.test(text)) {
        const e = cands.find((x) => lc(x.name) === lc(a.name) || x.code === a.code.toUpperCase());
        if (e) return { e, how: 'alias ' + a.code };
      }
    }
    // (b) fuzzy name matching, tokens weighted by how distinctive they are
    const tt = titleTokens(text);
    const df = {};
    entities.forEach((e) => new Set(nameTokens(e.name)).forEach((t) => { df[t] = (df[t] || 0) + 1; }));
    const scored = cands.map((e) => {
      let s = 0;
      for (const t of new Set(nameTokens(e.name))) {
        if (t.length < 3) continue;
        let best = 0;
        for (const w of tt) { const v = sim(t, w); if (v > best) best = v; }
        if (best >= 0.8) s += best / (df[t] || 1);
      }
      return { e, s };
    }).sort((x, y) => y.s - x.s);
    if (scored.length && scored[0].s > 0 && (scored.length === 1 || scored[0].s - scored[1].s >= 0.25)) return { e: scored[0].e, how: 'name match' };
    // (c) ALL-CAPS abbreviation
    for (const w of caps) {
      const hits = cands.filter((e) => e.code === w || initials(e.name) === w || abbrevFits(w, e.name));
      if (hits.length === 1) return { e: hits[0], how: 'abbreviation ' + w };
    }
    return null;
  }

  function mapCounterparties(ledgers, entities, aliases, overrides) {
    const warnings = [], errors = [];
    const byName = (nm) => entities.find((e) => e.name === nm);
    for (const L of ledgers) {
      L.own = byName(L.entity);
      L.cp = null; L.mapHow = '';
      if (overrides && overrides[L.id]) {
        const e = byName(overrides[L.id]);
        if (e && e !== L.own) { L.cp = e; L.mapHow = 'set manually'; continue; }
      }
      let m = mapText(L.title, L.own, entities, aliases);
      if (m) { L.cp = m.e; L.mapHow = m.how; continue; }
      const fileText = String(L.file).replace(/\.[^.]+$/, '').replace(/^[A-Za-z]{2,6}\s*-\s*/, '');
      m = mapText(fileText, L.own, entities, aliases);
      if (m) { L.cp = m.e; L.mapHow = m.how + ' (from file name)'; warnings.push(L.own.code + ' ledger "' + L.title + '" mapped to ' + L.cp.code + ' from the file name "' + L.file + '" — confirm.'); }
    }
    // (d) elimination
    let changed = true;
    while (changed) {
      changed = false;
      for (const E of entities) {
        const mine = ledgers.filter((L) => L.own === E);
        const unmapped = mine.filter((L) => !L.cp);
        if (!unmapped.length) continue;
        const taken = new Set(mine.filter((L) => L.cp).map((L) => L.cp));
        const free = entities.filter((F) => F !== E && !taken.has(F));
        const backing = free.filter((F) => ledgers.some((L) => L.own === F && L.cp === E));
        let pick = null;
        if (unmapped.length === 1 && backing.length === 1) pick = backing[0];
        else if (unmapped.length === 1 && free.length === 1) pick = free[0];
        if (pick) {
          const L = unmapped[0];
          L.cp = pick; L.mapHow = 'inferred by elimination';
          warnings.push(E.code + ' ledger "' + L.title + '" (' + L.file + ') has no recognisable counterparty — inferred by elimination as ' + pick.name + ' (' + pick.code + '). Check against the file name and account title.');
          changed = true;
        }
      }
    }
    for (const L of ledgers) if (!L.cp) errors.push('Cannot map account title "' + L.title + '" in ' + L.file + ' (' + L.own.code + ') to a counterparty. Add an alias (CODE=Full Legal Name) or pick the counterparty manually.');
    return { warnings, errors };
  }

  // ---------------------------------------------------------------- payee
  const GENERIC = new Set(('transfer transfers xfer mobile online internet banking from to payment payments pmt ach debit credit deposit ' +
    'withdrawal check chk checking savings bank card the and for inc llc corp com www wire recharge recharges reimbursement reimb due ' +
    'intercompany journal entry net off class realloc reallocation reclass paid pay on behalf fee of per ref ppd ccd web id co ' +
    'jan feb mar apr may jun jul aug sep sept oct nov dec january february march april june july august september october november december').split(/\s+/));
  function payeeTokens(row, entityWords) {
    const out = new Set();
    for (const src of [row.name, row.memo]) {
      for (const w of words(src)) {
        if (w.length < 3 || /\d/.test(w) || GENERIC.has(w) || entityWords.has(w)) continue;
        out.add(w);
      }
    }
    return out;
  }
  function samePayee(ta, tb) {
    for (const a of ta) for (const b of tb) if (a === b || (a.length >= 4 && b.length >= 4 && sim(a, b) >= 0.85)) return true;
    return false;
  }
  function payeeLabel(row) { return row.name || (row.memo || '').slice(0, 40) || row.type || 'item'; }

  // ---------------------------------------------------------------- matching
  function matchRows(A, B, f, maxDays) {
    const idx = new Map();
    B.forEach((b, j) => { const k = cents(f * b.amount); if (!idx.has(k)) idx.set(k, []); idx.get(k).push(j); });
    const cand = [];
    A.forEach((a, i) => {
      const list = idx.get(cents(a.amount)); if (!list) return;
      for (const j of list) { const d = Math.abs(a.day - B[j].day); if (d <= maxDays) cand.push([d, a.day, i, j]); }
    });
    cand.sort((x, y) => x[0] - y[0] || x[1] - y[1] || x[2] - y[2] || x[3] - y[3]);
    const ua = new Set(), ub = new Set(), pairs = [];
    for (const [d, , i, j] of cand) { if (ua.has(i) || ub.has(j)) continue; ua.add(i); ub.add(j); pairs.push([i, j, d]); }
    return { pairs, usedA: ua, usedB: ub };
  }

  // Find subsets (2–3 items, same month, same sign) of `pool` summing to target.
  function findCombo(target, pool) {
    const n = pool.length;
    for (let x = 0; x < n; x++) for (let y = x + 1; y < n; y++) {
      if (eq(pool[x].v + pool[y].v, target)) return [pool[x], pool[y]];
    }
    if (n > 60) return null;
    for (let x = 0; x < n; x++) for (let y = x + 1; y < n; y++) for (let z = y + 1; z < n; z++) {
      if (eq(pool[x].v + pool[y].v + pool[z].v, target)) return [pool[x], pool[y], pool[z]];
    }
    return null;
  }

  // Rows in one book that net to $0 among themselves (class / reallocation JEs).
  function internalNetZero(rows, unmatchedIdx) {
    const out = new Set();
    const groups = new Map();
    for (const i of unmatchedIdx) {
      const r = rows[i];
      if (r.num) { const k = r.day + '|#' + r.num; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(i); }
    }
    for (const g of groups.values()) if (g.length >= 2 && eq(g.reduce((s, i) => s + rows[i].amount, 0), 0)) g.forEach((i) => out.add(i));
    const cls = new Map();
    for (const i of unmatchedIdx) {
      if (out.has(i)) continue;
      const r = rows[i];
      if (/\b(class|realloc|reallocation|reclass)\b/i.test(r.memo + ' ' + r.name + ' ' + r.num)) { const k = r.day; if (!cls.has(k)) cls.set(k, []); cls.get(k).push(i); }
    }
    for (const g of cls.values()) if (g.length >= 2 && eq(g.reduce((s, i) => s + rows[i].amount, 0), 0)) g.forEach((i) => out.add(i));
    return out;
  }

  // ---------------------------------------------------------------- classification of accounts
  function accountClass(L, override) {
    if (override === 'receivable' || override === 'payable') return override;
    const t = lc(L.title);
    if (/\b(receivable|due from|loan to|loans to|advances? to)\b/.test(t) && !/\bdue (to ?\/ ?from|from ?\/ ?to)\b/.test(t) && !/payable|due to\b/.test(t)) return 'receivable';
    if (/\b(payable|due to|loan from|loans from|advances? from)\b/.test(t) && !/\bdue (to ?\/ ?from|from ?\/ ?to)\b/.test(t) && !/receivable|due from/.test(t)) return 'payable';
    return 'unknown';
  }
  // Sign that means "debit" on this ledger (SOP 5.4).
  function debitSign(L, klass, override) {
    if (override === '+' || override === 1) return { sign: 1, how: 'set manually' };
    if (override === '-' || override === -1) return { sign: -1, how: 'set manually' };
    if (klass === 'receivable') return { sign: 1, how: 'receivable account (debit balance natural)' };
    if (klass === 'payable') return { sign: -1, how: 'payable account (credit balance natural)' };
    let vote = 0, n = 0;
    for (const r of L.rows) {
      if (!r.amount) continue;
      const t = lc(r.type), m = lc(r.memo + ' ' + r.name);
      const paid = /^(expense|check|bill payment|bill payment \(check\)|credit card expense|cash expense)/.test(t) || /\b(mobile|online|internet)? ?transfer to\b|\bmobile to\b|\bpaid\b/.test(m);
      const received = /^(deposit|receive payment|sales receipt)/.test(t) || /\btransfer from\b|\bmobile from\b/.test(m);
      if (paid && !received) { vote += Math.sign(r.amount); n++; }
      else if (received && !paid) { vote -= Math.sign(r.amount); n++; }
    }
    if (n && vote !== 0) return { sign: vote > 0 ? 1 : -1, how: 'inferred from ' + n + ' cash payments/receipts on the ledger' };
    return { sign: 1, how: 'default (positive = debit) — verify', weak: true };
  }

  // ---------------------------------------------------------------- run
  /**
   * opts: { periodEnd:'YYYY-MM-DD', maxDays, aliases:[{code,name}], combos:true,
   *         cpOverrides:{ledgerId: entityName}, codeOverrides:{entityName: code},
   *         classOverrides:{ledgerId: 'receivable'|'payable'}, drOverrides:{ledgerId:'+'|'-'},
   *         categoryOverrides:{missingKey:{category, reason}} }
   */
  function run(ledgersIn, opts) {
    opts = opts || {};
    const maxDays = opts.maxDays == null ? 7 : +opts.maxDays;
    const aliases = opts.aliases || [];
    const warnings = [], errors = [], stops = [];
    const ledgers = ledgersIn.map((L) => Object.assign({}, L));

    const ent = buildEntities(ledgers, aliases, opts.codeOverrides);
    warnings.push(...ent.warnings);
    const entities = ent.entities;
    const mp = mapCounterparties(ledgers, entities, aliases, opts.cpOverrides);
    warnings.push(...mp.warnings); errors.push(...mp.errors);
    mp.errors.forEach((e) => stops.push(e));

    for (const L of ledgers) {
      if (!L.ok) stops.push(L.file + ': rebuilt balance ' + fmtMoney(L.rebuiltEnd) + ' ≠ stated ' + fmtMoney(L.end) + (L.firstBreak ? ' (running balance first breaks at source row ' + L.firstBreak + ')' : '') + '. Fix the file before relying on this pair.');
      L.klass = accountClass(L, (opts.classOverrides || {})[L.id]);
      L.dr = debitSign(L, L.klass, (opts.drOverrides || {})[L.id]);
    }

    // Period end
    let latest = null;
    ledgers.forEach((L) => L.rows.forEach((r) => { if (latest == null || r.day > latest) latest = r.day; }));
    let periodEnd = parseISO(opts.periodEnd);
    if (periodEnd == null) {
      periodEnd = latest != null ? monthEnd(latest) : dayFromYMD(new Date().getFullYear(), new Date().getMonth() + 1, 0);
      warnings.push('Period end not given — defaulted to ' + fmtDate(periodEnd) + ' (month-end of the latest transaction). Pass it explicitly.');
    }
    const openMonth = monthKey(periodEnd);

    // Group ledgers into pairs (merge duplicates of the same entity/counterparty)
    const groups = new Map();
    for (const L of ledgers) {
      if (!L.cp) continue;
      const k = L.own.name + '→' + L.cp.name;
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(L);
    }
    const book = new Map();
    for (const [k, list] of groups) {
      if (list.length === 1) { book.set(k, list[0]); continue; }
      const m = Object.assign({}, list[0], {
        id: list.map((x) => x.id).join(' + '), file: list.map((x) => x.file).join(' + '),
        title: list.map((x) => x.title).join(' + '),
        opening: round2(list.reduce((s, x) => s + x.opening, 0)), end: round2(list.reduce((s, x) => s + x.end, 0)),
        rebuiltEnd: round2(list.reduce((s, x) => s + x.rebuiltEnd, 0)), ok: list.every((x) => x.ok),
        rows: [].concat(...list.map((x) => x.rows.map((r) => Object.assign({}, r, { srcFile: x.file })))).sort((a, b) => a.day - b.day || a.src - b.src),
      });
      m.rows.forEach((r, i) => { r.i = i; }); m.n = m.rows.length;
      warnings.push(list[0].own.code + ' has ' + list.length + ' ledgers against ' + list[0].cp.code + ' — combined for the reconciliation (' + m.file + ').');
      book.set(k, m);
    }

    const entityWords = new Set();
    entities.forEach((e) => { nameTokens(e.name).forEach((w) => entityWords.add(w)); entityWords.add(e.code.toLowerCase()); });

    const pairs = [], unpaired = [];
    const seen = new Set();
    const ents = entities.slice().sort((a, b) => (a.code < b.code ? -1 : a.code > b.code ? 1 : 0));
    for (let x = 0; x < ents.length; x++) for (let y = x + 1; y < ents.length; y++) {
      const EA = ents[x], EB = ents[y];
      const LA = book.get(EA.name + '→' + EB.name), LB = book.get(EB.name + '→' + EA.name);
      if (LA) seen.add(LA); if (LB) seen.add(LB);
      if (LA && LB) pairs.push(reconcilePair(EA, EB, LA, LB, { maxDays, openMonth, periodEnd, combos: opts.combos !== false, entityWords }));
      else if (LA || LB) {
        const L = LA || LB;
        unpaired.push({ ledger: L, own: L.own, cp: L.cp });
        stops.push('Pair ' + EA.code + ' ↔ ' + EB.code + ' not reconciled – counterparty ledger not provided (' + L.cp.name + '\'s ledger for ' + L.own.name + '). Request the missing file.');
      }
    }

    // Cross-pair misposting search (SOP 5.2, first check)
    const allUnmatched = [];
    pairs.forEach((P) => P.missing.forEach((m) => allUnmatched.push({ P, m })));
    const misposts = [];
    for (let a = 0; a < allUnmatched.length; a++) {
      const u = allUnmatched[a];
      if (u.m.misposted) continue;
      for (let b = 0; b < allUnmatched.length; b++) {
        const v = allUnmatched[b];
        if (v.P === u.P || v.m.misposted || a === b) continue;
        if (!eq(Math.abs(u.m.amountRec), Math.abs(v.m.amountRec)) || Math.abs(u.m.day - v.m.day) > Math.max(7, maxDays)) continue;
        // common entity E: records one item and is the missing side of the other
        let E = null, moved = null, other = null;
        if (u.m.recordedIn === v.m.missingFrom) { E = u.m.recordedIn; moved = u; other = v; }
        else if (v.m.recordedIn === u.m.missingFrom) { E = v.m.recordedIn; moved = v; other = u; }
        if (!E) continue;
        const target = other.m.recordedIn; // the entity E should have booked against
        u.m.misposted = v.m.misposted = true;
        misposts.push({ E, moved, other, target });
        break;
      }
    }

    // Classification (Genuine / Timing / Misposted) and evidence
    const codeOf = (nm) => (entities.find((e) => e.name === nm) || {}).code || nm;
    for (const P of pairs) for (const m of P.missing) classify(P, m, openMonth, entityWords);
    for (const mp of misposts) {
      const eCode = codeOf(mp.E), tCode = codeOf(mp.target);
      const wrongCp = mp.moved.m.missingFrom;
      mp.moved.m.category = 'Misposted';
      mp.moved.m.evidence = eCode + ' booked this ' + fmtMoney(Math.abs(mp.moved.m.amountRec)) + ' against its ' + codeOf(wrongCp) + ' intercompany account; the same amount (' + fmtDate(mp.other.m.day) + ') is recorded by ' + tCode + ' against ' + eCode + ' and missing from ' + eCode + '\'s ' + tCode + ' account. Reclass in ' + eCode + '.';
      mp.other.m.category = 'Misposted';
      mp.other.m.evidence = 'Counterpart of the ' + eCode + ' misposting on ' + fmtDate(mp.moved.m.day) + ' (' + mp.moved.P.label + '). Cleared by the reclass in ' + eCode + ' — no separate entry.';
      mp.other.m.clearedBy = mp.moved.m;
      mp.moved.m.reclass = { entity: mp.E, fromCp: wrongCp, toCp: mp.target, otherPair: mp.other.P, otherItem: mp.other.m };
    }
    // Manual category overrides
    const co = opts.categoryOverrides || {};
    for (const P of pairs) for (const m of P.missing) {
      const o = co[m.key];
      if (o && o.category && o.category !== m.category) { m.categoryEngine = m.category; m.category = o.category; m.evidence = (o.reason ? o.reason + ' ' : '') + '[Override: engine said ' + m.categoryEngine + ']'; }
      else if (o && o.reason) m.evidence = o.reason;
    }

    // Register (consolidated missing list)
    const missing = [];
    pairs.forEach((P) => P.missing.forEach((m) => missing.push(m)));
    missing.sort((a, b) => (a.pairLabel < b.pairLabel ? -1 : a.pairLabel > b.pairLabel ? 1 : 0) || a.day - b.day || a.seq - b.seq);
    missing.forEach((m, i) => { m.no = i + 1; });

    // Proposed JEs
    const jes = buildJEs(missing, pairs, book, entities, periodEnd, openMonth, entityWords);
    for (const je of jes) if (je.review) stops.push('JE ' + je.no + ' (' + je.entityCode + ', ' + fmtMoney(je.amount) + '): ' + je.review + ' — reviewer must confirm before it is drafted as final.');

    // Pair status + findings
    for (const P of pairs) finalizePair(P);
    pairs.forEach((P) => {
      if (!eq(P.openDiff, 0)) stops.push(P.label + ': opening balances differ by ' + fmtMoney(P.openDiff) + '. Does a prior-period reconciliation exist?');
      if (!eq(P.unreconciled, 0)) stops.push(P.label + ': unreconciled difference ' + fmtMoney(P.unreconciled) + ' remains after adjustments. Keep looking (SOP 5.2) — never force it to zero.');
      if (P.factorWarn) warnings.push(P.label + ': ' + P.factorBasis + ' Verify manually by rebuilding a few known cash transfers.');
    });

    const observations = buildObservations(pairs, unpaired, ledgers, entities, misposts, allUnmatched);
    const totals = {
      count: missing.length,
      total: round2(missing.reduce((s, m) => s + Math.abs(m.amountRec), 0)),
      genuine: round2(missing.filter((m) => m.category === 'Genuine').reduce((s, m) => s + Math.abs(m.amountRec), 0)),
      timing: round2(missing.filter((m) => m.category === 'Timing').reduce((s, m) => s + Math.abs(m.amountRec), 0)),
      misposted: round2(missing.filter((m) => m.category === 'Misposted').reduce((s, m) => s + Math.abs(m.amountRec), 0)),
      absVariance: round2(pairs.reduce((s, P) => s + Math.abs(P.variance), 0)),
    };
    const allTie = pairs.length > 0 && pairs.every((P) => eq(P.unreconciled, 0));
    const keyFindings = buildKeyFindings(pairs, missing, totals, allTie, unpaired, observations, jes);

    return {
      periodEnd, periodEndStr: fmtDate(periodEnd), openMonth, openMonthLabel: monLabel(periodEnd), maxDays,
      entities, ledgers, pairs, unpaired, missing, jes, observations, totals, allTie,
      keyFindings, warnings, errors, stops, misposts,
    };
  }

  function fmtMoney(n) {
    const s = Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return n < -0.004 ? '(' + s + ')' : s;
  }
  function usd(n) { return '$' + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }

  function reconcilePair(EA, EB, LA, LB, ctx) {
    const label = EA.code + ' ↔ ' + EB.code;
    const tab = EA.code + '-' + EB.code + ' Recon';
    const A = LA.rows, B = LB.rows;
    // Sign factor (SOP Step 4)
    let f, basis, factorWarn = false;
    const oa = LA.opening, ob = LB.opening;
    const bothZero = eq(oa, 0) && eq(ob, 0);
    if (!bothZero && eq(oa, ob)) { f = 1; basis = 'Opening balances A = B → factor +1 (same-sign presentation).'; }
    else if (!bothZero && eq(oa, -ob)) { f = -1; basis = 'Opening balances A = −B → factor −1 (opposite-sign presentation).'; }
    else {
      const p = matchRows(A, B, 1, ctx.maxDays).pairs.length, m = matchRows(A, B, -1, ctx.maxDays).pairs.length;
      f = m > p ? -1 : 1;
      if (p === m && (A.length || B.length)) { const ce = eq(LA.end, -LB.end); f = ce ? -1 : 1; }
      basis = (bothZero ? 'Opening balances are both zero' : 'Opening balances agree under neither sign') + ' — factor ' + (f > 0 ? '+1' : '−1') + ' chosen by best match count (+1: ' + p + ' matches, −1: ' + m + ').';
      factorWarn = true;
      if (!A.length && !B.length) { f = eq(LA.end, -LB.end) && !eq(LA.end, 0) ? -1 : 1; basis = 'No activity in either book — factor ' + (f > 0 ? '+1' : '−1') + ' from closing balances.'; factorWarn = !eq(LA.end, f * LB.end); }
    }
    const mr = matchRows(A, B, f, ctx.maxDays);
    const lines = []; // detail lines for the pair tab
    for (const [i, j, d] of mr.pairs) {
      const a = A[i], b = B[j];
      const cross = monthKey(a.day) !== monthKey(b.day);
      lines.push({ a, b, status: d ? 'Matched – date diff' : 'Matched', dateDiff: d, cross, note: d ? (d + ' day(s) apart' + (cross ? ' — CROSSES MONTH-END' : '')) : '' });
    }
    let ua = A.map((_, i) => i).filter((i) => !mr.usedA.has(i));
    let ub = B.map((_, j) => j).filter((j) => !mr.usedB.has(j));

    // Internal nets-to-zero entries (no mirror required)
    const intA = internalNetZero(A, ua), intB = internalNetZero(B, ub);
    intA.forEach((i) => lines.push({ a: A[i], b: null, status: 'Internal – nets to $0', note: 'Class/reallocation entry netting to $0 inside ' + EA.code + ' — no mirror required.' }));
    intB.forEach((j) => lines.push({ a: null, b: B[j], status: 'Internal – nets to $0', note: 'Class/reallocation entry netting to $0 inside ' + EB.code + ' — no mirror required.' }));
    ua = ua.filter((i) => !intA.has(i)); ub = ub.filter((j) => !intB.has(j));

    // Combined postings (one line vs 2–3 lines, same month)
    if (ctx.combos) {
      const tryCombos = (singles, pool, singleSide) => {
        const usedS = new Set(), usedP = new Set();
        for (const s of singles) {
          const sv = singleSide === 'A' ? A[s].amount : f * B[s].amount;
          const sm = monthKey(singleSide === 'A' ? A[s].day : B[s].day);
          const cand = pool.filter((p) => !usedP.has(p)).map((p) => ({ p, v: singleSide === 'A' ? f * B[p].amount : A[p].amount, day: singleSide === 'A' ? B[p].day : A[p].day }))
            .filter((c) => monthKey(c.day) === sm && Math.sign(c.v) === Math.sign(sv) && Math.abs(c.v) < Math.abs(sv));
          if (cand.length < 2) continue;
          const combo = findCombo(sv, cand);
          if (combo) { usedS.add(s); combo.forEach((c) => usedP.add(c.p)); groupsOut.push({ single: s, parts: combo.map((c) => c.p), side: singleSide }); }
        }
        return { usedS, usedP };
      };
      const groupsOut = [];
      const r1 = tryCombos(ua, ub, 'A');
      ua = ua.filter((i) => !r1.usedS.has(i)); ub = ub.filter((j) => !r1.usedP.has(j));
      const r2 = tryCombos(ub, ua, 'B');
      ub = ub.filter((j) => !r2.usedS.has(j)); ua = ua.filter((i) => !r2.usedP.has(i));
      for (const g of groupsOut) {
        const n = g.parts.length;
        if (g.side === 'A') {
          g.parts.forEach((p, k) => lines.push({ a: k === 0 ? A[g.single] : null, b: B[p], status: 'Matched – combined', comboHead: k === 0, note: k === 0 ? 'One ' + EA.code + ' line = ' + n + ' ' + EB.code + ' lines (combined posting)' : 'Part of combined posting with ' + EA.code + ' ' + A[g.single].date }));
        } else {
          g.parts.forEach((p, k) => lines.push({ a: A[p], b: k === 0 ? B[g.single] : null, status: 'Matched – combined', comboHead: k === 0, note: k === 0 ? 'One ' + EB.code + ' line = ' + n + ' ' + EA.code + ' lines (combined posting)' : 'Part of combined posting with ' + EB.code + ' ' + B[g.single].date }));
        }
      }
    }

    const missing = [];
    let seq = 0;
    const pairLabel = label;
    for (const i of ua) {
      const a = A[i];
      const m = { key: label + '|A|' + a.i + '|' + a.src, pairLabel, seq: seq++, day: a.day, date: a.date, side: 'A', row: a, ledger: LA,
        recordedIn: EA.name, recordedCode: EA.code, missingFrom: EB.name, missingCode: EB.code,
        amountRec: a.amount, amountA: a.amount, postAmount: round2(f * a.amount), postLedger: LB, name: a.name, memo: a.memo, type: a.type };
      missing.push(m);
      lines.push({ a, b: null, status: 'Missing in ' + EB.code, m });
    }
    for (const j of ub) {
      const b = B[j];
      const m = { key: label + '|B|' + b.i + '|' + b.src, pairLabel, seq: seq++, day: b.day, date: b.date, side: 'B', row: b, ledger: LB,
        recordedIn: EB.name, recordedCode: EB.code, missingFrom: EA.name, missingCode: EA.code,
        amountRec: b.amount, amountA: round2(f * b.amount), postAmount: round2(f * b.amount), postLedger: LA, name: b.name, memo: b.memo, type: b.type };
      missing.push(m);
      lines.push({ a: null, b, status: 'Missing in ' + EA.code, m });
    }
    lines.forEach((l) => { l.sortDay = Math.min(l.a ? l.a.day : 1e9, l.b ? l.b.day : 1e9); l.sortSrc = l.a ? l.a.src : l.b.src + 0.5; });
    // keep combined groups together
    let gid = 0; let lastHead = null;
    lines.forEach((l) => { if (l.status === 'Matched – combined') { if (l.comboHead) { lastHead = l; l.g = ++gid; } else { l.g = gid; l.sortDay = lastHead.sortDay; l.sortSrc = lastHead.sortSrc + 0.001 * (l.a ? l.a.src : l.b.src); } } });
    lines.sort((x, y) => x.sortDay - y.sortDay || x.sortSrc - y.sortSrc);

    const P = {
      label, tab, EA, EB, LA, LB, f, factorBasis: basis, factorWarn,
      aEnd: LA.end, bEnd: LB.end, aOpen: LA.opening, bOpen: LB.opening,
      lines, missing, dormant: !A.length && !B.length,
      matched: mr.pairs.length, dateDiff: mr.pairs.filter((p) => p[2] > 0).length,
      combined: lines.filter((l) => l.status === 'Matched – combined').length,
      internal: intA.size + intB.size,
    };
    P.bRestated = round2(f * LB.end);
    P.variance = round2(LA.end - P.bRestated);
    P.openDiff = round2(LA.opening - f * LB.opening);
    return P;
  }

  function classify(P, m, openMonth, entityWords) {
    m.missingLedger = m.side === 'A' ? P.LB : P.LA;
    const other = m.missingLedger.rows;
    const f = P.f;
    // direction in the missing book's sign
    const dirInMissing = Math.sign(m.postAmount);
    const tItem = payeeTokens(m.row, entityWords);
    let later = null;
    for (const r of other) {
      if (r.day <= m.day || Math.sign(r.amount) !== dirInMissing) continue;
      if (!samePayee(tItem, payeeTokens(r, entityWords))) continue;
      if (!later || r.day < later.day) later = r;
    }
    m.laterSame = later;
    const mk = monthKey(m.day);
    if (mk < openMonth) {
      m.category = 'Genuine';
      m.evidence = 'Dated ' + m.date + ' in a closed month (' + monLabel(m.day) + '); ' + m.missingCode + ' has not recorded it' + (later ? ' and booked the later ' + later.date + ' ' + payeeLabel(later) + ' item' : '') + '.';
    } else if (later) {
      m.category = 'Genuine';
      m.evidence = m.missingCode + ' booked the later ' + later.date + ' ' + payeeLabel(later) + ' item (' + fmtMoney(later.amount) + ') but skipped this one.';
    } else {
      m.category = 'Timing';
      m.evidence = 'Open month (' + monLabel(m.day) + '); ' + m.missingCode + ' has not yet recorded any later ' + (tItem.size ? payeeLabel(m.row) + ' ' : '') + 'item in the same direction — book before close.';
    }
    void f;
  }

  // ---------------------------------------------------------------- journal entries
  function offsetFor(m, L, entityWords, icSide) {
    const t = payeeTokens(m.row, entityWords);
    const counts = new Map();
    for (const r of L.rows) {
      if (!r.split || /^-?split-?$/i.test(r.split)) continue;
      if (!t.size || !samePayee(t, payeeTokens(r, entityWords))) continue;
      counts.set(r.split, (counts.get(r.split) || 0) + 1);
    }
    if (counts.size) {
      const best = [...counts.entries()].sort((a, b) => b[1] - a[1])[0][0];
      return { account: best, how: 'as ' + L.own.code + ' booked earlier ' + payeeLabel(m.row) + ' items' };
    }
    const txt = lc(m.memo + ' ' + m.name + ' ' + m.type);
    const transferLike = /transfer|xfer|mobile (to|from)|wire/.test(txt) || /^transfer|^deposit/.test(lc(m.type));
    if (transferLike) return { account: 'Bank (confirm on ' + L.own.code + ' bank statement)', how: 'cash transfer — check the bank statement' };
    if (icSide === 'Dr') return { account: 'Bank (confirm on ' + L.own.code + ' bank statement)', how: L.own.code + ' paid on behalf of ' + L.cp.code + ' — check the bank statement' };
    return { account: 'Expense – ' + (payeeLabel(m.row) || 'vendor') + ' (confirm account)', how: 'recharge — no earlier item from this payee to copy the account from' };
  }

  function buildJEs(missing, pairs, book, entities, periodEnd, openMonth) {
    const entityWords = new Set();
    entities.forEach((e) => { nameTokens(e.name).forEach((w) => entityWords.add(w)); entityWords.add(e.code.toLowerCase()); });
    const jes = [];
    const lineFor = (L, signed, account, memo, link) => {
      const isDr = Math.sign(signed) === L.dr.sign;
      return { account, side: isDr ? 'Dr' : 'Cr', amount: round2(Math.abs(signed)), memo, link };
    };
    for (const m of missing) {
      if (m.clearedBy) { m.jeText = 'Cleared by reclass for item #' + m.clearedBy.no; continue; }
      const dateDay = monthKey(m.day) < openMonth ? periodEnd : m.day;
      if (m.reclass) {
        const E = m.reclass.entity;
        const Lfrom = book.get(E + '→' + m.reclass.fromCp);
        const Lto = book.get(E + '→' + m.reclass.toCp);
        const ec = (entities.find((e) => e.name === E) || {}).code;
        const toCode = (entities.find((e) => e.name === m.reclass.toCp) || {}).code;
        const fromCode = (entities.find((e) => e.name === m.reclass.fromCp) || {}).code;
        const rev = -m.amountRec;
        const l1 = lineFor(Lfrom, rev, Lfrom.title, 'Reverse misposting to ' + fromCode, m);
        const l2 = Lto ? { account: Lto.title, side: l1.side === 'Dr' ? 'Cr' : 'Dr', amount: l1.amount, memo: 'Rebook against ' + toCode, link: m } :
          { account: 'Due to/from ' + m.reclass.toCp + ' (ledger not provided)', side: l1.side === 'Dr' ? 'Cr' : 'Dr', amount: l1.amount, memo: 'Rebook against ' + toCode, link: m };
        const je = { no: jes.length + 1, entity: E, entityCode: ec, day: dateDay, date: fmtDate(dateDay), kind: 'Reclass', amount: l1.amount,
          memo: 'Reclass ' + m.date + ' ' + payeeLabel(m.row) + ' from ' + fromCode + ' to ' + toCode + ' intercompany', lines: [l1, l2], refs: [m], review: 'reclass between entities' + (l1.amount >= 10000 ? ' and ≥ $10,000' : '') };
        m.je = je; m.jeText = 'JE ' + je.no + ': reclass in ' + ec + ' from IC-' + fromCode + ' to IC-' + toCode;
        jes.push(je);
        continue;
      }
      const L = m.postLedger;
      const icLine = lineFor(L, m.postAmount, L.title, m.date + ' ' + payeeLabel(m.row), m);
      const off = offsetFor(m, L, entityWords, icLine.side);
      const offLine = { account: off.account, side: icLine.side === 'Dr' ? 'Cr' : 'Dr', amount: icLine.amount, memo: off.how, link: m };
      const je = { no: jes.length + 1, entity: m.missingFrom, entityCode: m.missingCode, day: dateDay, date: fmtDate(dateDay), kind: m.category,
        amount: icLine.amount, memo: 'Record ' + m.recordedCode + ' ' + m.date + ' ' + payeeLabel(m.row) + ' missing from ' + m.missingCode, lines: [icLine, offLine], refs: [m],
        review: icLine.amount >= 10000 ? 'single adjustment ≥ $10,000' : '', drHow: L.dr.how, drWeak: !!L.dr.weak };
      m.je = je;
      m.jeText = 'JE ' + je.no + ' (' + m.missingCode + '): ' + icLine.side + ' ' + L.title + ' ' + usd(icLine.amount) + ' / ' + offLine.side + ' ' + off.account;
      jes.push(je);
    }
    // group by entity for presentation, renumber
    jes.sort((a, b) => (a.entityCode < b.entityCode ? -1 : a.entityCode > b.entityCode ? 1 : 0) || a.day - b.day || a.no - b.no);
    jes.forEach((je, i) => {
      je.no = i + 1;
      je.refs.forEach((m) => { m.jeText = m.jeText.replace(/^JE \d+/, 'JE ' + je.no); });
    });
    return jes;
  }

  // ---------------------------------------------------------------- pair summary
  function ownsText(P, adjA) {
    const debitBal = adjA * P.LA.dr.sign;
    if (eq(adjA, 0)) return 'Nil balance — ' + P.EA.code + ' and ' + P.EB.code + ' are square';
    const t = debitBal > 0 ? P.EB.name + ' owes ' + P.EA.name + ' ' + usd(adjA) : P.EA.name + ' owes ' + P.EB.name + ' ' + usd(adjA);
    return t + (P.LA.dr.weak || P.dormant ? ' (direction unproven — confirm)' : '');
  }

  function finalizePair(P) {
    const inA = P.missing.filter((m) => m.side === 'B'); // recorded in B, missing in A
    const inB = P.missing.filter((m) => m.side === 'A');
    P.missingInA = round2(inA.reduce((s, m) => s + m.amountA, 0));
    P.missingInB = round2(inB.reduce((s, m) => s + m.amountA, 0));
    P.adjA = round2(P.aEnd + P.missingInA);
    P.adjB = round2(P.bRestated + P.missingInB);
    P.unreconciled = round2(P.adjA - P.adjB);
    P.agreedText = ownsText(P, P.adjA);
    const cats = new Set(P.missing.map((m) => m.category));
    P.status = !eq(P.unreconciled, 0) || !eq(P.openDiff, 0) || cats.has('Genuine') || cats.has('Misposted') ? 'Red' : cats.has('Timing') ? 'Yellow' : 'Green';
    const parts = [];
    if (P.dormant) parts.push('No activity in either book; balances ' + (eq(P.variance, 0) ? 'agree' : 'differ by ' + usd(P.variance)) + ' — dormant pair, confirm direction on both balance sheets.');
    else if (eq(P.variance, 0) && !P.missing.length) parts.push('Fully reconciled: ' + P.matched + ' matched items, no variance.');
    else {
      parts.push('Variance ' + fmtMoney(P.variance) + ' explained by ' + P.missing.length + ' item(s):');
      const grp = (list, who) => {
        if (!list.length) return;
        const byCat = {};
        list.forEach((m) => { (byCat[m.category] = byCat[m.category] || []).push(m); });
        for (const c of Object.keys(byCat)) {
          const l = byCat[c];
          const ds = l.map((m) => m.day).sort((a, b) => a - b);
          const payees = [...new Set(l.map((m) => payeeLabel(m.row)))].slice(0, 3).join(', ');
          parts.push(l.length + ' missing in ' + who + ' (' + c.toLowerCase() + ', ' + usd(l.reduce((s, m) => s + Math.abs(m.amountRec), 0)) + ', ' + payees + '; ' + (ds.length > 1 ? fmtDate(ds[0]) + '–' + fmtDate(ds[ds.length - 1]) : fmtDate(ds[0])) + ').');
        }
      };
      grp(inA, P.EA.code); grp(inB, P.EB.code);
    }
    if (!eq(P.openDiff, 0)) parts.push('Opening balances differ by ' + fmtMoney(P.openDiff) + ' — prior-period reconciliation needed.');
    parts.push('Agreed balance after entries: ' + P.agreedText + '.');
    P.finding = parts.join(' ');
  }

  // ---------------------------------------------------------------- observations
  function buildObservations(pairs, unpaired, ledgers, entities, misposts, allUnmatched) {
    const obs = [];
    const add = (priority, scope, type, detail, rec) => obs.push({ priority, scope, type, detail, rec });

    for (const u of unpaired) add('High', u.own.code + ' ↔ ' + u.cp.code, 'Unpaired ledger',
      u.own.name + ' supplied its ledger "' + u.ledger.title + '" (closing ' + fmtMoney(u.ledger.end) + ') but ' + u.cp.name + '\'s ledger for ' + u.own.name + ' was not provided.',
      'Not reconciled – counterparty ledger not provided. Request the ' + u.cp.code + ' ledger.');

    for (const P of pairs) {
      // duplicates in each book
      const dupFor = (L) => {
        const g = new Map();
        L.rows.forEach((r) => { const k = r.day + '|' + cents(r.amount) + '|' + lc(r.name || r.memo); g.set(k, (g.get(k) || 0) + 1); });
        const hits = new Map();
        for (const [k, n] of g) if (n >= 2) {
          const [day, c, nm] = k.split('|');
          const kk = c + '|' + nm; if (!hits.has(kk)) hits.set(kk, []); hits.get(kk).push({ day: +day, n });
        }
        return hits;
      };
      const dA = dupFor(P.LA), dB = dupFor(P.LB);
      const usedB = new Set();
      const report = (c, nm, a, b, only) => {
        const days = [...new Set([...a, ...b].map((x) => x.day))].sort((x, y) => x - y);
        const both = a.length && b.length;
        add(both ? 'High' : 'Medium', P.label, 'Possible duplicate posting',
          (nm || '(no name)').toUpperCase() + ' ' + usd(Math.abs(c) / 100) + ' posted twice per date on ' + days.length + ' date(s) from ' + fmtDate(days[0]) + (both ? ', in both books' : ' in ' + only) + '.',
          both ? 'Possible duplicate bank-feed import in both entities. Not a variance between the books — check each bank statement and void duplicates.' : 'Check the bank statement; void the duplicate if it did not clear twice.');
      };
      for (const [k, a] of dA) {
        const [c, nm] = k.split('|');
        const aDays = new Set(a.map((x) => x.day));
        const b = [];
        for (const [kb, v] of dB) {
          if (usedB.has(kb)) continue;
          const cb = +kb.split('|')[0];
          if (Math.abs(cb) === Math.abs(+c) && v.some((x) => [...aDays].some((d) => Math.abs(d - x.day) <= 7))) { b.push(...v); usedB.add(kb); }
        }
        report(+c, nm, a, b, P.EA.code);
      }
      for (const [kb, v] of dB) if (!usedB.has(kb)) { const [c, nm] = kb.split('|'); report(+c, nm, [], v, P.EB.code); }
      // matched with date differences
      for (const l of P.lines) if (l.dateDiff) add(l.cross ? 'Medium' : 'Low', P.label, 'Date difference',
        payeeLabel(l.a) + ' ' + usd(Math.abs(l.a.amount)) + ': ' + P.EA.code + ' ' + l.a.date + ' vs ' + P.EB.code + ' ' + l.b.date + (l.cross ? ' — CROSSES MONTH-END (creates a month-end variance)' : '') + '.',
        l.cross ? 'Align the posting month in the book that recorded it late.' : 'No action; note for timely recording.');
      // dormant
      if (P.dormant) {
        const sameClass = P.LA.klass !== 'unknown' && P.LA.klass === P.LB.klass;
        add('Medium', P.label, 'Dormant pair',
          'No activity in either book; balances ' + fmtMoney(P.aEnd) + ' / ' + fmtMoney(P.bEnd) + (eq(P.variance, 0) ? ' agree' : ' differ') + ' but the direction is unproven.' + (sameClass ? ' Both books classify the account as a ' + P.LA.klass + ' — exposure is 2× the balance (' + usd(2 * Math.abs(P.aEnd)) + ').' : ''),
          'Confirm direction on both balance sheets and obtain a signed balance confirmation.');
      }
      // contrary balances / same classification
      for (const L of [P.LA, P.LB]) {
        if (L.klass !== 'unknown' && L.end < -TOL) add('Medium', P.label, 'Contrary balance',
          L.own.code + ' "' + L.title + '" is classified as a ' + L.klass + ' but carries a ' + (L.klass === 'receivable' ? 'credit' : 'debit') + ' balance (' + fmtMoney(L.end) + ').',
          'Reclassify to ' + (L.klass === 'receivable' ? 'a payable (Due to ' + L.cp.code + ')' : 'a receivable (Due from ' + L.cp.code + ')') + ' on the balance sheet.');
      }
      if (!P.dormant && P.LA.klass !== 'unknown' && P.LA.klass === P.LB.klass) add('Medium', P.label, 'Classification',
        'Both ' + P.EA.code + ' and ' + P.EB.code + ' classify this account as a ' + P.LA.klass + '.', 'One side should be a payable and the other a receivable — confirm on the balance sheets and reclassify.');
      // large / unusual JEs
      for (const l of P.lines) for (const [r, code] of [[l.a, P.EA.code], [l.b, P.EB.code]]) {
        if (!r || !/journal/i.test(r.type)) continue;
        const t = ymd(r.day);
        const big = Math.abs(r.amount) >= 50000, roundJan = t.m === 1 && t.d === 1 && Math.abs(r.amount) >= 1000 && cents(r.amount) % 100000 === 0;
        if (!big && !roundJan) continue;
        const differ = l.a && l.b && lc(l.a.memo) !== lc(l.b.memo);
        add('Medium', P.label, 'Large / unusual journal entry',
          code + ' ' + r.date + ' journal entry ' + (r.num ? '#' + r.num + ' ' : '') + usd(Math.abs(r.amount)) + (roundJan ? ' (round amount on 01/01)' : '') + (differ ? '; memos differ between the books ("' + (l.a.memo || '—') + '" vs "' + (l.b.memo || '—') + '")' : '') + '.',
          'Request supporting documents for the entry.');
      }
      if (P.factorWarn) add('Medium', P.label, 'Sign factor', P.factorBasis, 'Spot-check the factor on two cash transfers.');
    }
    // transfer-type coding
    for (const L of ledgers) {
      const bad = {};
      for (const r of L.rows) {
        if (!/transfer|xfer|mobile (to|from)|online banking/i.test(r.memo + ' ' + r.name)) continue;
        if (/^(expense|deposit|journal entry|check)/i.test(r.type)) { bad[r.type] = (bad[r.type] || 0) + 1; }
      }
      const types = Object.keys(bad);
      if (types.length) add('Low', L.own.code + (L.cp ? ' ↔ ' + L.cp.code : ''), 'Transfer coding',
        L.own.code + ' codes cash transfers as ' + types.map((t) => t + ' (' + bad[t] + ')').join(', ') + ' on "' + L.title + '".',
        'Use the Transfer transaction type for intercompany cash movements. No balance impact.');
    }
    // process gaps
    const anyNetOff = ledgers.some((L) => L.rows.some((r) => /net ?-?off/i.test(r.memo + ' ' + r.name + ' ' + r.num)));
    if (pairs.length && !anyNetOff) add('Low', 'All entities', 'Process gap', 'No monthly net-off / intercompany confirmation entries were found in any ledger.', 'Introduce a month-end intercompany confirmation and net-off step.');
    const lateGenuine = [];
    pairs.forEach((P) => P.missing.forEach((m) => { if (m.category === 'Genuine') lateGenuine.push(m); }));
    if (lateGenuine.length) {
      const who = [...new Set(lateGenuine.map((m) => m.missingCode))].join(', ');
      add('Medium', 'All entities', 'Process gap', lateGenuine.length + ' recharge/transfer item(s) were never recorded by ' + who + ' although later items from the same payee were.', 'Record recharges when the paying entity books them; review intercompany activity monthly.');
    }
    // misposting candidates without a common entity
    for (let a = 0; a < allUnmatched.length; a++) for (let b = a + 1; b < allUnmatched.length; b++) {
      const u = allUnmatched[a], v = allUnmatched[b];
      if (u.P === v.P || u.m.misposted || v.m.misposted) continue;
      if (eq(Math.abs(u.m.amountRec), Math.abs(v.m.amountRec)) && Math.abs(u.m.day - v.m.day) <= 7)
        add('Medium', u.P.label + ' / ' + v.P.label, 'Possible misposting', usd(Math.abs(u.m.amountRec)) + ' unmatched in both ' + u.P.label + ' (' + u.m.date + ') and ' + v.P.label + ' (' + v.m.date + ') with no common entity.', 'Trace the cash movement through the bank statements (A → B → C).');
    }
    void misposts; void entities;
    const rank = { High: 0, Medium: 1, Low: 2 };
    obs.sort((x, y) => rank[x.priority] - rank[y.priority]);
    obs.forEach((o, i) => { o.no = i + 1; });
    return obs;
  }

  function buildKeyFindings(pairs, missing, totals, allTie, unpaired, observations, jes) {
    const out = [];
    if (missing.length) out.push('Missing entries total ' + usd(totals.total) + ' across ' + missing.length + ' item(s): ' + usd(totals.genuine) + ' genuine / ' + usd(totals.timing) + ' timing' + (totals.misposted ? ' / ' + usd(totals.misposted) + ' misposted' : '') + '.');
    else out.push('No missing entries — every transaction is recorded in both books.');
    // root cause: who records, who misses
    const flow = new Map();
    missing.forEach((m) => { const k = m.recordedCode + '→' + m.missingCode; const f = flow.get(k) || { n: 0, amt: 0, rec: m.recordedCode, miss: m.missingCode, payees: new Set(), cats: new Set() }; f.n++; f.amt += Math.abs(m.amountRec); f.payees.add(payeeLabel(m.row)); f.cats.add(m.category); flow.set(k, f); });
    if (flow.size) {
      const s = [...flow.values()].sort((a, b) => b.amt - a.amt).map((f) => f.rec + ' recorded ' + f.n + ' item(s) (' + [...f.payees].slice(0, 3).join(', ') + ', ' + usd(f.amt) + ', ' + [...f.cats].join('/').toLowerCase() + ') that ' + f.miss + ' has not booked');
      out.push('Root cause: ' + s.join('; ') + '.');
    }
    out.push(allTie ? 'Every reconciled pair ties to $0.00 after the proposed entries.' : 'NOT every pair ties to $0.00 after the proposed entries — see the red pairs; keep investigating (SOP 5.2).');
    const must = [];
    const gen = jes.filter((j) => j.kind === 'Genuine' || j.kind === 'Reclass').length;
    if (gen) must.push('post ' + gen + ' genuine/reclass entr' + (gen === 1 ? 'y' : 'ies'));
    const tim = jes.filter((j) => j.kind === 'Timing').length;
    if (tim) must.push('book ' + tim + ' timing item(s) before close');
    const rev = jes.filter((j) => j.review).length;
    if (rev) must.push('reviewer to confirm ' + rev + ' entr' + (rev === 1 ? 'y' : 'ies') + ' ≥ $10,000 or reclass');
    if (unpaired.length) must.push('obtain ' + unpaired.length + ' missing counterparty ledger(s)');
    const high = observations.filter((o) => o.priority === 'High' && o.type !== 'Unpaired ledger').length;
    if (high) must.push('resolve ' + high + ' high-priority observation(s)');
    if (pairs.some((P) => P.dormant)) must.push('obtain signed balance confirmations for dormant pairs');
    if (must.length) out.push('Before close: ' + must.join('; ') + '.');
    return out.slice(0, 5);
  }

  // ---------------------------------------------------------------- reporting
  function chatSummary(res, client) {
    const L = [];
    L.push('Reconciliation complete – ' + (client || 'Client') + ', period ending ' + res.periodEndStr + '.');
    L.push('Pairs reconciled: ' + res.pairs.length + '  |  All pairs tie to $0.00 after adjustments: ' + (res.allTie ? 'Yes' : 'No'));
    L.push('');
    L.push('| Pair | A balance | B balance | Variance | Status |');
    L.push('|---|---|---|---|---|');
    res.pairs.forEach((P) => L.push('| ' + P.label + ' | ' + fmtMoney(P.aEnd) + ' | ' + fmtMoney(P.bEnd) + ' | ' + fmtMoney(P.variance) + ' | ' + P.status + ' |'));
    L.push('');
    const t = res.totals;
    L.push('Missing entries: ' + t.count + ' items, ' + usd(t.total) + ' (' + usd(t.genuine) + ' genuine / ' + usd(t.timing) + ' timing' + (t.misposted ? ' / ' + usd(t.misposted) + ' misposted' : '') + ')');
    const grp = new Map();
    res.missing.forEach((m) => { const k = m.recordedCode + '|' + m.missingCode + '|' + m.category + '|' + payeeLabel(m.row); const g = grp.get(k) || { list: [], m }; g.list.push(m); grp.set(k, g); });
    for (const g of grp.values()) {
      const m = g.m;
      L.push('- ' + payeeLabel(m.row) + ' × ' + g.list.length + ' (' + g.list.map((x) => x.date.slice(0, 5)).join(', ') + '), recorded by ' + m.recordedCode + ', missing from ' + m.missingCode + ': ' + usd(g.list.reduce((s, x) => s + Math.abs(x.amountRec), 0)) + ' ' + m.category.toLowerCase());
    }
    L.push('Agreed balances: ' + res.pairs.map((P) => P.agreedText).join('; '));
    const hi = res.observations.filter((o) => o.priority === 'High');
    L.push('Needs attention: ' + (hi.length ? '' : 'none high-priority'));
    hi.forEach((o) => L.push('- ' + o.scope + ': ' + o.detail));
    const asm = [];
    res.entities.forEach((e) => asm.push(e.code + ' = ' + e.name));
    res.ledgers.filter((x) => x.mapHow && x.mapHow !== 'name match' && x.cp).forEach((x) => asm.push(x.own.code + ' "' + x.title + '" → ' + x.cp.code + ' (' + x.mapHow + ')'));
    asm.push('open month ' + res.openMonthLabel);
    res.pairs.forEach((P) => asm.push(P.label + ' factor ' + (P.f > 0 ? '+1' : '−1')));
    L.push('Assumptions: ' + asm.join('; '));
    L.push('File: ' + outputName(client, res));
    return L.join('\n');
  }

  function outputName(client, res) {
    const t = ymd(res.periodEnd);
    const c = String(client || 'Client').trim().replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, '_') || 'Client';
    return 'Intercompany_Reconciliation_' + c + '_' + MON[t.m - 1] + t.y + '.xlsx';
  }

  function runLog(res) {
    return {
      files: res.ledgers.map((L) => ({ file: L.file, entity: L.entity, code: L.own && L.own.code, account: L.title, counterparty: L.cp ? L.cp.name : null, mapped_by: L.mapHow, classification: L.klass, debit_sign: L.dr ? L.dr.sign : null, opening: L.opening, end: L.end, rebuilt_end: L.rebuiltEnd, check_ok: L.ok, n: L.n })),
      warnings: res.warnings.concat(res.errors),
      stop_and_ask: res.stops,
      codes: Object.fromEntries(res.entities.map((e) => [e.code, e.name])),
      period_end: isoDate(res.periodEnd), max_days: res.maxDays,
      pairs: res.pairs.map((P) => ({ pair: P.label, tab: P.tab, factor: P.f, factor_basis: P.factorBasis, a_end: P.aEnd, b_end: P.bEnd, b_restated: P.bRestated, variance: P.variance, matched: P.matched, date_diff: P.dateDiff, combined: P.combined, internal: P.internal, missing_in_a: P.missingInA, missing_in_b: P.missingInB, adjusted_a: P.adjA, adjusted_b: P.adjB, opening_diff: P.openDiff, unreconciled: P.unreconciled, status: P.status, agreed: P.agreedText })),
      unpaired: res.unpaired.map((u) => ({ entity: u.own.code, counterparty: u.cp.code, file: u.ledger.file })),
      missing: res.missing.map((m) => ({ no: m.no, pair: m.pairLabel, date: isoDate(m.day), amount: m.amountRec, recorded_in: m.recordedCode, missing_from: m.missingCode, category: m.category, evidence: m.evidence, name: m.name, memo: m.memo, source: m.ledger.file + ' row ' + m.row.src, proposed: m.jeText })),
      totals: res.totals,
      journal_entries: res.jes.map((j) => ({ no: j.no, entity: j.entityCode, date: isoDate(j.day), kind: j.kind, memo: j.memo, lines: j.lines.map((l) => ({ account: l.account, side: l.side, amount: l.amount })), review: j.review || null })),
      observations: res.observations,
      key_findings: res.keyFindings,
      key_findings_row: res.keyFindingsRow || null,
    };
  }

  return {
    TOL, round2, eq, fmtDate, isoDate, parseDateCell, parseAmount, parseISO, monthEnd, dayFromYMD, ymd, monLabel, MONTH_FULL,
    parseLedgerMatrix, parseAliases, run, chatSummary, outputName, runLog, fmtMoney, usd, payeeLabel,
  };
});
