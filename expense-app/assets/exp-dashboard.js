/* exp-dashboard.js — reads the last expense-categorization.html run from localStorage and
 * renders spend-by-category/class/vendor + needs-review-by-reason bar charts.
 * Magnitude ranking -> single-hue bars per the GATP dataviz convention (job = magnitude,
 * not identity, so no multi-hue categorical palette is needed here).
 */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const DASH_KEY = 'expDashboardData.v1';
  const fmt2 = (n) => (isNaN(n) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  function loadSnapshot() {
    try {
      const raw = localStorage.getItem(DASH_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (e) { return null; }
  }

  function tile(k, v, cls) {
    return '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>';
  }

  // rows: [{key, amount, count}], already sorted desc
  function renderBarChart(containerId, tableId, rows, reasonStyle) {
    const max = rows.length ? rows[0].amount : 0;
    const chart = $(containerId);
    if (!rows.length) {
      chart.innerHTML = '<p class="muted" style="font-size:13px;">No data.</p>';
      $(tableId).innerHTML = '';
      return;
    }
    chart.innerHTML = rows.map((r) => {
      const pct = max > 0 ? Math.max((r.amount / max) * 100, r.amount > 0 ? 2 : 0) : 0;
      const title = r.key + ': $' + fmt2(r.amount) + ' (' + r.count + ' txn' + (r.count === 1 ? '' : 's') + ')';
      return '<div class="barrow' + (reasonStyle ? ' reason' : '') + '" title="' + esc(title) + '">' +
        '<div class="lbl">' + esc(r.key) + '</div>' +
        '<div class="track"><div class="fill" style="width:' + pct.toFixed(1) + '%"></div></div>' +
        '<div class="val">$' + fmt2(r.amount) + '</div>' +
        '</div>';
    }).join('');

    let th = '<thead><tr><th>' + (reasonStyle ? 'Reason' : 'Name') + '</th><th class="num">Amount</th><th class="num">Count</th></tr></thead><tbody>';
    rows.forEach((r) => {
      th += '<tr><td>' + esc(r.key) + '</td><td class="num">$' + fmt2(r.amount) + '</td><td class="num">' + r.count + '</td></tr>';
    });
    th += '</tbody>';
    $(tableId).innerHTML = '<table class="data">' + th + '</table>';
  }

  function render() {
    const snap = loadSnapshot();
    if (!snap || !snap.imported || !snap.imported.length) {
      $('emptyState').classList.remove('hidden');
      $('dashContent').classList.add('hidden');
      return;
    }
    $('emptyState').classList.add('hidden');
    $('dashContent').classList.remove('hidden');

    $('acctLabel').textContent = snap.bankAccountLabel || '(account not recorded)';
    $('periodLabel').textContent = snap.dateLabel || 'n/a';
    $('asOfLabel').textContent = 'Snapshot from ' + new Date(snap.builtAt).toLocaleString('en-US');

    const rec = snap.reconciliation || {};
    const impTotal = snap.imported.reduce((a, b) => a + Math.abs(b.amount), 0);
    const excTotal = snap.excluded.reduce((a, b) => a + Math.abs(b.amount), 0);

    $('kpiTiles').innerHTML = [
      tile('Transactions categorized', snap.imported.length),
      tile('Categorized total', '$' + fmt2(impTotal), 'good'),
      tile('Needs review', snap.excluded.length + ' ($' + fmt2(excTotal) + ')', snap.excluded.length ? 'warnv' : ''),
      tile('Reconciles', rec.ok === undefined ? 'n/a' : (rec.ok ? 'OK' : 'MISMATCH'), rec.ok ? 'good' : (rec.ok === false ? 'warnv' : '')),
    ].join('');

    renderBarChart('chartCategory', 'tableCategory', ExpCore.aggregate(snap.imported, 'account', 8));
    renderBarChart('chartClass', 'tableClass', ExpCore.aggregate(snap.imported, 'klass', 8));
    renderBarChart('chartVendor', 'tableVendor', ExpCore.aggregate(snap.imported, 'payee', 10));
    renderBarChart('chartReason', 'tableReason', ExpCore.aggregateReasons(snap.excluded), true);
  }

  document.addEventListener('DOMContentLoaded', () => {
    render();
    $('refreshBtn').addEventListener('click', render);
    $('clearBtn').addEventListener('click', () => {
      if (window.confirm('Clear the stored dashboard data from this browser? This does not affect anything already downloaded.')) {
        localStorage.removeItem(DASH_KEY);
        render();
      }
    });
  });
})();
