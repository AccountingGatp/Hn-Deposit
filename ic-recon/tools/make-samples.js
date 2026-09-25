#!/usr/bin/env node
/*
 * make-samples.js — writes synthetic QBO ledger exports to ../samples/ that
 * reproduce the SOP Appendix A regression figures (NEC / ELD / SER, Jan–Sep 2026).
 * Usage: node tools/make-samples.js
 */
'use strict';
const path = require('path');
const fs = require('fs');
const XLSX = require('../vendor/xlsx.full.min.js');

const OUT = path.join(__dirname, '..', 'samples');
fs.mkdirSync(OUT, { recursive: true });

const r2 = (n) => Math.round(n * 100) / 100;
const d = (m, day) => ({ m, day });
const mmdd = (x) => String(x.m).padStart(2, '0') + '/' + String(x.day).padStart(2, '0') + '/2026';
const serial = (x) => Math.floor(Date.UTC(2026, x.m - 1, x.day) / 86400000) + 25569;

// deterministic pseudo-random
let seed = 7;
const rnd = () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647; };

function transfers(n, perMonth, fromTxt, toTxt, lo, hi) {
  const out = [];
  let k = 0;
  for (let m = 1; m <= 9 && k < n; m++) {
    for (let j = 0; j < perMonth && k < n; j++, k++) {
      const day = 2 + Math.floor((j * 27) / perMonth) + Math.floor(rnd() * 2);
      const amt = Math.round((lo + rnd() * (hi - lo)) / 50) * 50;
      out.push({ date: d(m, Math.min(day, 28)), amt, fromTxt, toTxt, dir: rnd() < 0.7 ? 1 : -1 });
    }
  }
  return out;
}

/** Build a QBO "Transaction Detail by Account" matrix. */
function qbo(entity, title, opening, rows, opts = {}) {
  const useSerial = !!opts.serialDates;
  const incdec = !!opts.incdec;
  const M = [];
  M.push([entity]);
  M.push(['Transaction Detail by Account']);
  M.push(['January 1 - September 30, 2026']);
  M.push([]);
  if (incdec) M.push(['', 'Date', 'Transaction Type', 'Num', 'Name', 'Memo/Description', 'Split', 'Increase', 'Decrease', 'Balance']);
  else M.push(['', 'Transaction date', 'Transaction type', 'Num', 'Name', 'Memo/Description', 'Split account', 'Amount', 'Balance']);
  M.push([title]);
  M.push(incdec ? ['Beginning Balance', '', '', '', '', '', '', '', '', r2(opening)] : ['Beginning Balance', '', '', '', '', '', '', '', r2(opening)]);
  rows.sort((a, b) => a.date.m - b.date.m || a.date.day - b.date.day);
  let bal = opening;
  for (const r of rows) {
    bal = r2(bal + r.amt);
    const dt = useSerial ? serial(r.date) : mmdd(r.date);
    if (incdec) M.push(['', dt, r.type, r.num || '', r.name || '', r.memo || '', r.split || '', r.amt > 0 ? r.amt : '', r.amt < 0 ? -r.amt : '', bal]);
    else M.push(['', dt, r.type, r.num || '', r.name || '', r.memo || '', r.split || '', r.amt, bal]);
  }
  const tot = r2(rows.reduce((s, r) => s + r.amt, 0));
  M.push(incdec ? ['Total for ' + title, '', '', '', '', '', '', tot > 0 ? tot : '', tot < 0 ? -tot : '', bal] : ['Total for ' + title, '', '', '', '', '', '', tot, bal]);
  M.push([]);
  M.push(['TOTAL', '', '', '', '', '', '', incdec ? '' : tot]);
  M.push([]);
  M.push(['Accrual Basis Friday, October 2, 2026 09:14 AM GMT-04:00']);
  return { M, end: bal };
}

function write(name, M) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(M), 'Sheet1');
  fs.writeFileSync(path.join(OUT, name), XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
}

// ---------------------------------------------------------------- ELD <-> NEC  (factor -1)
// ELD (A): positive = debit. ELD pays GATP for NEC (+375). NEC pays ECW for ELD (ELD -x).
// NEC (B): same underlying movements with the opposite sign.
const eldNec = [], necEld = [];
const both = (date, amtA, a, b, dateB) => {
  eldNec.push(Object.assign({ date, amt: amtA }, a));
  necEld.push(Object.assign({ date: dateB || date, amt: -amtA }, b));
};
// ECW recharges, Jan–Sep (matched). 07/24 in NEC vs 07/27 in ELD (date difference).
const ecw = [1712.4, 1698.2, 1745.9, 1733.15, 1760.0, 1722.35, 1741.6, 1755.8, 1768.45];
ecw.forEach((amt, i) => {
  const m = i + 1;
  const dayA = m === 7 ? 27 : m === 9 ? 14 : 24;
  const dayB = m === 7 ? 24 : m === 9 ? 14 : 24;
  both(d(m, dayA), -amt, { type: 'Journal Entry', num: 'ECW-' + m, name: 'ECW', memo: 'eClinicalWorks recharge from NEC', split: '6420 Software & EHR' },
    { type: 'Expense', name: 'ECW', memo: 'eClinicalWorks - Eldersburg share', split: '1010 Checking - Operating' }, d(m, dayB));
});
// GATP accounting fee paid by ELD for NEC. Jan–Jun once; from 07/27 posted twice per date in both books.
for (let m = 1; m <= 8; m++) {
  const reps = m >= 7 ? 2 : 1;
  for (let k = 0; k < reps; k++) both(d(m, 27), 375, { type: 'Expense', name: 'GATP Solutions', memo: 'GATP bookkeeping - NEC', split: '1000 Checking' },
    { type: 'Bill', name: 'GATP Solutions', memo: 'Accounting fee paid by Eldersburg', split: '6100 Accounting Fees' });
}
// Cash transfers (57 so the pair has 76 matches). Some coded Expense / Deposit (coding observation).
transfers(57, 7, 'MOBILE FROM ****4107', 'MOBILE TO ****9970', 1000, 15000).forEach((t, i) => {
  const amtA = -t.amt * t.dir; // NEC -> ELD (ELD receives) when dir=1
  const typeA = i % 11 === 3 ? 'Deposit' : 'Transfer';
  const typeB = i % 13 === 5 ? 'Expense' : 'Transfer';
  both(t.date, amtA, { type: typeA, memo: t.dir > 0 ? 'Online Banking transfer MOBILE FROM ****4107' : 'Online Banking transfer MOBILE TO ****4107', split: '1000 Checking' },
    { type: typeB, memo: t.dir > 0 ? 'Online Banking transfer MOBILE TO ****9970' : 'Online Banking transfer MOBILE FROM ****9970', split: '1010 Checking - Operating' });
});
// Missing in ELD (recorded by NEC only): ECW 257.50 on 08/17 and 2,751.77 on 09/02 -> genuine
necEld.push({ date: d(8, 17), amt: 257.5, type: 'Expense', name: 'ECW', memo: 'eClinicalWorks add-on licence - Eldersburg', split: '1010 Checking - Operating' });
necEld.push({ date: d(9, 2), amt: 2751.77, type: 'Expense', name: 'ECW', memo: 'eClinicalWorks annual interface - Eldersburg', split: '1010 Checking - Operating' });
// Missing in NEC (recorded by ELD only): GATP 375 x 4 in September -> timing
[5, 12, 19, 26].forEach((day) => eldNec.push({ date: d(9, day), amt: 375, type: 'Expense', name: 'GATP Solutions', memo: 'GATP bookkeeping - NEC', split: '1000 Checking' }));

const eldEnd = -394887.47;
const eldOpen = r2(eldEnd - eldNec.reduce((s, r) => s + r.amt, 0));
const f1 = qbo('Eldersburg Arthritis LLC', '20500 Due to/from NEC', eldOpen, eldNec, {});
const f2 = qbo('Northeast Clinical Network', 'Due to/from Eldersberg Arthritis', -eldOpen, necEld, { serialDates: true });

// ---------------------------------------------------------------- NEC <-> SER  (factor +1)
const necSer = [], serNec = [];
const same = (date, amt, a, b) => { necSer.push(Object.assign({ date, amt }, a)); serNec.push(Object.assign({ date, amt }, b)); };
transfers(72, 8, 'TRANSFER FROM SER', 'TRANSFER TO NEC', 800, 12000).forEach((t, i) => {
  const amt = t.amt * t.dir;
  same(t.date, amt, { type: i % 9 === 4 ? 'Expense' : 'Transfer', memo: amt > 0 ? 'Internet transfer to Serenity x2231' : 'Internet transfer from Serenity x2231', split: '1010 Checking - Operating' },
    { type: 'Transfer', memo: amt > 0 ? 'Internet transfer from NEC x8810' : 'Internet transfer to NEC x8810', split: '1000 Operating' });
});
// Missing in NEC (recorded by SER only), open month -> timing
serNec.push({ date: d(9, 3), amt: 187.5, type: 'Bill', name: '', memo: 'ACH DEBIT 187.50 PPD paid by NEC', split: '6200 Payroll Processing' });
serNec.push({ date: d(9, 4), amt: 39.14, type: 'Bill', name: 'Intuit', memo: 'QuickBooks subscription paid by NEC', split: '6450 Software Subscriptions' });

const necEnd = -378182.07;
const necOpen = r2(necEnd - necSer.reduce((s, r) => s + r.amt, 0));
const f3 = qbo('Northeast Clinical Network', 'Due from Serenity Health', necOpen, necSer, { serialDates: true });
const f4 = qbo('Serenity Health Center', 'Due to Northeast Clinical', necOpen, serNec, { incdec: true });

// ---------------------------------------------------------------- ELD <-> SER  (dormant)
const f5 = qbo('Eldersburg Arthritis LLC', 'Due to/from Serenity', 193815.6, [], {});
const f6 = qbo('Serenity Health Center', 'Intercompany Loan Account 2', 193815.6, [], { incdec: true });

write('ELD - 20500 NEC Ledger.xlsx', f1.M);
write('NEC - 20510 ELD Ledger.xlsx', f2.M);
write('NEC - 20520 SER Ledger.xlsx', f3.M);
write('SER - 21000 NEC Ledger.xlsx', f4.M);
write('ELD - 20600 SER Ledger.xlsx', f5.M);
write('SER - 21100 Loan Ledger.xlsx', f6.M);

console.log(JSON.stringify({ eld_nec_end: f1.end, nec_eld_end: f2.end, nec_ser_end: f3.end, ser_nec_end: f4.end, eld_ser: f5.end, ser_eld: f6.end }));
