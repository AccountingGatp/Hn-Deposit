const { chromium } = require('playwright-core');
const { spawn } = require('child_process');
const path = require('path');
const fs = require('fs');

const REPO = path.join(__dirname, '..');
const SRC = process.env.CARDINAL_SAMPLES; // dir with the 7 invoiceReprint (n).pdf + the GL xlsx
const CHROME = process.env.CHROME_PATH || '/opt/pw-browsers/chromium-1194/chrome-linux/chrome';
const PORT = 8199;

if (!SRC) { console.error('Set CARDINAL_SAMPLES to a folder containing the sample invoices + GL'); process.exit(1); }
(async () => {
  const srv = spawn('python3', ['-m', 'http.server', String(PORT)], { cwd: REPO, stdio: 'ignore' });
  await new Promise(r => setTimeout(r, 1200));

  const browser = await chromium.launch({ executablePath: CHROME, args: ['--no-sandbox'] });
  const page = await browser.newPage();
  const errors = [];
  page.on('console', m => { if (m.type() === 'error') errors.push('CONSOLE ' + m.text()); });
  page.on('pageerror', e => errors.push('PAGEERROR ' + e.message));

  await page.goto(`http://localhost:${PORT}/index.html`, { waitUntil: 'networkidle' });

  const invoices = [1,2,3,4,5,6,7].map(n => path.join(SRC, `invoiceReprint (${n}).pdf`));
  await page.setInputFiles('#invoiceInput', invoices);
  await page.setInputFiles('#glInput', path.join(SRC, 'Sagebrush+Health_General+Ledger (1).xlsx'));

  // wait for GL parse + button enabled
  await page.waitForFunction(() => !document.getElementById('processBtn').disabled, { timeout: 15000 });
  console.log('readyHint:', await page.textContent('#readyHint'));

  await page.click('#processBtn');
  await page.waitForSelector('#resultsCard:not(.hidden)', { timeout: 20000 });
  await page.waitForFunction(() => document.querySelectorAll('#rowsTable tbody tr').length === 7, { timeout: 20000 });

  // read tiles
  const tiles = await page.$$eval('#tiles .tile', els => els.map(e => e.querySelector('.k').textContent + '=' + e.querySelector('.v').textContent));
  console.log('TILES:', tiles.join(' | '));

  // read table rows
  const rows = await page.$$eval('#rowsTable tbody tr', trs => trs.map(tr => {
    const td = tr.querySelectorAll('td');
    const catInput = td[6].querySelector('input');
    const clsInput = td[7].querySelector('input');
    return {
      billno: td[4].textContent.trim(),
      shipto: td[5].textContent.trim(),
      category: catInput ? catInput.value : td[6].textContent.trim(),
      klass: clsInput ? clsInput.value : td[7].textContent.trim(),
      amount: td[8].textContent.trim(),
      review: td[10].textContent.trim(),
    };
  }));
  rows.forEach((r,i) => console.log(`ROW${i+1} bill=${r.billno} ship=${r.shipto} cls=${r.klass} amt=${r.amount} rev=${r.review}`));

  // download xlsx
  const [dl] = await Promise.all([
    page.waitForEvent('download', { timeout: 15000 }),
    page.click('#downloadBtn'),
  ]);
  const savePath = require('path').join(require('os').tmpdir(), 'cardinal_e2e_out.xlsx');
  await dl.saveAs(savePath);
  console.log('DOWNLOADED:', dl.suggestedFilename(), fs.statSync(savePath).size, 'bytes');
  console.log('BADGE:', await page.textContent('#dlBadge'));

  console.log('ERRORS:', errors.length ? errors.join('\n') : 'none');
  await browser.close();
  srv.kill();
  process.exit(errors.length ? 2 : 0);
})().catch(e => { console.error('E2E FAIL', e); process.exit(1); });
