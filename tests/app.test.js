// Browser tests for the passphrase setting and dialog. Run: node tests/app.test.js index.html
// Needs Playwright with Chromium. All requests to script.google.com are faked; nothing is sent.
const { chromium } = require('playwright'); const assert = require('assert'); const path = require('path');
const file = 'file://' + path.resolve(process.argv[2]);
const U26 = 'https://script.google.com/macros/s/TEST2026/exec';
(async () => {
  const browser = await chromium.launch(); const page = await browser.newPage();
  const jsErrors = []; page.on('pageerror', e => jsErrors.push(e.message));
  const sent = []; let mode = 'ok';
  await page.route('https://script.google.com/**', async route => {
    const body = JSON.parse(route.request().postData()); sent.push(body);
    let reply;
    if (mode === 'wrongpass') reply = body.passphrase === 'right one' ? { status: 'ok', sheet: 'December', row: 44, year: 2026 }
                                                                       : { status: 'error', success: false, code: 'passphrase', message: 'Wrong or missing passphrase.' };
    else reply = { status: 'ok', sheet: 'December', row: 44, year: 2026, warning: 'No passphrase is set on the 2026 workbook yet.' };
    await route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify(reply) });
  });
  await page.goto(file);
  await page.evaluate(u => { localStorage.setItem('exp_key', 'AIzaTEST'); localStorage.setItem('exp_urls', JSON.stringify({ 2026: u })); }, U26);
  await page.reload();

  // 1. Settings: field exists, saves, reloads, empty removes
  await page.click('[aria-label="Settings"]');
  assert.ok(await page.isVisible('#cfg-pass'), 'passphrase field visible');
  await page.fill('#cfg-pass', '  Olive tree 7 '); await page.click('#s-settings .bottom-actions .btn-primary');
  assert.strictEqual(await page.evaluate(() => localStorage.getItem('exp_pass')), 'Olive tree 7');
  assert.strictEqual(await page.evaluate(() => localStorage.getItem('exp_key')), 'AIzaTEST', 'key kept');
  await page.reload(); await page.click('[aria-label="Settings"]');
  assert.strictEqual(await page.inputValue('#cfg-pass'), 'Olive tree 7', 'loaded back into Settings');
  await page.click('#s-settings .bottom-actions .btn-primary');

  const fillAndLog = async () => {
    await page.evaluate(() => { go('s-preview'); document.getElementById('f-date').value = '15/12/2026';
      document.getElementById('f-amount').value = '12.5'; document.getElementById('f-desc').value = 'test'; });
    await page.evaluate(() => { logExpense(); });
    await page.waitForSelector('#dialog.on');
  };
  // 2. Passphrase sent; warning shown; not stored in history
  await fillAndLog();
  assert.strictEqual(sent.at(-1).passphrase, 'Olive tree 7');
  const t1 = await page.textContent('#dialog'); assert.match(t1, /Logged successfully/); assert.match(t1, /No passphrase is set/);
  assert.ok(!(await page.evaluate(() => Object.keys(localStorage).filter(k => k !== 'exp_pass').map(k => localStorage.getItem(k)).join('|'))).includes('Olive'), 'passphrase only in exp_pass');
  await page.click('#dlg-actions button');

  // 3. Wrong passphrase: dialog with field, fix, retry succeeds, entry not lost
  mode = 'wrongpass'; const before = sent.length;
  await fillAndLog();
  const t2 = await page.textContent('#dialog'); assert.match(t2, /Not logged: passphrase/);
  await page.fill('#dlg-body input', 'right one'); await page.click('#dlg-actions .btn-primary');
  await page.waitForFunction(() => /Logged successfully/.test(document.getElementById('dialog').textContent));
  assert.strictEqual(sent.length - before, 2); assert.strictEqual(sent.at(-1).passphrase, 'right one');
  assert.strictEqual(await page.evaluate(() => localStorage.getItem('exp_pass')), 'right one', 'fixed passphrase saved');
  await page.click('#dlg-actions button');

  // 4. Wrong passphrase, Back to edit: entry stays on the preview screen
  await page.evaluate(() => localStorage.setItem('exp_pass', 'bad'));
  await fillAndLog(); await page.click('#dlg-actions .btn-secondary');
  assert.ok(await page.isVisible('#s-preview')); assert.strictEqual(await page.inputValue('#f-amount'), '12.5');

  // 5. No passphrase set in the app: field not sent at all
  mode = 'ok'; await page.evaluate(() => localStorage.removeItem('exp_pass'));
  await fillAndLog(); assert.ok(!('passphrase' in sent.at(-1)));
  assert.deepStrictEqual(jsErrors, []);
  console.log('app tests passed:', sent.length, 'requests');
  await browser.close();
})().catch(e => { console.error(e); process.exit(1); });
