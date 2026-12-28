const { chromium } = require('/home/hatch/workspace/browsertest/node_modules/playwright');
const FILE = process.argv[2];
const SHOT = '/home/hatch/workspace/new-excel-program/screenshots';
let pass = 0, fail = 0;
const check = (n, c, x = '') => { c ? pass++ : fail++; console.log(c ? 'PASS' : 'FAIL', n, x); };
const SENS = ['#DIV', '#VALUE', '#REF', 'NaN'];
(async () => {
  const url = 'file://' + FILE.split('/').map(encodeURIComponent).join('/');
  const browser = await chromium.launch();
  const errors = [], external = [];
  const wire = page => {
    page.on('pageerror', e => errors.push(e.message));
    page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
    page.on('request', r => { const u = r.url(); if (!/^(file:|data:|blob:|about:)/.test(u)) external.push(u); });
    page.on('requestfailed', r => external.push('FAILED ' + r.url()));
  };
  async function home(name, opts, shot) {
    const ctx = await browser.newContext(opts);
    const page = await ctx.newPage(); wire(page);
    await page.goto(url); await page.waitForTimeout(1500);
    const t = await page.evaluate(() => document.querySelector('#homePanel').innerText);
    check(name + ' home renders', t.includes('مكتب المحاسب'));
    check(name + ' stats zero', (t.match(/0\.00/g) || []).length >= 3, t.split('\n').slice(0, 8).join(' | '));
    check(name + ' no sensitive data', !SENS.some(s => t.includes(s)));
    check(name + ' institution empty', t.includes('المؤسسة') && !/الرقم الميكانوغرافي\s*\n\s*\d/.test(t));
    check(name + ' no horizontal overflow', await page.evaluate(() =>
      document.documentElement.scrollWidth <= innerWidth + 1));
    await page.screenshot({ path: SHOT + '/' + shot });
    await ctx.close();
    return t;
  }
  await home('desktop', { viewport: { width: 1400, height: 950 } }, '34-الرئيسية-فارغة-حاسوب.png');
  await home('phone', { viewport: { width: 390, height: 844 } }, '35-الرئيسية-فارغة-هاتف.png');

  const ctx = await browser.newContext({ viewport: { width: 1400, height: 950 } });
  const page = await ctx.newPage(); wire(page);
  await page.goto(url); await page.waitForTimeout(1500);
  // fill institution data through the modal
  await page.click('#homeInst'); await page.waitForTimeout(400);
  await page.fill('input[data-f="8"]', 'باتنة');
  await page.fill('input[data-f="9"]', 'متوسطة');
  await page.fill('input[data-f="10"]', 'مؤسسة تجريبية');
  await page.fill('input[data-f="11"]', 'وادي الماء');
  await page.fill('input[data-f="2"]', '05043');
  await page.click('#inst-save'); await page.waitForTimeout(800);
  let t = await page.evaluate(() => document.querySelector('#homePanel').innerText);
  check('inst data reflected', t.includes('مؤسسة تجريبية') && t.includes('05043') && t.includes('باتنة'));
  // type 1000 into hajz revenues (row 3, amount col D) through the grid editor
  await page.click('.home-quick button[data-go="2"]'); await page.waitForTimeout(1500);
  const cell = page.locator('.cell.editable[data-r="2"][data-c="3"]').first();
  check('hajz amount cell editable', await cell.count() === 1);
  await cell.click(); await page.waitForTimeout(300);
  await page.keyboard.type('1000'); await page.keyboard.press('Enter');
  await page.waitForTimeout(800);
  await page.evaluate(() => showHome()); await page.waitForTimeout(1000);
  t = await page.evaluate(() => document.querySelector('#homePanel').innerText);
  check('hajz entry reflected in stats', t.includes('1,000.00'), t.split('\n').slice(0, 8).join(' | '));
  // clean the test data: fresh storage must come back empty
  await page.evaluate(() => localStorage.clear());
  await page.reload(); await page.waitForTimeout(1500);
  t = await page.evaluate(() => document.querySelector('#homePanel').innerText);
  check('clean again after storage clear', !t.includes('مؤسسة تجريبية') && (t.match(/0\.00/g) || []).length >= 3);
  // open all 41 sheets
  let opened = 0; const bad = [];
  for (let i = 0; i < 41; i++) {
    const ok = await page.evaluate(async i => {
      try { await openSheet(i); return document.querySelector('#view').innerText.length > 0; }
      catch (e) { return 'ERR ' + e.message; }
    }, i);
    await page.waitForTimeout(120);
    const txt = await page.evaluate(() => document.querySelector('#view').innerText);
    if (ok === true && !SENS.some(s => txt.includes(s))) opened++;
    else bad.push(i + ':' + ok + ':' + SENS.filter(s => txt.includes(s)).join(','));
  }
  check('41/41 sheets open empty, no sensitive/error text', opened === 41, bad.join(' '));
  check('zero JS errors', errors.length === 0, errors.slice(0, 3).join(' | '));
  check('zero external requests', external.length === 0, external.slice(0, 3).join(' | '));
  await browser.close();
  console.log(`RESULT ${pass}/${pass + fail}`);
  process.exit(fail ? 1 : 0);
})();
