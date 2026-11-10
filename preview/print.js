/**
 * Builds a landscape A4 print of the year view and saves a PDF plus a preview image.
 *   node preview/print.js
 */

const fs = require('fs');
const http = require('http');
const path = require('path');
const puppeteer = require('puppeteer-core');
const { freshApp, setAllowance } = require('../test/helpers');

const ROOT = path.join(__dirname, '..');
const CHROME = process.env.CHROME_PATH || '/usr/bin/google-chrome';

function book(app, req) {
  app.bookHoliday(Object.assign({ note: '', examOverride: false, clashOverride: false, part: 'Full' }, req));
}

function sampleData() {
  const app = freshApp();
  setAllowance(app, 'JB', 160);
  setAllowance(app, 'JW', 200);
  book(app, { person: 'JW', start: '2026-10-19', end: '2026-10-23' });
  book(app, { person: 'JB', start: '2026-11-12', end: '2026-11-12' });
  book(app, { person: 'JB', start: '2026-11-18', end: '2026-11-18', part: 'AM' });
  book(app, { person: 'JW', start: '2026-11-18', end: '2026-11-18', part: 'PM' });
  book(app, { person: 'JB', start: '2026-12-18', end: '2026-12-18' });
  book(app, { person: 'JW', start: '2026-11-12', end: '2026-11-12', clashOverride: true, note: 'Approved by Sam' });
  book(app, { person: 'JW', start: '2027-02-15', end: '2027-02-19' });
  book(app, { person: 'JB', start: '2027-04-06', end: '2027-04-08' });
  book(app, {
    person: 'JB',
    start: '2027-05-10',
    end: '2027-05-11',
    examOverride: true,
    note: 'Agreed with James W'
  });
  book(app, { person: 'JW', start: '2027-08-02', end: '2027-08-06' });
  return app.getData();
}

function pageHtml(data) {
  let index = fs.readFileSync(path.join(ROOT, 'Index.html'), 'utf8');
  index = index.replace(/<\?!=\s*printMode[\s\S]*?\?>/g, 'false');
  const json = JSON.stringify(data).replace(/</g, '\\u003c');
  const at = index.lastIndexOf('load();');
  const mock = `
var MOCK = ${json};
function mockRunner() {
  var ok, runner;
  runner = {
    withSuccessHandler: function (fn) { ok = fn; return runner; },
    withFailureHandler: function () { return runner; },
    getData: function () { ok(MOCK); },
    bookHoliday: function () { ok(MOCK); },
    cancelBooking: function () { ok(MOCK); }
  };
  return runner;
}
var google = { script: { run: mockRunner() } };
load();
</script>
</body>
</html>
`;
  return index.slice(0, at) + mock;
}

function pdfPageCount(file) {
  const text = fs.readFileSync(file).toString('latin1');
  const matches = text.match(/\/Type\s*\/Page(?!s)/g);
  return matches ? matches.length : 0;
}

async function main() {
  const data = sampleData();
  const html = pageHtml(data);
  const server = http.createServer(function (req, res) {
    res.setHeader('content-type', 'text/html; charset=utf-8');
    res.end(html);
  });
  await new Promise(function (resolve) { server.listen(0, '127.0.0.1', resolve); });
  const url = 'http://127.0.0.1:' + server.address().port + '/';
  const browser = await puppeteer.launch({
    executablePath: CHROME,
    headless: 'new',
    args: ['--no-sandbox', '--disable-dev-shm-usage', '--font-render-hinting=none']
  });
  const docs = path.join(ROOT, 'docs', 'screenshots');
  const artifacts = '/opt/cursor/artifacts';
  fs.mkdirSync(docs, { recursive: true });
  fs.mkdirSync(artifacts, { recursive: true });
  const pdfPath = path.join(artifacts, 'print_year.pdf');
  const pdfCopy = path.join(docs, 'print-year.pdf');
  try {
    const page = await browser.newPage();
    page.on('pageerror', function (err) { console.log('PAGEERROR', err.message); });
    await page.setViewport({ width: 794, height: 1123, deviceScaleFactor: 2 });
    await page.goto(url, { waitUntil: 'domcontentloaded' });
    await page.waitForSelector('.yeargrid .month');
    await page.emulateMediaType('print');
    const summary = await page.$eval('#printSummary', function (el) { return el.textContent; });
    if (summary.indexOf('James B') < 0 || summary.indexOf('remaining') < 0) {
      throw new Error('Print summary missing: ' + summary);
    }
    const cols = await page.$eval('.yeargrid', function (el) {
      return getComputedStyle(el).gridTemplateColumns.split(/\s+/).filter(Boolean).length;
    });
    if (cols !== 3) throw new Error('Print layout should be 3 columns, saw ' + cols);
    const hidden = await page.$eval('.list', function (el) { return getComputedStyle(el).display; });
    if (hidden !== 'none') throw new Error('Upcoming list should be hidden when printing, display=' + hidden);
    const clash = await page.$eval('[data-date="2026-11-12"]', function (el) { return el.className; });
    if (clash.indexOf('clash') < 0) throw new Error('Approved both-off day is not marked: ' + clash);

    await page.pdf({
      path: pdfPath,
      printBackground: true,
      preferCSSPageSize: true,
      displayHeaderFooter: false
    });
    fs.copyFileSync(pdfPath, pdfCopy);
    const pages = pdfPageCount(pdfPath);
    const media = fs.readFileSync(pdfPath).toString('latin1').match(/\/MediaBox\s*\[([^\]]+)\]/);
    const box = media ? media[1].trim().split(/\s+/).map(Number) : [];
    const portrait = box.length === 4 && box[3] > box[2];
    console.log('pdf pages', pages, 'mediabox', box.join(' '), 'summary', summary);
    if (pages !== 1) throw new Error('Portrait year should fit on 1 page, saw ' + pages);
    if (!portrait) throw new Error('Expected a portrait page');

    await page.screenshot({ path: path.join(artifacts, 'print_year_preview.png'), fullPage: true });
    await page.screenshot({ path: path.join(docs, 'print-year-preview.png'), fullPage: true });
    console.log('wrote', pdfPath);
  } finally {
    await browser.close();
    server.close();
  }
}

main().catch(function (err) {
  console.error(err);
  process.exit(1);
});
