/**
 * Renders Index.html with data from the real booking rules (a fake Sheet)
 * and saves desktop and phone screenshots. Google Apps Script cannot run here.
 *
 *   node preview/render.js
 */

const fs = require('fs');
const http = require('http');
const path = require('path');
const puppeteer = require('puppeteer-core');
const { freshApp, setAllowance } = require('../test/helpers');

const ROOT = path.join(__dirname, '..');
const CHROME = process.env.CHROME_PATH || '/usr/bin/google-chrome';

function book(app, req) {
  app.bookHoliday(Object.assign({ note: '', examOverride: false, part: 'Full' }, req));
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
  if (at < 0) throw new Error('Could not find load() in Index.html');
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

function serve(html) {
  return new Promise(function (resolve) {
    const server = http.createServer(function (req, res) {
      res.setHeader('content-type', 'text/html; charset=utf-8');
      res.end(html);
    });
    server.listen(0, '127.0.0.1', function () {
      resolve({ server: server, url: 'http://127.0.0.1:' + server.address().port + '/' });
    });
  });
}

function columnCount(value) {
  return String(value).trim().split(/\s+/).filter(Boolean).length;
}

async function shot(page, file) {
  await page.screenshot({ path: file, fullPage: true });
  console.log('wrote', file);
}

async function main() {
  const data = sampleData();
  if (!data.closure || data.closure.hours !== 14.8) {
    throw new Error('Expected the sample year to deduct 14.8 closure hours, got ' + JSON.stringify(data.closure));
  }
  const html = pageHtml(data);
  const served = await serve(html);
  const browser = await puppeteer.launch({
    executablePath: CHROME,
    headless: 'new',
    args: ['--no-sandbox', '--disable-dev-shm-usage', '--hide-scrollbars', '--font-render-hinting=none']
  });
  try {
    const page = await browser.newPage();
    await page.setViewport({ width: 1280, height: 900, deviceScaleFactor: 1 });
    await page.goto(served.url, { waitUntil: 'domcontentloaded' });
    await page.waitForSelector('.yeargrid .month');
    const months = await page.$$eval('.yeargrid .month', function (nodes) { return nodes.length; });
    if (months !== 12) throw new Error('Expected 12 month blocks, saw ' + months);
    const desktopCols = columnCount(await page.$eval('.yeargrid', function (el) {
      return getComputedStyle(el).gridTemplateColumns;
    }));
    if (desktopCols !== 3) throw new Error('Desktop year view should be 3 columns, saw ' + desktopCols);

    const closureText = await page.$eval('.closure-line', function (el) { return el.textContent; });
    if (closureText !== 'Christmas closure: 16h (2 days)') {
      throw new Error('Unexpected closure line: ' + closureText);
    }
    const closedDay = await page.$eval('[data-date="2026-12-22"]', function (el) { return el.textContent; });
    if (closedDay.indexOf('JB') < 0 || closedDay.indexOf('JW') < 0) {
      throw new Error('Closure day should show both people, saw ' + closedDay);
    }
    const split = await page.$eval('[data-date="2026-11-18"]', function (el) { return el.textContent; });
    if (split.indexOf('JB') < 0 || split.indexOf('JW') < 0) {
      throw new Error('Half day should show both halves, saw ' + split);
    }
    const today = await page.$('[data-date="' + data.today + '"].today');
    if (!today) throw new Error('Today is not marked: ' + data.today);

    const docs = path.join(ROOT, 'docs', 'screenshots');
    const artifacts = '/opt/cursor/artifacts';
    fs.mkdirSync(docs, { recursive: true });
    fs.mkdirSync(artifacts, { recursive: true });
    await shot(page, path.join(docs, 'year-view-desktop.png'));
    await shot(page, path.join(artifacts, 'year_view_desktop.png'));

    await page.setViewport({ width: 800, height: 900, deviceScaleFactor: 1 });
    const tabletCols = columnCount(await page.$eval('.yeargrid', function (el) {
      return getComputedStyle(el).gridTemplateColumns;
    }));
    if (tabletCols !== 2) throw new Error('800px width should be 2 columns, saw ' + tabletCols);

    await page.setViewport({ width: 390, height: 844, deviceScaleFactor: 2, isMobile: true, hasTouch: true });
    const phoneCols = columnCount(await page.$eval('.yeargrid', function (el) {
      return getComputedStyle(el).gridTemplateColumns;
    }));
    if (phoneCols !== 1) throw new Error('Phone width should be 1 column, saw ' + phoneCols);
    await shot(page, path.join(docs, 'year-view-mobile.png'));
    await shot(page, path.join(artifacts, 'year_view_mobile.png'));

    console.log('today', data.today, 'closure', closureText);
  } finally {
    await browser.close();
    served.server.close();
  }
}

main().catch(function (err) {
  console.error(err);
  process.exit(1);
});
