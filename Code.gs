/**
 * Office Holiday Planner (Google Apps Script web app)
 * James B (blue) and James W (red).
 *
 * First time: run setupSheet() once from the Apps Script editor.
 */

const SHEET_SETTINGS = 'Settings';
const SHEET_PEOPLE = 'People';
const SHEET_DATES = 'Key Dates';
const SHEET_BOOKINGS = 'Bookings';

const TYPE_BANK = 'Bank holiday';
const TYPE_SCHOOL = 'School holiday';
const TYPE_CLOSED = 'Christmas closure';

/** Shows the web page. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Office Holiday Planner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run this ONCE. It creates the tabs and fills in the 2026/27 dates. It never overwrites a tab that already exists. */
function setupSheet() {
  const ss = SpreadsheetApp.getActive();

  makeSheet_(ss, SHEET_SETTINGS, ['Setting', 'Value', 'Notes'], [
    ['Holiday year start', '2026-09-01', 'First day of the holiday year (yyyy-mm-dd)'],
    ['Holiday year end', '2027-08-31', 'Last day of the holiday year (yyyy-mm-dd)'],
    ['Hours per full day', '8', '8am-4pm. Change to 7.5 if there is an unpaid 30 min break'],
    ['Exam season start', '05-01', 'mm-dd (1 May)'],
    ['Exam season end', '06-30', 'mm-dd (30 June)']
  ]);

  makeSheet_(ss, SHEET_PEOPLE, ['Code', 'Name', 'Colour', 'Allowance hours'], [
    ['JB', 'James B', '#2563eb', '0'],
    ['JW', 'James W', '#dc2626', '0']
  ]);

  makeSheet_(ss, SHEET_DATES, ['Type', 'Start', 'End', 'Name'], [
    [TYPE_BANK, '2026-12-25', '2026-12-25', 'Christmas Day'],
    [TYPE_BANK, '2026-12-28', '2026-12-28', 'Boxing Day (substitute day)'],
    [TYPE_BANK, '2027-01-01', '2027-01-01', "New Year's Day"],
    [TYPE_BANK, '2027-03-26', '2027-03-26', 'Good Friday'],
    [TYPE_BANK, '2027-03-29', '2027-03-29', 'Easter Monday'],
    [TYPE_BANK, '2027-05-03', '2027-05-03', 'Early May bank holiday'],
    [TYPE_BANK, '2027-05-31', '2027-05-31', 'Spring bank holiday'],
    [TYPE_BANK, '2027-08-30', '2027-08-30', 'Summer bank holiday'],
    [TYPE_CLOSED, '2026-12-21', '2027-01-01', 'Christmas closure'],
    [TYPE_SCHOOL, '2026-10-19', '2026-10-30', 'October half term'],
    [TYPE_SCHOOL, '2027-02-15', '2027-02-19', 'February half term'],
    [TYPE_SCHOOL, '2027-03-26', '2027-04-09', 'Easter holidays'],
    [TYPE_SCHOOL, '2027-05-31', '2027-06-04', 'May half term'],
    [TYPE_SCHOOL, '2027-07-29', '2027-08-31', 'Summer holidays']
  ]);

  makeSheet_(ss, SHEET_BOOKINGS,
    ['ID', 'Person', 'Date', 'Part', 'Hours', 'Note', 'Exam override', 'Booked at'], []);

  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
}

function makeSheet_(ss, name, headers, rows) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1000, headers.length).setNumberFormat('@'); // plain text, so dates don't shift
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1f5f9');
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
}

/* ---------- reading the Sheet ---------- */

function readTable_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('The "' + name + '" tab is missing. Run setupSheet first.');
  const values = sh.getDataRange().getValues();
  const headers = values.shift().map(String);
  return values
    .filter(r => r.join('').trim() !== '')
    .map(r => {
      const o = {};
      headers.forEach((h, i) => { o[h] = r[i]; });
      return o;
    });
}

/** Turns a cell (text or a real date) into 'yyyy-mm-dd'. */
function ds_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).trim();
}

/** Turns a cell into 'mm-dd'. */
function md_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'MM-dd');
  const s = String(v).trim();
  return s.length > 5 ? s.slice(-5) : s;
}

function getSettings_() {
  const s = {};
  readTable_(SHEET_SETTINGS).forEach(r => { s[String(r['Setting']).trim()] = r['Value']; });
  return {
    yearStart: ds_(s['Holiday year start']),
    yearEnd: ds_(s['Holiday year end']),
    hoursFull: Number(s['Hours per full day']) || 8,
    examStart: md_(s['Exam season start'] || '05-01'),
    examEnd: md_(s['Exam season end'] || '06-30')
  };
}

/** Everything the page needs. Called by the web page. */
function getData() {
  const s = getSettings_();
  const bookings = readTable_(SHEET_BOOKINGS).map(b => ({
    id: String(b['ID']),
    person: String(b['Person']).trim(),
    date: ds_(b['Date']),
    part: String(b['Part']).trim(),
    hours: Number(b['Hours']) || 0,
    note: String(b['Note'] || ''),
    examOverride: String(b['Exam override']).toUpperCase() === 'TRUE'
  }));
  const people = readTable_(SHEET_PEOPLE).map(p => {
    const code = String(p['Code']).trim();
    const allowance = Number(p['Allowance hours']) || 0;
    const booked = bookings
      .filter(b => b.person === code && b.date >= s.yearStart && b.date <= s.yearEnd)
      .reduce((sum, b) => sum + b.hours, 0);
    return { code, name: String(p['Name']), colour: String(p['Colour'] || '#64748b'),
             allowance, booked, remaining: allowance - booked };
  });
  const keyDates = readTable_(SHEET_DATES).map(d => ({
    type: String(d['Type']).trim(),
    start: ds_(d['Start']),
    end: ds_(d['End'] || d['Start']),
    name: String(d['Name'] || '')
  }));
  return Object.assign({}, s, {
    people, bookings, keyDates,
    today: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
  });
}

/* ---------- booking rules ---------- */

function halves_(part) { return part === 'Full' ? ['AM', 'PM'] : [part]; }
function overlaps_(a, b) { return halves_(a).some(h => halves_(b).indexOf(h) !== -1); }

function dayOfWeek_(ds) {
  const p = ds.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); // 0 Sun ... 6 Sat
}

function addDays_(ds, n) {
  const p = ds.split('-').map(Number);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.toISOString().slice(0, 10);
}

/**
 * Books holiday. Called by the web page.
 * req = { person:'JB', start:'2027-02-15', end:'2027-02-19', part:'Full'|'AM'|'PM', note:'', examOverride:false }
 * Weekends, bank holidays and the Christmas closure inside the range are skipped automatically.
 */
function bookHoliday(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = getData();
    const person = data.people.find(p => p.code === req.person);
    if (!person) throw new Error('Pick who is booking first.');
    const part = ['Full', 'AM', 'PM'].indexOf(req.part) !== -1 ? req.part : 'Full';
    const re = /^\d{4}-\d{2}-\d{2}$/;
    const start = String(req.start || '');
    const end = String(req.end || req.start || '');
    if (!re.test(start) || !re.test(end)) throw new Error('Please choose valid dates.');
    if (end < start) throw new Error('The end date is before the start date.');
    if (start < data.yearStart || end > data.yearEnd) {
      throw new Error('Dates must be inside the holiday year (' + data.yearStart + ' to ' + data.yearEnd + ').');
    }
    const hoursEach = part === 'Full' ? data.hoursFull : data.hoursFull / 2;
    const note = String(req.note || '').trim();
    const problems = [];
    const days = [];
    let examHit = false;

    for (let d = start, guard = 0; d <= end && guard < 400; d = addDays_(d, 1), guard++) {
      const dow = dayOfWeek_(d);
      if (dow === 0 || dow === 6) continue;
      const blocked = data.keyDates.find(k => (k.type === TYPE_BANK || k.type === TYPE_CLOSED) && d >= k.start && d <= k.end);
      if (blocked) continue; // not a working day, no hours needed

      const mine = data.bookings.find(b => b.person === person.code && b.date === d && overlaps_(b.part, part));
      if (mine) { problems.push(d + ': you already have this booked.'); continue; }

      const other = data.bookings.find(b => b.person !== person.code && b.date === d && overlaps_(b.part, part));
      if (other) {
        const o = data.people.find(p => p.code === other.person);
        problems.push(d + ': ' + (o ? o.name : other.person) + ' is already off (' + other.part + '), so someone must be in.');
        continue;
      }

      const md = d.slice(5);
      if (md >= data.examStart && md <= data.examEnd) examHit = true;
      days.push(d);
    }

    if (problems.length) throw new Error('Not booked:\n' + problems.join('\n'));
    if (!days.length) throw new Error('There are no working days to book in that range.');
    if (examHit && !req.examOverride) {
      throw new Error('That includes exam season. If it has been agreed, tick "Agreed exception" and add a note.');
    }
    if (examHit && !note) throw new Error('Please add a note saying who agreed the exam season exception.');

    const total = days.length * hoursEach;
    if (total > person.remaining) {
      throw new Error('That needs ' + total + ' hours but ' + person.name + ' only has ' + person.remaining + ' left.');
    }

    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const rows = days.map(d => [
      Utilities.getUuid().slice(0, 8), person.code, d, part, String(hoursEach), note,
      (examHit && (d.slice(5) >= data.examStart && d.slice(5) <= data.examEnd)) ? 'TRUE' : 'FALSE', now
    ]);
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}

/** Cancels one booked day. Called by the web page. */
function cancelBooking(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
    const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
    for (let i = ids.length - 1; i >= 1; i--) {
      if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 1); break; }
    }
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}
