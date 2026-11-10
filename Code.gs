/**
 * Office Holiday Planner (Google Apps Script web app)
 *
 * Two people share one office: James B (JB, blue) and James W (JW, red).
 * Their names, colours and allowances live on the People tab.
 *
 * The web page is Index.html. The first time you use a new Sheet, run
 * setupSheet once from the editor. Running it again will not wipe anything;
 * it only adds settings that older copies of the Sheet do not have yet.
 */

const SHEET_SETTINGS = 'Settings';
const SHEET_PEOPLE = 'People';
const SHEET_DATES = 'Key Dates';
const SHEET_BOOKINGS = 'Bookings';

const TYPE_BANK = 'Bank holiday';
const TYPE_SCHOOL = 'School holiday';
const TYPE_CLOSED = 'Christmas closure';

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const WEEKDAY_LABELS = ['M', 'T', 'W', 'T', 'F', 'S', 'S']; // Monday down to Sunday

/**
 * Shows the web page.
 * ?print=1 is the print route. The page still loads inside Google's iframe,
 * so the button opens a real tab before printing. See printYear in Index.html.
 */
function doGet(e) {
  const page = HtmlService.createTemplateFromFile('Index');
  page.printMode = !!(e && e.parameter && String(e.parameter.print) === '1');
  return page.evaluate()
    .setTitle('Office Holiday Planner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Run this once on a new Sheet. It creates the tabs and fills in the
 * 2026/27 dates. It never overwrites a tab that already exists.
 * If the Christmas closure setting is missing, it adds just that row.
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActive();

  makeSheet_(ss, SHEET_SETTINGS, ['Setting', 'Value', 'Notes'], [
    ['Holiday year start', '2026-09-01', 'First day of the holiday year (yyyy-mm-dd)'],
    ['Holiday year end', '2027-08-31', 'Last day of the holiday year (yyyy-mm-dd)'],
    ['Hours per full day', '7.4', '8am to 4pm, minus lunch. That is 37 hours a week. Use 7.5 only if you prefer that figure.'],
    ['Exam season start', '05-01', 'mm-dd (1 May)'],
    ['Exam season end', '06-30', 'mm-dd (30 June)'],
    ['Christmas closure days deducted', '2', 'Full days taken off each person once per holiday year. The employer covers the rest, including 3 free days.']
  ]);
  ensureSettings_(ss);

  makeSheet_(ss, SHEET_PEOPLE, ['Code', 'Name', 'Colour', 'Allowance hours'], [
    ['JB', 'James B', '#2563eb', '0'],
    ['JW', 'James W', '#dc2626', '0']
  ]);

  // Isle of Wight 2026/27: half terms, Easter, summer, bank holidays,
  // and the two-week Christmas shutdown (weeks of 21 Dec and 28 Dec).
  // Back in the office on Monday 4 Jan 2027. Add next year's rows yourself.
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
    ['ID', 'Person', 'Date', 'Part', 'Hours', 'Note', 'Exam override', 'Booked at', 'Clash override', 'Group ID'], []);

  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
}

/** Adds settings that were introduced after the Sheet was first set up. Does not change existing values. */
function ensureSettings_(ss) {
  const sh = ss.getSheetByName(SHEET_SETTINGS);
  if (!sh) return;
  const wanted = [
    ['Christmas closure days deducted', '2', 'Full days taken off each person once per holiday year. The employer covers the rest, including 3 free days.']
  ];
  const have = sh.getDataRange().getValues().map(function (row) { return String(row[0]).trim(); });
  wanted.forEach(function (row) {
    if (have.indexOf(row[0]) !== -1) return;
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  });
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
    .filter(function (r) { return r.join('').trim() !== ''; })
    .map(function (r) {
      const o = {};
      headers.forEach(function (h, i) { o[h] = r[i]; });
      return o;
    });
}

/** A cell from the Sheet may be plain text or a real date. */
function isDate_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
}

/** Turns a cell (text or a real date) into 'yyyy-mm-dd'. */
function ds_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).trim();
}

/** Turns a cell into 'mm-dd'. */
function md_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'MM-dd');
  const s = String(v).trim();
  return s.length > 5 ? s.slice(-5) : s;
}

/**
 * Blank means 2 days (the usual arrangement).
 * A negative number or a word that is not a number means 0, so a typo cannot add hours.
 */
function closureDays_(value) {
  if (value === undefined || value === null || String(value).trim() === '') return 2;
  const n = Number(value);
  if (!isFinite(n) || n < 0) return 0;
  return n;
}

/**
 * Turns a Settings or People cell into a number.
 * 7.4 and 7,4 both work. 1,234 is one thousand (a thousands comma).
 * 1,234.56 and 1.234,56 both work. Anything else unreadable counts as 0.
 */
function parseNumber_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : 0;
  let s = String(value == null ? '' : value).trim().replace(/\s+/g, '');
  if (!s) return 0;
  const comma = s.lastIndexOf(',');
  const dot = s.lastIndexOf('.');
  if (comma !== -1 && dot !== -1) {
    if (comma > dot) s = s.replace(/\./g, '').replace(',', '.');
    else s = s.replace(/,/g, '');
  } else if (comma !== -1) {
    const tail = s.slice(comma + 1);
    if (s.split(',').length === 2 && tail.length > 0 && tail.length !== 3) s = s.replace(',', '.');
    else s = s.replace(/,/g, '');
  }
  const n = Number(s);
  return isFinite(n) ? n : 0;
}

/** Two decimal places is enough for 7.4 and for 7.5, and it drops binary noise. */
function roundHours_(n) {
  const x = Math.round(Number(n) * 100) / 100;
  return x === 0 ? 0 : x;
}

/** A full day is the current setting. A half day is half of that. The old Hours cell is not used. */
function hoursForPart_(part, hoursFull) {
  const full = roundHours_(hoursFull);
  if (part === 'AM' || part === 'PM') return roundHours_(full / 2);
  return full;
}

/** "14.8" or "37", never 22.200000000000003. */
function hoursText_(n) {
  return roundHours_(n).toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
}

function getSettings_() {
  const s = {};
  readTable_(SHEET_SETTINGS).forEach(function (r) { s[String(r['Setting']).trim()] = r['Value']; });
  return {
    yearStart: ds_(s['Holiday year start']),
    yearEnd: ds_(s['Holiday year end']),
    hoursFull: roundHours_(parseNumber_(s['Hours per full day']) || 7.4),
    examStart: md_(s['Exam season start'] || '05-01'),
    examEnd: md_(s['Exam season end'] || '06-30'),
    closureDays: closureDays_(s['Christmas closure days deducted'])
  };
}

/**
 * The Christmas shutdown is not booked day by day.
 * If a "Christmas closure" row overlaps this holiday year, each person
 * loses closureDays x hours-per-full-day, once for the whole year.
 * Two closure rows in the same year still count once. The closed days
 * themselves stay blocked and do not use any more hours.
 */
function closureDeduction_(settings, keyDates) {
  const overlaps = keyDates.some(function (k) {
    return k.type === TYPE_CLOSED && k.start <= settings.yearEnd && k.end >= settings.yearStart;
  });
  if (!overlaps) return { applies: false, days: 0, hours: 0 };
  const days = settings.closureDays;
  return { applies: true, days: days, hours: roundHours_(days * settings.hoursFull) };
}

/**
 * Older Bookings tabs are missing columns added later.
 * Add each missing header on the end. Existing cells stay where they are.
 * Opening the page is enough. You do not need to edit the Sheet by hand.
 * A blank Clash override means no. A blank Group ID is filled in below.
 */
function ensureBookingsColumns_(sh) {
  if (!sh) return;
  const width = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  ['Clash override', 'Group ID'].forEach(function (name) {
    if (headers.indexOf(name) !== -1) return;
    sh.getRange(1, headers.length + 1).setNumberFormat('@').setValues([[name]]);
    headers.push(name);
  });
}

/** Weekends, bank holidays and the Christmas closure are not working days. */
function isBlockedDay_(ds, keyDates) {
  const dow = dayOfWeek_(ds);
  if (dow === 0 || dow === 6) return true;
  return keyDates.some(function (k) {
    return (k.type === TYPE_BANK || k.type === TYPE_CLOSED) && ds >= k.start && ds <= k.end;
  });
}

/** The next day someone would actually be in the office. Friday leads to Monday. */
function nextWorkingDay_(ds, keyDates) {
  let d = addDays_(ds, 1);
  for (let guard = 0; guard < 40 && isBlockedDay_(d, keyDates); guard++) d = addDays_(d, 1);
  return d;
}

/**
 * Old rows have no Group ID. Give the same id to consecutive working days
 * that belong to the same person, with the same part and the same note.
 * A weekend or bank holiday in between does not split them. A missed working
 * day does. Rows that already have an id are left alone.
 */
function assignMissingGroupIds_(sh, keyDates) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return;
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const col = headers.indexOf('Group ID');
  const personCol = headers.indexOf('Person');
  const dateCol = headers.indexOf('Date');
  const partCol = headers.indexOf('Part');
  const noteCol = headers.indexOf('Note');
  if (col < 0 || personCol < 0 || dateCol < 0 || partCol < 0) return;
  const pending = [];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i].join('')).trim() === '') continue;
    if (String(values[i][col] || '').trim()) continue;
    pending.push({
      row: i + 1,
      person: String(values[i][personCol]).trim(),
      date: ds_(values[i][dateCol]),
      part: String(values[i][partCol]).trim(),
      note: noteCol < 0 ? '' : String(values[i][noteCol] || '').trim()
    });
  }
  if (!pending.length) return;
  pending.sort(function (a, b) {
    if (a.person !== b.person) return a.person < b.person ? -1 : 1;
    if (a.part !== b.part) return a.part < b.part ? -1 : 1;
    if (a.note !== b.note) return a.note < b.note ? -1 : 1;
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    return 0;
  });
  let group = [];
  function flush() {
    if (!group.length) return;
    const id = Utilities.getUuid().slice(0, 8);
    group.forEach(function (item) {
      sh.getRange(item.row, col + 1).setNumberFormat('@').setValues([[id]]);
    });
    group = [];
  }
  pending.forEach(function (item) {
    const prev = group[group.length - 1];
    const broken = prev && (prev.person !== item.person || prev.part !== item.part || prev.note !== item.note || nextWorkingDay_(prev.date, keyDates) !== item.date);
    if (!prev || broken) flush();
    group.push(item);
  });
  flush();
}

/**
 * If a cancel took the middle out of a block, split what is left into
 * separate bookings. The first stretch keeps its id. A normal block,
 * with only weekends and bank holidays in the gaps, is left as it is.
 */
function tidyGroups_(sh, keyDates) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return;
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const col = headers.indexOf('Group ID');
  const personCol = headers.indexOf('Person');
  const dateCol = headers.indexOf('Date');
  const partCol = headers.indexOf('Part');
  const noteCol = headers.indexOf('Note');
  if (col < 0 || dateCol < 0) return;
  const groups = {};
  for (let i = 1; i < values.length; i++) {
    if (String(values[i].join('')).trim() === '') continue;
    const gid = String(values[i][col] || '').trim();
    if (!gid) continue;
    if (!groups[gid]) groups[gid] = [];
    groups[gid].push({
      row: i + 1,
      person: personCol < 0 ? '' : String(values[i][personCol]).trim(),
      date: ds_(values[i][dateCol]),
      part: partCol < 0 ? '' : String(values[i][partCol]).trim(),
      note: noteCol < 0 ? '' : String(values[i][noteCol] || '').trim()
    });
  }
  Object.keys(groups).forEach(function (gid) {
    const items = groups[gid].sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    let runStart = 0;
    for (let i = 1; i <= items.length; i++) {
      const prev = items[i - 1];
      const cur = items[i];
      const broken = !cur || prev.person !== cur.person || prev.part !== cur.part || prev.note !== cur.note || nextWorkingDay_(prev.date, keyDates) !== cur.date;
      if (!broken) continue;
      if (runStart > 0) {
        const id = Utilities.getUuid().slice(0, 8);
        for (let j = runStart; j < i; j++) {
          sh.getRange(items[j].row, col + 1).setNumberFormat('@').setValues([[id]]);
        }
      }
      runStart = i;
    }
  });
}

/**
 * The Hours column is only a note of what we last calculated.
 * Rewrite it when it does not match the current Hours per full day,
 * so the Sheet agrees with the cards. Part is what actually counts.
 */
function syncStoredHours_(sh, hoursFull) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return;
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const partCol = headers.indexOf('Part');
  const hoursCol = headers.indexOf('Hours');
  if (partCol < 0 || hoursCol < 0) return;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i].join('')).trim() === '') continue;
    const part = String(values[i][partCol]).trim();
    if (part !== 'Full' && part !== 'AM' && part !== 'PM') continue;
    const want = hoursForPart_(part, hoursFull);
    const have = roundHours_(parseNumber_(values[i][hoursCol]));
    if (have === want) continue;
    sh.getRange(i + 1, hoursCol + 1).setNumberFormat('@').setValues([[hoursText_(want)]]);
  }
}

/** Everything the page needs. Called by the web page. */
function readBookings_(hoursFull) {
  return readTable_(SHEET_BOOKINGS).map(function (b) {
    const part = String(b['Part']).trim();
    return {
      id: String(b['ID']),
      groupId: String(b['Group ID'] || '').trim(),
      person: String(b['Person']).trim(),
      date: ds_(b['Date']),
      part: part,
      hours: hoursForPart_(part, hoursFull),
      note: String(b['Note'] || ''),
      examOverride: String(b['Exam override']).toUpperCase() === 'TRUE',
      clashOverride: String(b['Clash override']).toUpperCase() === 'TRUE'
    };
  });
}

function getData() {
  const bookSh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
  if (bookSh) ensureBookingsColumns_(bookSh);
  const s = getSettings_();
  const keyDates = readTable_(SHEET_DATES).map(function (d) {
    return {
      type: String(d['Type']).trim(),
      start: ds_(d['Start']),
      end: ds_(d['End'] || d['Start']),
      name: String(d['Name'] || '')
    };
  });
  if (bookSh) {
    assignMissingGroupIds_(bookSh, keyDates);
    tidyGroups_(bookSh, keyDates);
    syncStoredHours_(bookSh, s.hoursFull);
  }
  const bookings = readBookings_(s.hoursFull);
  const closure = closureDeduction_(s, keyDates);
  const people = readTable_(SHEET_PEOPLE).map(function (p) {
    const code = String(p['Code']).trim();
    const allowance = roundHours_(parseNumber_(p['Allowance hours']));
    const holidayHours = bookings
      .filter(function (b) { return b.person === code && b.date >= s.yearStart && b.date <= s.yearEnd; })
      .reduce(function (sum, b) { return sum + b.hours; }, 0);
    // Booked includes the one-off Christmas closure deduction.
    const booked = roundHours_(holidayHours + closure.hours);
    return {
      code: code,
      name: String(p['Name']),
      colour: String(p['Colour'] || '#64748b'),
      allowance: allowance,
      booked: booked,
      remaining: roundHours_(allowance - booked)
    };
  });
  return Object.assign({}, s, {
    people: people,
    bookings: bookings,
    keyDates: keyDates,
    closure: closure,
    today: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    yearMonths: buildYearMonths_(s.yearStart, s.yearEnd)
  });
}

/* ---------- year view ---------- */

/**
 * Builds the month blocks for the year view.
 *
 * Each month is drawn like the Isle of Wight term-dates poster:
 * weekdays run DOWN the left (Monday first) and the weeks run ACROSS
 * as columns. 1 September 2026 is a Tuesday, so it sits on the Tuesday
 * row of the first column and the Monday above it is empty.
 *
 * Every calendar month from the start month through the end month is
 * included. Days outside the exact start and end dates stay in the grid
 * (so the shape does not break) but inYear is false, and the page will
 * not let you book them.
 *
 * The tests call this directly. The page receives the same thing from getData.
 */
function buildYearMonths_(yearStart, yearEnd) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(yearStart)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(yearEnd))) {
    return [];
  }
  const start = yearStart.split('-').map(Number);
  const end = yearEnd.split('-').map(Number);
  if (start[1] < 1 || start[1] > 12 || end[1] < 1 || end[1] > 12) return [];

  const months = [];
  let y = start[0];
  let m = start[1];
  let guard = 0;
  while ((y < end[0] || (y === end[0] && m <= end[1])) && guard < 36) {
    months.push(buildMonthBlock_(y, m, yearStart, yearEnd));
    m += 1;
    if (m > 12) { m = 1; y += 1; }
    guard += 1;
  }
  return months;
}

function buildMonthBlock_(year, month, yearStart, yearEnd) {
  const dim = daysInMonth_(year, month);
  const first = isoDate_(year, month, 1);
  // dayOfWeek_ is 0 = Sunday. This converts it so 0 = Monday.
  const firstRow = (dayOfWeek_(first) + 6) % 7;
  const columns = Math.floor((firstRow + dim - 1) / 7) + 1;
  const rows = [];
  for (let r = 0; r < 7; r++) {
    const cells = [];
    for (let c = 0; c < columns; c++) cells.push(null);
    rows.push({ label: WEEKDAY_LABELS[r], cells: cells });
  }
  for (let day = 1; day <= dim; day++) {
    const offset = firstRow + (day - 1);
    const date = isoDate_(year, month, day);
    rows[offset % 7].cells[Math.floor(offset / 7)] = {
      date: date,
      day: day,
      inYear: date >= yearStart && date <= yearEnd
    };
  }
  return {
    year: year,
    month: month,
    title: MONTH_NAMES[month - 1] + ' ' + year,
    columns: columns,
    rows: rows
  };
}

function daysInMonth_(year, month) {
  // Day 0 of the next month is the last day of this month.
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function isoDate_(year, month, day) {
  return year + '-' + (month < 10 ? '0' : '') + month + '-' + (day < 10 ? '0' : '') + day;
}

/* ---------- booking rules ---------- */

function halves_(part) { return part === 'Full' ? ['AM', 'PM'] : [part]; }
function overlaps_(a, b) { return halves_(a).some(function (h) { return halves_(b).indexOf(h) !== -1; }); }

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
 * req = { person:'JB', start:'2027-02-15', end:'2027-02-19', part:'Full'|'AM'|'PM',
 *         note:'', examOverride:false, clashOverride:false }
 *
 * Weekends, bank holidays and the Christmas closure inside the range are
 * skipped. Closure days are not a clash: both people are meant to be off,
 * and the allowance for that shutdown is taken once for the year
 * (see closureDeduction_), not from these days.
 *
 * A normal working day is a clash when the other person is already off for
 * the same half. That is allowed only if clashOverride is ticked and the
 * note says who approved it. Booking over your own day is never allowed.
 */
function bookHoliday(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = getData();
    const person = data.people.find(function (p) { return p.code === req.person; });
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
    const hoursEach = roundHours_(part === 'Full' ? data.hoursFull : data.hoursFull / 2);
    const note = String(req.note || '').trim();
    const problems = [];
    const days = [];
    const clashes = [];
    let examHit = false;

    for (let d = start, guard = 0; d <= end && guard < 400; d = addDays_(d, 1), guard++) {
      const dow = dayOfWeek_(d);
      if (dow === 0 || dow === 6) continue;
      const blocked = data.keyDates.find(function (k) {
        return (k.type === TYPE_BANK || k.type === TYPE_CLOSED) && d >= k.start && d <= k.end;
      });
      if (blocked) continue; // not a working day, and not a clash

      const mine = data.bookings.find(function (b) { return b.person === person.code && b.date === d && overlaps_(b.part, part); });
      if (mine) { problems.push(d + ': you already have this booked.'); continue; }

      const other = data.bookings.find(function (b) { return b.person !== person.code && b.date === d && overlaps_(b.part, part); });
      if (other && !req.clashOverride) {
        const o = data.people.find(function (p) { return p.code === other.person; });
        problems.push(d + ': ' + (o ? o.name : other.person) + ' is already off (' + other.part + '), so someone must be in.');
        continue;
      }
      if (other) clashes.push(d);

      const md = d.slice(5);
      if (md >= data.examStart && md <= data.examEnd) examHit = true;
      days.push(d);
    }

    if (problems.length) throw new Error('Not booked:\n' + problems.join('\n'));
    if (!days.length) throw new Error('There are no working days to book in that range.');
    if (clashes.length && !note) throw new Error('Please add a note saying who approved you both being off.');
    if (examHit && !req.examOverride) {
      throw new Error('That includes exam season. If it has been agreed, tick "Agreed exception" and add a note.');
    }
    if (examHit && !note) throw new Error('Please add a note saying who agreed the exam season exception.');

    const total = roundHours_(days.length * hoursEach);
    if (total > roundHours_(person.remaining)) {
      throw new Error('That needs ' + hoursText_(total) + ' hours but ' + person.name + ' only has ' + hoursText_(person.remaining) + ' left.');
    }

    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const clashOn = {};
    clashes.forEach(function (d) { clashOn[d] = true; });
    const groupId = Utilities.getUuid().slice(0, 8);
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
    ensureBookingsColumns_(sh);
    const width = Math.max(sh.getLastColumn(), 1);
    const headers = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
    while (headers.length && !headers[headers.length - 1]) headers.pop();
    const rows = days.map(function (d) {
      const record = {
        'ID': Utilities.getUuid().slice(0, 8),
        'Person': person.code,
        'Date': d,
        'Part': part,
        'Hours': String(hoursEach),
        'Note': note,
        'Exam override': (examHit && (d.slice(5) >= data.examStart && d.slice(5) <= data.examEnd)) ? 'TRUE' : 'FALSE',
        'Booked at': now,
        'Clash override': clashOn[d] ? 'TRUE' : 'FALSE',
        'Group ID': groupId
      };
      return headers.map(function (h) { return record[h] !== undefined ? record[h] : ''; });
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}

/** Cancels one booked day. Called from that day's booking form. The rest of the group stays. */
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

/**
 * Cancels every day in one booking. Called from Upcoming holiday.
 * Rows are deleted from the bottom of the sheet upwards so each delete
 * does not shift a row we have not looked at yet.
 */
function cancelGroup(groupId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const gid = String(groupId || '').trim();
    if (!gid) throw new Error('Choose a booking to cancel.');
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
    const values = sh.getDataRange().getValues();
    const headers = values[0].map(function (h) { return String(h).trim(); });
    const col = headers.indexOf('Group ID');
    if (col < 0) throw new Error('The Bookings tab has no Group ID column. Reload the page and try again.');
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][col] || '').trim() === gid) sh.deleteRow(i + 1);
    }
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cancels this person's booked days between two dates, including when that
 * is only part of a longer block. Other people's rows are left alone.
 * req = { person:'JB', start:'2027-02-22', end:'2027-02-26' }
 */
function cancelDates(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const who = String(req && req.person || '').trim();
    const start = String(req && req.start || '');
    const end = String(req && (req.end || req.start) || '');
    const re = /^\d{4}-\d{2}-\d{2}$/;
    if (!who) throw new Error('Pick who the dates belong to first.');
    if (!re.test(start) || !re.test(end)) throw new Error('Please choose valid dates.');
    if (end < start) throw new Error('The end date is before the start date.');
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_BOOKINGS);
    const values = sh.getDataRange().getValues();
    const headers = values[0].map(function (h) { return String(h).trim(); });
    const personCol = headers.indexOf('Person');
    const dateCol = headers.indexOf('Date');
    if (personCol < 0 || dateCol < 0) throw new Error('The Bookings tab is missing columns. Reload the page and try again.');
    let removed = 0;
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i].join('')).trim() === '') continue;
      const person = String(values[i][personCol]).trim();
      const date = ds_(values[i][dateCol]);
      if (person === who && date >= start && date <= end) {
        sh.deleteRow(i + 1);
        removed++;
      }
    }
    if (!removed) throw new Error('There are no booked days to cancel in that range.');
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}
