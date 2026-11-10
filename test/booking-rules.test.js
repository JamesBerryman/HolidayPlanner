/**
 * Booking rules from Code.gs, run against a fake Sheet.
 * Apps Script itself cannot run here.
 *
 * The Christmas closure (21 Dec 2026 to 1 Jan 2027) is not deducted day by
 * day. Each person loses 2 full days once for the holiday year.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { freshApp, loadApp, setSetting, setAllowance, person } = require('./helpers');

function appWith(hours) {
  const app = freshApp();
  setAllowance(app, 'JB', hours.JB);
  setAllowance(app, 'JW', hours.JW);
  return app;
}

function book(app, req) {
  return app.bookHoliday(Object.assign({ note: '', examOverride: false, part: 'Full' }, req));
}

test('setup fills the 2026/27 closure and only adds the new setting once', () => {
  const app = freshApp();
  app.setupSheet();
  const settings = app.SpreadsheetApp.getActive().getSheetByName('Settings').getDataRange().getValues();
  const closureRows = settings.filter(function (row) { return row[0] === 'Christmas closure days deducted'; });
  assert.equal(closureRows.length, 1);
  assert.equal(closureRows[0][1], '2');

  const data = app.getData();
  const closure = data.keyDates.find(function (k) { return k.type === 'Christmas closure'; });
  assert.equal(closure.start, '2026-12-21');
  assert.equal(closure.end, '2027-01-01');
  assert.equal(data.closure.applies, true);
  assert.equal(data.closure.days, 2);
  assert.equal(data.closure.hours, 16);
});

test('an older Sheet gains the closure setting without losing allowances', () => {
  const app = loadApp({
    Settings: [
      ['Setting', 'Value', 'Notes'],
      ['Holiday year start', '2026-09-01', ''],
      ['Holiday year end', '2027-08-31', ''],
      ['Hours per full day', '8', ''],
      ['Exam season start', '05-01', ''],
      ['Exam season end', '06-30', '']
    ],
    People: [
      ['Code', 'Name', 'Colour', 'Allowance hours'],
      ['JB', 'James B', '#2563eb', '40'],
      ['JW', 'James W', '#dc2626', '40']
    ],
    'Key Dates': [
      ['Type', 'Start', 'End', 'Name'],
      ['Christmas closure', '2026-12-21', '2027-01-01', 'Christmas closure']
    ],
    Bookings: [['ID', 'Person', 'Date', 'Part', 'Hours', 'Note', 'Exam override', 'Booked at']]
  });
  app.setupSheet();
  const data = app.getData();
  assert.equal(person(data, 'JB').allowance, 40);
  assert.equal(person(data, 'JB').booked, 16);
  assert.equal(person(data, 'JB').remaining, 24);
  const settings = app.SpreadsheetApp.getActive().getSheetByName('Settings').getDataRange().getValues();
  assert.equal(settings.filter(function (row) { return row[0] === 'Christmas closure days deducted'; }).length, 1);
});

test('each person loses 2 full days for the closure, not one hour per closed day', () => {
  const app = appWith({ JB: 160, JW: 120 });
  const data = app.getData();
  assert.equal(data.bookings.length, 0);
  assert.equal(person(data, 'JB').booked, 16);
  assert.equal(person(data, 'JW').booked, 16);
  assert.equal(person(data, 'JB').remaining, 144);
  assert.equal(person(data, 'JW').remaining, 104);
});

test('a blank closure setting means 2 days, zero means nothing, and a typo means nothing', () => {
  const blank = freshApp();
  const sh = blank.SpreadsheetApp.getActive().getSheetByName('Settings');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === 'Christmas closure days deducted') sh.deleteRow(i + 1);
  }
  setAllowance(blank, 'JB', 40);
  assert.equal(blank.getData().closure.days, 2);
  assert.equal(person(blank.getData(), 'JB').booked, 16);

  const none = freshApp();
  setSetting(none, 'Christmas closure days deducted', 0);
  setAllowance(none, 'JB', 40);
  const zero = none.getData();
  assert.equal(zero.closure.applies, true);
  assert.equal(zero.closure.hours, 0);
  assert.equal(person(zero, 'JB').booked, 0);

  const bad = freshApp();
  setSetting(bad, 'Christmas closure days deducted', 'lots');
  assert.equal(bad.getData().closure.hours, 0);

  const negative = freshApp();
  setSetting(negative, 'Christmas closure days deducted', -3);
  assert.equal(negative.getData().closure.hours, 0);
});

test('7.5 hour days make the closure 15 hours, and a half day is 3.75', () => {
  const app = freshApp();
  setSetting(app, 'Hours per full day', '7.5');
  setSetting(app, 'Christmas closure days deducted', 2);
  setAllowance(app, 'JB', 18.75);
  setAllowance(app, 'JW', 100);
  let data = app.getData();
  assert.equal(data.closure.hours, 15);
  assert.equal(person(data, 'JB').remaining, 3.75);

  data = book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10', part: 'AM' });
  assert.equal(data.bookings[0].hours, 3.75);
  assert.equal(person(data, 'JB').booked, 18.75);
  assert.equal(person(data, 'JB').remaining, 0);

  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10', part: 'PM' });
  }, /only has 0 left/);
});

test('the deduction is once per holiday year, even with two closure rows', () => {
  const app = freshApp();
  setAllowance(app, 'JB', 80);
  const sh = app.SpreadsheetApp.getActive().getSheetByName('Key Dates');
  const at = sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, 4).setValues([['Christmas closure', '2026-12-21', '2027-01-01', 'Duplicate']]);
  assert.equal(app.getData().closure.hours, 16);
  assert.equal(person(app.getData(), 'JB').booked, 16);
});

test('no deduction when the closure is outside the holiday year', () => {
  const app = freshApp();
  setSetting(app, 'Holiday year start', '2027-09-01');
  setSetting(app, 'Holiday year end', '2028-08-31');
  setAllowance(app, 'JB', 40);
  const data = app.getData();
  assert.equal(data.closure.applies, false);
  assert.equal(data.closure.hours, 0);
  assert.equal(person(data, 'JB').booked, 0);
});

test('a closure that only partly overlaps the year still deducts the full 2 days', () => {
  const app = freshApp();
  setSetting(app, 'Holiday year end', '2026-12-25');
  setAllowance(app, 'JB', 40);
  assert.equal(app.getData().closure.hours, 16);
});

test('closure days stay blocked and are not a clash, including for both people', () => {
  const app = appWith({ JB: 80, JW: 80 });

  const onlyClosure = function () {
    book(app, { person: 'JB', start: '2026-12-21', end: '2027-01-01' });
  };
  assert.throws(onlyClosure, function (err) {
    assert.match(err.message, /no working days/);
    assert.doesNotMatch(err.message, /must be in|already have this booked/);
    return true;
  });

  // Friday 18 Dec is the last working day before the shutdown.
  // Monday 4 Jan 2027 is the day they are back. Both of those book.
  // The days in between (including bank holidays) are skipped.
  const data = book(app, { person: 'JB', start: '2026-12-18', end: '2027-01-04' });
  const dates = data.bookings.map(function (b) { return b.date; }).sort();
  assert.deepEqual(dates, ['2026-12-18', '2027-01-04']);
  assert.equal(person(data, 'JB').booked, 16 + 16);

  assert.equal(app.dayOfWeek_('2027-01-04'), 1);
  assert.throws(function () {
    book(app, { person: 'JW', start: '2027-01-04', end: '2027-01-04' });
  }, /someone must be in/);
});

test('cancelling a booked day does not remove the closure deduction', () => {
  const app = appWith({ JB: 40, JW: 40 });
  const booked = book(app, { person: 'JB', start: '2026-11-12', end: '2026-11-12' });
  assert.equal(person(booked, 'JB').booked, 24);
  const after = app.cancelBooking(booked.bookings[0].id);
  assert.equal(after.bookings.length, 0);
  assert.equal(person(after, 'JB').booked, 16);
  assert.equal(person(after, 'JB').remaining, 24);
});

test('a morning and an afternoon on the same day are both allowed', () => {
  const app = appWith({ JB: 40, JW: 40 });
  book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10', part: 'AM' });
  const data = book(app, { person: 'JW', start: '2026-11-10', end: '2026-11-10', part: 'PM' });
  assert.equal(data.bookings.length, 2);
  assert.equal(person(data, 'JB').booked, 20);
  assert.equal(person(data, 'JW').booked, 20);
  assert.equal(data.bookings.every(function (b) { return b.clashOverride === false; }), true);

  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-10', end: '2026-11-10', part: 'AM' });
  }, /someone must be in/);
  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10', part: 'AM' });
  }, /you already have this booked/);
});

test('the same person can book the other half of a day they already have', () => {
  const app = appWith({ JB: 40, JW: 40 });
  book(app, { person: 'JB', start: '2026-11-11', end: '2026-11-11', part: 'AM' });
  const data = book(app, { person: 'JB', start: '2026-11-11', end: '2026-11-11', part: 'PM' });
  assert.equal(data.bookings.length, 2);
  assert.equal(person(data, 'JB').booked, 24);
});

test('one clash refuses the whole range, and nothing is written', () => {
  const app = appWith({ JB: 80, JW: 80 });
  book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10' });
  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-10', end: '2026-11-12' });
  }, /2026-11-10/);
  const data = app.getData();
  assert.deepEqual(data.bookings.map(function (b) { return b.date; }), ['2026-11-10']);
});

test('school holiday weeks can be booked, weekends inside them cannot', () => {
  const app = appWith({ JB: 80, JW: 80 });
  const data = book(app, { person: 'JW', start: '2026-10-19', end: '2026-10-26' });
  const dates = data.bookings.map(function (b) { return b.date; });
  assert.deepEqual(dates, ['2026-10-19', '2026-10-20', '2026-10-21', '2026-10-22', '2026-10-23', '2026-10-26']);
});

test('bank holidays inside a range are skipped and use no hours', () => {
  const app = appWith({ JB: 80, JW: 80 });
  assert.throws(function () {
    book(app, { person: 'JB', start: '2027-03-26', end: '2027-03-26' });
  }, /no working days/);

  const data = book(app, { person: 'JB', start: '2027-03-25', end: '2027-03-30' });
  assert.deepEqual(data.bookings.map(function (b) { return b.date; }), ['2027-03-25', '2027-03-30']);
  const holidayHours = data.bookings.reduce(function (sum, b) { return sum + b.hours; }, 0);
  assert.equal(holidayHours, 16);
  assert.equal(person(data, 'JB').booked, 32);
});

test('a real date in the Sheet is read the same way as text', () => {
  const app = freshApp();
  setAllowance(app, 'JB', 40);
  const sh = app.SpreadsheetApp.getActive().getSheetByName('Key Dates');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][3] === 'Early May bank holiday') {
      sh.getRange(i + 1, 2).setValues([[new Date(Date.UTC(2027, 4, 3))]]);
      sh.getRange(i + 1, 3).setValues([[new Date(Date.UTC(2027, 4, 3))]]);
    }
  }
  assert.throws(function () {
    book(app, { person: 'JB', start: '2027-05-03', end: '2027-05-03', examOverride: true, note: 'n/a' });
  }, /no working days/);
});

test('exam season needs an agreed exception and a note', () => {
  const app = appWith({ JB: 80, JW: 80 });
  assert.throws(function () {
    book(app, { person: 'JB', start: '2027-05-10', end: '2027-05-11', note: 'please' });
  }, /exam season/);
  assert.throws(function () {
    book(app, { person: 'JB', start: '2027-05-10', end: '2027-05-11', examOverride: true, note: '   ' });
  }, /add a note/);

  const data = book(app, {
    person: 'JB',
    start: '2027-04-30',
    end: '2027-05-04',
    examOverride: true,
    note: 'Agreed with James W'
  });
  const byDate = {};
  data.bookings.forEach(function (b) { byDate[b.date] = b; });
  assert.deepEqual(Object.keys(byDate).sort(), ['2027-04-30', '2027-05-04']);
  assert.equal(byDate['2027-04-30'].examOverride, false);
  assert.equal(byDate['2027-05-04'].examOverride, true);
  assert.equal(byDate['2027-05-04'].note, 'Agreed with James W');
});

test('you cannot book more hours than the allowance left after the closure', () => {
  const app = appWith({ JB: 16, JW: 24 });
  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-11-12', end: '2026-11-12' });
  }, /needs 8 hours but James B only has 0 left/);

  const data = book(app, { person: 'JW', start: '2026-11-12', end: '2026-11-12' });
  assert.equal(person(data, 'JW').remaining, 0);
  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-13', end: '2026-11-13', part: 'AM' });
  }, /only has 0 left/);
});

test('dates outside the holiday year, backwards ranges, and weekends are refused', () => {
  const app = appWith({ JB: 80, JW: 80 });
  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-08-31', end: '2026-08-31' });
  }, /inside the holiday year/);
  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-11-12', end: '2026-11-10' });
  }, /end date is before/);
  assert.throws(function () {
    book(app, { person: 'JB', start: '2026-11-14', end: '2026-11-15' });
  }, /no working days/);
  assert.throws(function () {
    book(app, { person: 'XX', start: '2026-11-10', end: '2026-11-10' });
  }, /who is booking/);
});

test('an approved clash is allowed only with the box ticked and a note', () => {
  const app = appWith({ JB: 80, JW: 80 });
  book(app, { person: 'JB', start: '2026-11-16', end: '2026-11-16' });

  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-16', end: '2026-11-18' });
  }, /someone must be in/);
  assert.equal(app.getData().bookings.length, 1);

  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-16', end: '2026-11-18', clashOverride: true, note: '   ' });
  }, /who approved you both being off/);
  assert.equal(app.getData().bookings.length, 1);

  const data = book(app, {
    person: 'JW',
    start: '2026-11-16',
    end: '2026-11-18',
    clashOverride: true,
    note: 'Approved by Sam'
  });
  const byDate = {};
  data.bookings.forEach(function (b) {
    if (b.person === 'JW') byDate[b.date] = b;
  });
  assert.deepEqual(Object.keys(byDate).sort(), ['2026-11-16', '2026-11-17', '2026-11-18']);
  assert.equal(byDate['2026-11-16'].clashOverride, true);
  assert.equal(byDate['2026-11-16'].note, 'Approved by Sam');
  assert.equal(byDate['2026-11-17'].clashOverride, false);
  assert.equal(byDate['2026-11-18'].clashOverride, false);
  const original = data.bookings.filter(function (b) { return b.person === 'JB'; })[0];
  assert.equal(original.clashOverride, false);
});

test('the same morning is a clash, and your own booking stays blocked', () => {
  const app = appWith({ JB: 80, JW: 80 });
  book(app, { person: 'JB', start: '2026-11-19', end: '2026-11-19', part: 'AM' });
  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-19', end: '2026-11-19', part: 'AM' });
  }, /someone must be in/);
  const data = book(app, {
    person: 'JW',
    start: '2026-11-19',
    end: '2026-11-19',
    part: 'AM',
    clashOverride: true,
    note: 'Approved by Sam'
  });
  assert.equal(data.bookings.filter(function (b) { return b.person === 'JW' && b.clashOverride; }).length, 1);

  assert.throws(function () {
    book(app, {
      person: 'JB',
      start: '2026-11-19',
      end: '2026-11-19',
      part: 'AM',
      clashOverride: true,
      note: 'Approved by Sam'
    });
  }, /you already have this booked/);
});

test('a free day does not need a note just because the box is ticked', () => {
  const app = appWith({ JB: 40, JW: 40 });
  const data = book(app, { person: 'JB', start: '2026-11-20', end: '2026-11-20', clashOverride: true, note: '' });
  assert.equal(data.bookings[0].clashOverride, false);
});

test('an old Bookings tab gains the Clash override column without losing rows', () => {
  const app = loadApp({
    Settings: [
      ['Setting', 'Value', 'Notes'],
      ['Holiday year start', '2026-09-01', ''],
      ['Holiday year end', '2027-08-31', ''],
      ['Hours per full day', '8', ''],
      ['Exam season start', '05-01', ''],
      ['Exam season end', '06-30', ''],
      ['Christmas closure days deducted', '2', '']
    ],
    People: [
      ['Code', 'Name', 'Colour', 'Allowance hours'],
      ['JB', 'James B', '#2563eb', '80'],
      ['JW', 'James W', '#dc2626', '80']
    ],
    'Key Dates': [
      ['Type', 'Start', 'End', 'Name'],
      ['Christmas closure', '2026-12-21', '2027-01-01', 'Christmas closure']
    ],
    Bookings: [
      ['ID', 'Person', 'Date', 'Part', 'Hours', 'Note', 'Exam override', 'Booked at'],
      ['old1', 'JB', '2026-11-12', 'Full', '8', 'dentist', 'FALSE', '2026-11-01 09:00']
    ]
  });
  const before = app.getData();
  assert.equal(before.bookings.length, 1);
  assert.equal(before.bookings[0].clashOverride, false);
  assert.equal(before.bookings[0].note, 'dentist');
  assert.equal(person(before, 'JB').booked, 24);
  const headers = app.SpreadsheetApp.getActive().getSheetByName('Bookings').getRange(1, 1, 1, 12).getValues()[0].map(String);
  assert.ok(headers.indexOf('Clash override') !== -1);

  const after = book(app, {
    person: 'JW',
    start: '2026-11-12',
    end: '2026-11-12',
    clashOverride: true,
    note: 'Approved by Sam'
  });
  const oldRow = after.bookings.filter(function (b) { return b.id === 'old1'; })[0];
  const newRow = after.bookings.filter(function (b) { return b.person === 'JW'; })[0];
  assert.equal(oldRow.clashOverride, false);
  assert.equal(newRow.clashOverride, true);
  assert.equal(newRow.note, 'Approved by Sam');
});

test('the lock is taken for a booking and released even when it is refused', () => {
  const app = appWith({ JB: 80, JW: 80 });
  book(app, { person: 'JB', start: '2026-11-10', end: '2026-11-10' });
  assert.equal(app.__lock.waits, 1);
  assert.equal(app.__lock.releases, 1);
  assert.throws(function () {
    book(app, { person: 'JW', start: '2026-11-10', end: '2026-11-10' });
  }, /someone must be in/);
  assert.equal(app.__lock.waits, 2);
  assert.equal(app.__lock.releases, 2);
});
