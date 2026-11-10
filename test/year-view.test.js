/**
 * Year-view date maths from Code.gs.
 *
 * The grid matches the Isle of Wight poster: weekdays run down the left,
 * Monday first, and each column is a week. Empty cells are the days that
 * belong to the previous or next month.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { freshApp, setSetting } = require('./helpers');

// Dates built inside the Apps Script sandbox are not the test runner's arrays.
function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

function grid(month) {
  return month.rows.map(function (row) {
    return row.cells.map(function (cell) { return cell ? cell.day : null; });
  });
}

function findDay(months, iso) {
  for (const month of months) {
    for (let r = 0; r < month.rows.length; r++) {
      const row = month.rows[r];
      for (let c = 0; c < row.cells.length; c++) {
        const cell = row.cells[c];
        if (cell && cell.date === iso) return { month: month, row: row.label, rowIndex: r, col: c, cell: cell };
      }
    }
  }
  return null;
}

test('September 2026 to August 2027 is the twelve month holiday year', () => {
  const app = freshApp();
  const data = app.getData();
  const months = data.yearMonths;
  assert.equal(months.length, 12);
  assert.deepEqual(plain(months.map(function (m) { return m.title; })), [
    'September 2026', 'October 2026', 'November 2026', 'December 2026',
    'January 2027', 'February 2027', 'March 2027', 'April 2027',
    'May 2027', 'June 2027', 'July 2027', 'August 2027'
  ]);
  assert.deepEqual(plain(months), plain(app.buildYearMonths_(data.yearStart, data.yearEnd)));
});

test('September 2026 puts Tuesday the 1st in the first column', () => {
  const months = freshApp().buildYearMonths_('2026-09-01', '2027-08-31');
  const september = months[0];
  assert.deepEqual(plain(september.rows.map(function (row) { return row.label; })), ['M', 'T', 'W', 'T', 'F', 'S', 'S']);
  assert.deepEqual(plain(grid(september)), [
    [null, 7, 14, 21, 28],
    [1, 8, 15, 22, 29],
    [2, 9, 16, 23, 30],
    [3, 10, 17, 24, null],
    [4, 11, 18, 25, null],
    [5, 12, 19, 26, null],
    [6, 13, 20, 27, null]
  ]);
});

test('November 2026 starts on Sunday, so Monday the 2nd is the next column', () => {
  const months = freshApp().buildYearMonths_('2026-09-01', '2027-08-31');
  const november = months[2];
  assert.equal(november.columns, 6);
  assert.deepEqual(plain(grid(november)), [
    [null, 2, 9, 16, 23, 30],
    [null, 3, 10, 17, 24, null],
    [null, 4, 11, 18, 25, null],
    [null, 5, 12, 19, 26, null],
    [null, 6, 13, 20, 27, null],
    [null, 7, 14, 21, 28, null],
    [1, 8, 15, 22, 29, null]
  ]);
});

test('February 2027 is a Monday-start month with 28 days', () => {
  const months = freshApp().buildYearMonths_('2026-09-01', '2027-08-31');
  const february = months[5];
  assert.deepEqual(plain(grid(february)), [
    [1, 8, 15, 22],
    [2, 9, 16, 23],
    [3, 10, 17, 24],
    [4, 11, 18, 25],
    [5, 12, 19, 26],
    [6, 13, 20, 27],
    [7, 14, 21, 28]
  ]);
  const days = plain(grid(february)).flat().filter(Boolean);
  assert.equal(days.length, 28);
  assert.equal(days.indexOf(29), -1);
});

test('every date sits on the weekday row that matches the real calendar', () => {
  const months = freshApp().buildYearMonths_('2026-09-01', '2027-08-31');
  const rowToUtc = [1, 2, 3, 4, 5, 6, 0];
  const seen = new Set();
  months.forEach(function (month) {
    assert.equal(month.rows.length, 7);
    month.rows.forEach(function (row, r) {
      assert.equal(row.cells.length, month.columns);
      row.cells.forEach(function (cell) {
        if (!cell) return;
        assert.equal(seen.has(cell.date), false);
        seen.add(cell.date);
        const utc = new Date(cell.date + 'T00:00:00Z').getUTCDay();
        assert.equal(utc, rowToUtc[r], cell.date);
        assert.equal(cell.inYear, true);
      });
    });
  });
  assert.equal(seen.size, 365);
});

test('known days land on the rows used by the council poster', () => {
  const app = freshApp();
  const months = app.buildYearMonths_('2026-09-01', '2027-08-31');
  const oct1 = findDay(months, '2026-10-01');
  assert.equal(oct1.rowIndex, 3); // Thursday, the second T
  assert.equal(oct1.col, 0);
  assert.equal(findDay(months, '2026-12-25').row, 'F');
  assert.equal(findDay(months, '2027-01-01').row, 'F');
  assert.equal(findDay(months, '2027-01-04').row, 'M');
  assert.equal(findDay(months, '2027-08-30').row, 'M');
  assert.equal(findDay(months, '2027-08-31').row, 'T');
  assert.equal(app.dayOfWeek_('2026-11-10'), 2);
  assert.equal(app.addDays_('2026-12-31', 1), '2027-01-01');
  assert.equal(app.addDays_('2027-02-28', 1), '2027-03-01');
});

test('a short holiday year only includes the months it touches, and days outside it are marked', () => {
  const app = freshApp();
  setSetting(app, 'Holiday year start', '2026-11-10');
  setSetting(app, 'Holiday year end', '2027-01-04');
  const months = app.getData().yearMonths;
  assert.deepEqual(plain(months.map(function (m) { return m.title; })), ['November 2026', 'December 2026', 'January 2027']);
  assert.equal(findDay(months, '2026-11-09').cell.inYear, false);
  assert.equal(findDay(months, '2026-11-10').cell.inYear, true);
  assert.equal(findDay(months, '2027-01-04').cell.inYear, true);
  assert.equal(findDay(months, '2027-01-05').cell.inYear, false);
});

test('February 2028 keeps the leap day', () => {
  const months = freshApp().buildYearMonths_('2028-02-01', '2028-02-29');
  assert.equal(months.length, 1);
  const days = plain(grid(months[0])).flat().filter(Boolean);
  assert.equal(days.length, 29);
  assert.ok(days.indexOf(29) !== -1);
});

test('a backwards or blank year does not invent months', () => {
  const app = freshApp();
  assert.deepEqual(plain(app.buildYearMonths_('2027-03-01', '2027-01-01')), []);
  assert.deepEqual(plain(app.buildYearMonths_('soon', '2027-01-01')), []);
});
