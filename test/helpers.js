/**
 * Loads the real Code.gs with small stand-ins for the Google services.
 * Apps Script cannot run on this computer, so the tests talk to a fake Sheet.
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const CODE_PATH = path.join(__dirname, '..', 'Code.gs');

function formatDate(date, timeZone, format) {
  const parts = new Intl.DateTimeFormat('en-GB', {
    timeZone: timeZone,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    hourCycle: 'h23'
  }).formatToParts(date);
  const get = function (type) {
    const part = parts.find(function (p) { return p.type === type; });
    return part ? part.value : '';
  };
  if (format === 'yyyy-MM-dd') return get('year') + '-' + get('month') + '-' + get('day');
  if (format === 'MM-dd') return get('month') + '-' + get('day');
  if (format === 'yyyy-MM-dd HH:mm') {
    return get('year') + '-' + get('month') + '-' + get('day') + ' ' + get('hour') + ':' + get('minute');
  }
  throw new Error('Unexpected date format ' + format);
}

function createSheet(book, name, deletes) {
  return {
    getName: function () { return name; },
    getLastRow: function () {
      const values = book[name];
      for (let i = values.length - 1; i >= 0; i--) {
        if ((values[i] || []).some(function (cell) { return String(cell).trim() !== ''; })) return i + 1;
      }
      return 0;
    },
    getLastColumn: function () {
      let max = 0;
      book[name].forEach(function (row) {
        if (row && row.length > max) max = row.length;
      });
      return max;
    },
    getDataRange: function () {
      const rows = Math.max(this.getLastRow(), 1);
      const cols = Math.max(this.getLastColumn(), 1);
      return this.getRange(1, 1, rows, cols);
    },
    getRange: function (row, col, numRows, numCols) {
      // Two arguments means one cell. Apps Script works the same way.
      if (numRows === undefined) numRows = 1;
      if (numCols === undefined) numCols = 1;
      const sheetName = name;
      return {
        getValues: function () {
          const out = [];
          for (let r = 0; r < numRows; r++) {
            const src = book[sheetName][row - 1 + r] || [];
            const line = [];
            for (let c = 0; c < numCols; c++) {
              const value = src[col - 1 + c];
              line.push(value === undefined ? '' : value);
            }
            out.push(line);
          }
          return out;
        },
        setValues: function (rows) {
          const data = book[sheetName];
          for (let r = 0; r < rows.length; r++) {
            const at = row - 1 + r;
            while (data.length <= at) data.push([]);
            for (let c = 0; c < rows[r].length; c++) data[at][col - 1 + c] = rows[r][c];
          }
          return this;
        },
        setNumberFormat: function () { return this; },
        setFontWeight: function () { return this; },
        setBackground: function () { return this; }
      };
    },
    deleteRow: function (rowNumber) {
      if (deletes) deletes.push(rowNumber);
      book[name].splice(rowNumber - 1, 1);
    },
    setFrozenRows: function () {},
    autoResizeColumns: function () {}
  };
}

function createSpreadsheet(initial) {
  const book = {};
  const deletes = [];
  Object.keys(initial || {}).forEach(function (name) {
    book[name] = (initial[name] || []).map(function (row) { return row.slice(); });
  });
  function sheet(name) { return createSheet(book, name, deletes); }
  return {
    __deletes: deletes,
    getSheetByName: function (name) {
      return Object.prototype.hasOwnProperty.call(book, name) ? sheet(name) : null;
    },
    insertSheet: function (name) {
      book[name] = [];
      return sheet(name);
    },
    getSheets: function () {
      return Object.keys(book).map(function (name) { return sheet(name); });
    },
    deleteSheet: function (sheet) {
      delete book[sheet.getName()];
    }
  };
}

/**
 * @param {object} sheets tab name -> rows (including the header row)
 * @returns the Apps Script globals, plus __lock { waits, releases }
 */
function loadApp(sheets) {
  const lock = { waits: 0, releases: 0 };
  let uuid = 0;
  const spreadsheet = createSpreadsheet(sheets);
  const context = {
    SpreadsheetApp: {
      getActive: function () { return spreadsheet; },
      flush: function () {}
    },
    Utilities: {
      formatDate: formatDate,
      getUuid: function () {
        uuid += 1;
        return ('00000000' + uuid.toString(16)).slice(-8) + '-test-uuid';
      }
    },
    Session: {
      getScriptTimeZone: function () { return 'Europe/London'; }
    },
    LockService: {
      getScriptLock: function () {
        return {
          waitLock: function () { lock.waits += 1; },
          releaseLock: function () { lock.releases += 1; }
        };
      }
    },
    console: console
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(CODE_PATH, 'utf8'), context, { filename: 'Code.gs' });
  context.__lock = lock;
  context.__deletes = spreadsheet.__deletes;
  return context;
}

/** A brand new Sheet, after setupSheet has created the 2026/27 tabs. */
function freshApp() {
  const app = loadApp({});
  app.setupSheet();
  return app;
}

function setSetting(app, name, value) {
  const sh = app.SpreadsheetApp.getActive().getSheetByName('Settings');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === name) {
      sh.getRange(i + 1, 2).setValues([[String(value)]]);
      return;
    }
  }
  throw new Error('Setting not found: ' + name);
}

function setAllowance(app, code, hours) {
  const sh = app.SpreadsheetApp.getActive().getSheetByName('People');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === code) {
      sh.getRange(i + 1, 4).setValues([[String(hours)]]);
      return;
    }
  }
  throw new Error('Person not found: ' + code);
}

function person(data, code) {
  const found = data.people.find(function (p) { return p.code === code; });
  if (!found) throw new Error('Missing person ' + code);
  return found;
}

module.exports = {
  loadApp: loadApp,
  freshApp: freshApp,
  setSetting: setSetting,
  setAllowance: setAllowance,
  person: person
};
