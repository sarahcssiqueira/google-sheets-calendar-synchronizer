const test = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");
const script = process.env.npm_lifecycle_event === "test:build" ? "../dist/main.js" : "../main.js";
const source = readFileSync(require.resolve(script), "utf8");

function setup(SpreadsheetApp = {}) {
  const context = vm.createContext({ SpreadsheetApp, console: { error() {} } });
  vm.runInContext(source, context);
  return context;
}

test("templates follow the configured column order and never reuse existing tabs", () => {
  const original = { getName: () => "EVENTS", formula: "=1+1" };
  const sheets = [original];
  const messages = [];
  const book = {
    getSheets: () => sheets,
    toast: message => messages.push(message),
    insertSheet(name) {
      const sheet = {
        getName: () => name,
        getMaxRows: () => 100,
        setFrozenRows() {},
        setColumnWidth() {},
        formats: {},
        getRange(row, column) {
          return {
            setValues([headers]) { sheet.headers = [...headers]; return this; },
            setFontWeight() {},
            setNote(note) { sheet.note = [column, note]; },
            setNumberFormat(format) { sheet.formats[column] = format; },
            setDataValidation(colors) { sheet.validation = [column, ...colors]; },
          };
        },
      };
      sheets.push(sheet);
      return sheet;
    },
  };
  const context = setup({
    getActiveSpreadsheet: () => book,
    newDataValidation() {
      return {
        requireValueInList(colors) { this.colors = colors; return this; },
        setAllowInvalid(value) { assert.equal(value, false); return this; },
        build() { return this.colors; },
      };
    },
  });
  context.createSyncTemplate();
  vm.runInContext("Object.assign(SYNC_CONFIG.columns, { id: 5, color: 0 })", context);
  context.createSyncTemplate();
  assert.deepEqual(sheets.map(s => s.getName()), ["EVENTS", "Events 2", "Events 3"]);
  assert.equal(original.formula, "=1+1");
  assert.deepEqual(sheets[1].headers, ["Event ID", "Title", "Start", "End", "Description", "Color"]);
  assert.deepEqual(sheets[2].headers, ["Color", "Title", "Start", "End", "Description", "Event ID"]);
  assert.equal(sheets[2].note[0], 6);
  assert.match(sheets[2].note[1], /duplicate/);
  assert.deepEqual(sheets[2].formats, { 3: "yyyy-mm-dd hh:mm", 4: "yyyy-mm-dd hh:mm", 6: "@" });
  assert.deepEqual(sheets[2].validation, [1, ...Array.from({ length: 11 }, (_, i) => String(i + 1))]);
  assert.match(messages[1], /Sync settings/);
});

test("selection clips whole columns, deduplicates overlaps and excludes hidden rows and the header", () => {
  const context = setup();
  const ranges = [[1, 4], [3, 10000]];
  const sheet = {
    getLastRow: () => 6,
    getActiveRangeList: () => ({
      getRanges: () => ranges.map(([a, b]) => ({ getRow: () => a, getLastRow: () => b })),
    }),
    isRowHiddenByUser: row => row === 3,
    isRowHiddenByFilter: row => row === 5,
  };
  assert.deepEqual([...context.selectedRows_(sheet)], [2, 4, 6]);
  ranges.splice(0, 2, [1, 1]);
  assert.equal(context.selectedRows_(sheet).size, 0);
  sheet.getActiveRangeList = () => null;
  assert.equal(context.selectedRows_(sheet).size, 0);
});
