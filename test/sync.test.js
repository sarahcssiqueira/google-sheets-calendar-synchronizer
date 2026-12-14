const test = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");

const source = readFileSync(require.resolve("../main.js"), "utf8");
const calendarId = "YOUR CALENDAR ID";
const start = new Date("2023-06-01T12:00:00Z");
const end = new Date("2023-06-01T13:00:00Z");

// Each fixture represents columns A–F in sheet order.
function setup(rows = [], calendarRows = []) {
  const calls = [];
  const menu = new Map();
  const ui = {
    createMenu() {
      return {
        addItem(label, callback) {
          menu.set(label, callback);
          return this;
        },
        addSeparator() { return this; },
        addSubMenu() { return this; },
        addToUi() {},
      };
    },
  };
  const sheet = {
    getRange(...range) {
      return {
        getValues() {
          calls.push(["read", ...range]);
          return rows.map(row => [...row, ""]); // Current range includes G.
        },
        setValues(values) {
          calls.push(["write", ...range, structuredClone(values)]);
        },
      };
    },
  };
  const calendar = {
    getEvents(from, to) {
      calls.push(["list", from.toISOString(), to.toISOString()]);
      return calendarRows.map(([id, title, begin, finish, description, color]) => ({
        getId: () => id,
        getTitle: () => title,
        getStartTime: () => begin,
        getEndTime: () => finish,
        getDescription: () => description,
        getColor: () => color,
      }));
    },
  };
  const Events = {
    insert(event, id) {
      calls.push(["insert", structuredClone(event), id]);
    },
    update(event, id, eventId) {
      calls.push(["update", structuredClone(event), id, eventId]);
    },
  };
  const context = vm.createContext({
    Date, // Share the constructor for instanceof checks on sheet dates.
    SpreadsheetApp: { getActiveSheet: () => sheet, getUi: () => ui },
    CalendarApp: {
      getCalendarById(id) {
        calls.push(["calendar", id]);
        return calendar;
      },
    },
    Calendar: { Events },
    console: {
      log() {},
      error(...args) { calls.push(["error", ...args]); },
    },
  });
  vm.runInContext(source, context, { filename: "main.js" });
  context.onOpen();
  return {
    calls,
    Events,
    run(label) {
      const callback = menu.get(label);
      assert.equal(typeof context[callback], "function", label);
      context[callback]();
    },
  };
}

const importLabel = "Import Data from Sheet to Calendar";
const exportLabel = "Export Calendar Events to Sheet";
const row = ["abc", "Review", start, end, "Agenda", "5"];
const payload = {
  id: "abc",
  summary: "Review",
  description: "Agenda",
  start: { dateTime: start.toISOString(), timeZone: "America/Sao_Paulo" },
  end: { dateTime: end.toISOString(), timeZone: "America/Sao_Paulo" },
  colorId: "5",
};

test("import skips non-date cells, updates existing IDs and inserts blank IDs", () => {
  const { run, calls } = setup([
    ["", "Invalid start", "", end, "", ""],
    row,
    ["", "Invalid end", start, "", "", ""],
    ["", "Lunch", start, end, "", "2"],
  ]);
  run(importLabel);
  assert.deepEqual(calls, [
    ["read", "A2:G1000"],
    ["update", payload, calendarId, "abc"],
    ["insert", { ...payload, id: "", summary: "Lunch", description: "", colorId: "2" }, calendarId],
  ]);
});

test("import retries a missing event as an insert with its original ID", () => {
  const { run, calls, Events } = setup([row]);
  Events.update = () => { throw new Error("Not Found"); };
  run(importLabel);
  assert.deepEqual(calls, [["read", "A2:G1000"], ["insert", payload, calendarId]]);
});

const lookup = [
  ["calendar", calendarId],
  ["list", "2023-01-01T00:00:00.000Z", "2023-12-31T00:00:00.000Z"],
];

test("export strips ID suffixes and writes six columns starting at A2", () => {
  const second = ["def", "Lunch", end, new Date("2023-06-01T14:00:00Z"), "", "2"];
  const { run, calls } = setup([], [["abc@google.com", ...row.slice(1)], second]);
  run(exportLabel);
  assert.deepEqual(calls, [...lookup, ["write", 2, 1, 2, 6, [row, second]]]);
});

test("export leaves the sheet untouched when the calendar is empty", () => {
  const { run, calls } = setup();
  run(exportLabel);
  assert.deepEqual(calls, lookup);
});
