const test = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");

const source = readFileSync(require.resolve("../main.js"), "utf8");
const calendarId = "test@example.com";
const start = new Date("2023-06-01T12:00:00Z");
const end = new Date("2023-06-01T13:00:00Z");

// Each fixture represents columns A–F in sheet order.
function setup(rows = [], calendarRows = [], options = {}) {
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
    getName: () => options.tab ?? "Events",
    getLastRow: () => options.lastRow ?? rows.length + 1,
    getRange(...range) {
      return {
        getValues() {
          calls.push(["read", ...range]);
          return rows.slice(0, range[2]);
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
    Utilities: {
      // Fixtures use UTC or São Paulo during 2023 (UTC−03).
      parseDate(value, zone) {
        return new Date(value + (zone === "UTC" ? "T00:00:00Z" : "T00:00:00-03:00"));
      },
      formatDate(date, zone) {
        return date.toLocaleDateString("sv-SE", { timeZone: zone });
      },
    },
    SpreadsheetApp: { getActiveSheet: () => sheet, getUi: () => ui },
    CalendarApp: {
      getCalendarById(id) {
        calls.push(["calendar", id]);
        return options.missingCalendar ? null : calendar;
      },
    },
    Calendar: { Events },
    console: {
      log() {},
      error(...args) { calls.push(["error", ...args]); },
    },
  });
  vm.runInContext(source, context, { filename: "main.js" });
  Object.assign(vm.runInContext("SYNC_CONFIG", context), {
    calendarId, sheetName: "Events", timeZone: "America/Sao_Paulo",
    startDate: "2023-01-01", endDate: "2024-01-01",
    ...options.config,
  });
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
    ["calendar", calendarId], ["read", 2, 1, 4, 6],
    ["update", payload, calendarId, "abc"],
    ["insert", { ...payload, id: "", summary: "Lunch", description: "", colorId: "2" }, calendarId],
  ]);
});

test("import retries a missing event as an insert with its original ID", () => {
  const { run, calls, Events } = setup([row]);
  Events.update = () => { throw new Error("Not Found"); };
  run(importLabel);
  assert.deepEqual(calls, [["calendar", calendarId], ["read", 2, 1, 1, 6], ["insert", payload, calendarId]]);
});

const lookup = [
  ["calendar", calendarId],
  ["list", "2023-01-01T03:00:00.000Z", "2024-01-01T03:00:00.000Z"],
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

for (const [name, options] of Object.entries({
  "wrong tab": { tab: "Other" },
  "missing calendar": { missingCalendar: true },
  "placeholder ID": { config: { calendarId: "YOUR CALENDAR ID" } },
  "blank sheet": { config: { sheetName: " " } },
  "unknown zone": { config: { timeZone: "Invalid/Zone" } },
  "impossible date": { config: { startDate: "2023-02-29" } },
  "empty interval": { config: { endDate: "2023-01-01" } },
  "reversed interval": { config: { endDate: "2022-12-31" } },
  "column G": { config: { columns: { id: 0, title: 1, start: 2, end: 3, description: 4, color: 6 } } },
})) {
  test(name + " prevents both sync actions from writing", () => {
    const { run, calls } = setup([row], [row], options);
    for (const label of [importLabel, exportLabel]) assert.throws(() => run(label));
    assert.ok(calls.every(([action]) => action === "calendar"));
  });
}

test("empty and header-only sheets need no import range", () => {
  for (const lastRow of [0, 1]) {
    const { run, calls } = setup([], [], { lastRow });
    run(importLabel);
    assert.deepEqual(calls, [["calendar", calendarId]]);
  }
});

test("import reaches row 1001 without reading G", () => {
  const rows = Array(999).fill(["", "", "", "", "", ""]);
  const { run, calls } = setup([...rows, row]);
  run(importLabel);
  assert.deepEqual(calls, [
    ["calendar", calendarId], ["read", 2, 1, 1000, 6],
    ["update", payload, calendarId, "abc"],
  ]);
});

test("both actions honor reordered columns and a custom zone across leap day", () => {
  const config = {
    columns: { id: 1, title: 0, start: 2, end: 3, description: 4, color: 5 },
    timeZone: "UTC", startDate: "2024-02-29", endDate: "2024-03-01",
  };
  const reordered = ["Review", "abc", ...row.slice(2)];
  const { run, calls } = setup([reordered], [row], { config });
  run(importLabel);
  run(exportLabel);
  assert.deepEqual(calls[2][1], {
    ...payload,
    start: { ...payload.start, timeZone: "UTC" },
    end: { ...payload.end, timeZone: "UTC" },
  });
  assert.deepEqual(calls.slice(-2), [
    ["list", "2024-02-29T00:00:00.000Z", "2024-03-01T00:00:00.000Z"],
    ["write", 2, 1, 1, 6, [reordered]],
  ]);
});
