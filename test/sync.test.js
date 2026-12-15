const test = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");

// Reuse every fixture for the release artifact while keeping node --test offline.
const script = process.env.npm_lifecycle_event === "test:build" ? "../dist/main.js" : "../main.js";
const source = readFileSync(require.resolve(script), "utf8");

if (process.env.npm_lifecycle_event === "test:build") {
  test("the copyable script matches the TypeScript build", () => {
    const tracked = readFileSync(require.resolve("../main.js"), "utf8");
    assert.ok(source === tracked.replaceAll("\r\n", "\n"), "Run npm run refresh to update main.js");
  });
}

test("Apps Script can discover entry points and access editable settings without a module loader", () => {
  const context = vm.createContext({});
  vm.runInContext(source, context, { filename: script });
  for (const name of [
    "onOpen", "createorUpdateEvents", "importFromSheetMenu",
    "exportCalendarEventsToSheet", "showDocumentation", "closeDialog",
  ]) {
    assert.equal(typeof context[name], "function", name);
    assert.equal(context[name].length, 0, name);
  }
  const config = vm.runInContext("SYNC_CONFIG", context);
  config.sheetName = "Test";
  assert.equal(vm.runInContext("SYNC_CONFIG.sheetName", context), "Test");
});

const calendarId = "test@example.com";
const start = new Date("2023-06-01T12:00:00Z");
const end = new Date("2023-06-01T13:00:00Z");

// Each fixture represents columns A–F in sheet order.
function setup(rows = [], calendarRows = [], options = {}) {
  const calls = [];
  const lifecycle = [];
  let nextId = 1;
  const lock = {
    tryLock() {
      lifecycle.push("lock");
      return !options.busy;
    },
    releaseLock() { lifecycle.push("release"); },
  };
  const menu = new Map();
  const alerts = [];
  const alertLifecycle = [];
  const ui = {
    alert(message) {
      alerts.push(message);
      alertLifecycle.push(lifecycle.at(-1));
    },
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
  let capacity = options.capacity ?? 1000;
  const sheet = {
    getSheetId: () => 7,
    getMaxRows: () => capacity,
    insertRowsAfter(after, amount) {
      assert.equal(after, capacity);
      capacity += amount;
      calls.push(["grow", after, amount]);
    },
    getName: () => options.tab ?? "Events",
    getLastRow: () => options.lastRow ?? rows.length + 1,
    getRange(...range) {
      return {
        getValues() {
          lifecycle.push("read");
          calls.push(["read", ...range]);
          return rows.slice(0, range[2]).map(row => row.slice(range[1] - 1, range[1] - 1 + range[3]));
        },
        setValue(value) {
          lifecycle.push("save");
          calls.push(["save", ...range, value]);
          if (options.saveError) throw new Error("protected");
          rows[range[0] - 2][range[1] - 1] = value;
        },
        setValues(values) {
          if (options.writeError) throw new Error("Cannot append");
          const [first, column, height, width] = range;
          assert.equal(first, rows.length + 2, "existing rows must never be rewritten");
          assert.equal(column, 1);
          assert.equal(width, 6);
          assert.equal(height, values.length);
          assert.ok(first + height - 1 <= capacity);
          calls.push(["write", ...range, structuredClone(values)]);
          for (const cells of structuredClone(values)) {
            rows.push(cells.map(value => {
              if (typeof value !== "string") return value;
              assert.ok(!value.startsWith("="), "Sheets would execute this formula");
              return value.startsWith("'") ? value.slice(1) : value;
            }));
          }
        },
      };
    },
  };
  const calendar = {};
  const Events = {
    get(id, eventId) {
      assert.equal(id, calendarId);
      return { id: eventId, start: newEvent.start, end: newEvent.end };
    },
    list(id, query) {
      assert.equal(id, calendarId);
      calls.push(["list", query.timeMin, query.timeMax]);
      return { items: calendarRows.map(([id, summary, begin, finish, description, colorId]) => ({
        id, summary, description, colorId, iCalUID: "different@google.com",
        start: { dateTime: begin.toISOString() },
        end: { dateTime: finish.toISOString() },
      })) };
    },
    insert(event, id) {
      lifecycle.push("insert");
      calls.push(["insert", structuredClone(event), id]);
      if (options.insertError) throw new Error(options.insertError);
      return "response" in options ? options.response : { id: "created" + nextId++ };
    },
    patch(event, id, eventId) {
      calls.push(["patch", structuredClone(event), id, eventId]);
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
    PropertiesService: { getDocumentProperties: () => ({getProperty: () => null}) },
    LockService: { getDocumentLock: () => lock },
    SpreadsheetApp: {
      getActiveSheet: () => sheet,
      getUi: () => ui,
      flush() {
        lifecycle.push("flush");
        if (options.finalFlushError || (options.flushError && lifecycle.at(-2) === "save")) throw new Error("flush error");
      },
    },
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
  vm.runInContext(source, context, { filename: script });
  Object.assign(vm.runInContext("SYNC_CONFIG", context), {
    calendarId, sheetName: "Events", timeZone: "America/Sao_Paulo",
    startDate: "2023-01-01", endDate: "2024-01-01",
    ...options.config,
  });
  context.onOpen();
  return {
    calls,
    lifecycle,
    alerts,
    alertLifecycle,
    context, sheet,
    runLegacyImport: () => context.importFromSheetMenu(),
    Events,
    run(label) {
      const callback = menu.get(label);
      assert.equal(typeof context[callback], "function", label);
      const before = alerts.length;
      context[callback]();
      assert.equal(alerts.length, before + 1, "show exactly one summary");
      return alerts.at(-1);
    },
  };
}

const importLabel = "Import Data from Sheet to Calendar";
const exportLabel = "Export Calendar Events to Sheet";
const row = ["abc", "Review", start, end, "Agenda", "5"];
const newEvent = {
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
    ["error", "Row 2: start must be a valid date"],
    ["patch", newEvent, calendarId, "abc"],
    ["error", "Row 4: end must be a valid date"],
    ["insert", { ...newEvent, summary: "Lunch", description: "", colorId: "2" }, calendarId],
    ["save", 5, 1, "created1"],
  ]);
});

test("import reports each invalid field, ignores blank rows and continues", () => {
  const { run, calls } = setup([
    ["", "  ", "", "", "", ""],
    ["", " ", new Date(NaN), new Date(NaN), "", "blue"],
    ["", "Reversed", end, start, "", 0],
    ["", "Equal", start, start, "", 12],
    ["", "Fraction", start, end, "", 1.5],
    ["", "No color", start, end, "", ""],
    ["", "Numeric color", start, end, "", 11],
    row,
  ]);
  run(importLabel);
  const { colorId, ...withoutColor } = newEvent;
  assert.deepEqual(calls.slice(2), [
    ["error", "Row 3: title is required"],
    ["error", "Row 3: start must be a valid date"],
    ["error", "Row 3: end must be a valid date"],
    ["error", "Row 3: color must be an ID from 1 to 11"],
    ["error", "Row 4: end must be after start"],
    ["error", "Row 4: color must be an ID from 1 to 11"],
    ["error", "Row 5: end must be after start"],
    ["error", "Row 5: color must be an ID from 1 to 11"],
    ["error", "Row 6: color must be an ID from 1 to 11"],
    ["insert", { ...withoutColor, summary: "No color", description: "" }, calendarId],
    ["save", 7, 1, "created1"],
    ["insert", { ...newEvent, summary: "Numeric color", description: "", colorId: "11" }, calendarId],
    ["save", 8, 1, "created2"],
    ["patch", newEvent, calendarId, "abc"],
  ]);
});

test("all duplicate IDs are skipped even when another field is invalid", () => {
  const config = { columns: { id: 1, title: 0, start: 2, end: 3, description: 4, color: 5 } };
  const { run, calls } = setup([
    ["First", "dup", start, end, "", ""],
    ["", "dup", start, end, "", ""],
    ["Third", "dup", start, end, "", ""],
    ["Padded", " abc2 ", start, end, "", ""],
    ["Review", "abc", ...row.slice(2)],
  ], [], { config });
  run(importLabel);
  assert.deepEqual(calls.slice(2), [
    ["error", "Row 2: duplicate id"],
    ["error", "Row 3: duplicate id"],
    ["error", "Row 3: title is required"],
    ["error", "Row 4: duplicate id"],
    ["error", "Row 5: id contains surrounding whitespace"],
    ["patch", newEvent, calendarId, "abc"],
  ]);
});

for (const [failure, reason] of [
  [new Error("Not Found"), "event not found"],
  [Object.assign(new Error("Unavailable"), { details: { code: 404 } }), "event not found"],
  [Object.assign(new Error("Unavailable"), { code: 403 }), "access denied"],
  [new Error("Insufficient permissions"), "access denied"],
  [new Error("Temporary outage"), "update failed"],
]) {
  test("import preserves IDs and continues after " + failure.message, () => {
    const rows = [[...row], ["def", ...row.slice(1)]];
    const { run, calls, Events } = setup(rows);
    const patch = Events.patch;
    Events.patch = (event, id, eventId) => {
      patch(event, id, eventId);
      if (eventId === "abc") throw failure;
    };
    run(importLabel);
    assert.deepEqual(rows.map(values => values[0]), ["abc", "def"]);
    assert.deepEqual(calls, [
      ["calendar", calendarId], ["read", 2, 1, 2, 6],
      ["patch", newEvent, calendarId, "abc"],
      ["error", "Row 2 (ID abc): " + reason + " — " + failure.message],
      ["patch", newEvent, calendarId, "def"],
    ]);
  });
}

const lookup = [
  ["calendar", calendarId],
  ["list", "2023-01-01T03:00:00.000Z", "2024-01-01T03:00:00.000Z"],
];

test("export preserves API IDs and writes six columns starting at A2", () => {
  const second = ["def", "Lunch", end, new Date("2023-06-01T14:00:00Z"), "", "2"];
  const { run, calls } = setup([], [row, second]);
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
    for (const label of [importLabel, exportLabel]) assert.match(run(label), /— Stopped/);
    assert.ok(calls.every(([action]) => action === "calendar" || action === "error"));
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
    ["patch", newEvent, calendarId, "abc"],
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
    ...newEvent,
    start: { ...newEvent.start, timeZone: "UTC" },
    end: { ...newEvent.end, timeZone: "UTC" },
  });
  assert.deepEqual(calls.slice(-2), [
    ["list", "2024-02-29T00:00:00.000Z", "2024-03-01T00:00:00.000Z"],
    ["read", 2, 1, 1, 6],
  ]);
});

test("repeated imports save only the new ID before updating that event", () => {
  const rows = [["", ...row.slice(1), "keep G"]];
  const { run, calls, lifecycle } = setup(rows);
  run(importLabel);
  assert.deepEqual(rows, [["created1", ...row.slice(1), "keep G"]]);
  assert.deepEqual(lifecycle, ["lock", "read", "insert", "save", "flush", "flush", "release"]);
  run(importLabel);
  assert.deepEqual(calls.filter(([key]) => ["insert", "save", "patch"].includes(key)), [
    ["insert", newEvent, calendarId],
    ["save", 2, 1, "created1"],
    ["patch", newEvent, calendarId, "created1"],
  ]);
});

test("the ID is written to its configured column when fields are reordered", () => {
  const rows = [["Review", "", ...row.slice(2)]];
  const config = { columns: { id: 1, title: 0, start: 2, end: 3, description: 4, color: 5 } };
  const { run } = setup(rows, [], { config });
  run(importLabel);
  assert.deepEqual(rows, [["Review", "created1", ...row.slice(2)]]);
});

test("a competing import cannot read the sheet or write events", () => {
  const { run, calls, lifecycle } = setup([row], [], { busy: true });
  assert.match(run(importLabel), /cannot lock/i);
  assert.deepEqual(calls.map(([op]) => op), ["error"]);
  assert.deepEqual(lifecycle, ["lock"]);
});

test("an exception during import still flushes before releasing the lock", () => {
  const { run, lifecycle } = setup([row], [], { tab: "Other" });
  assert.match(run(importLabel), /configured sheet/);
  assert.deepEqual(lifecycle, ["lock", "flush", "release"]);
});

test("the final flush cannot prevent lock release", () => {
  const { run, lifecycle } = setup([], [], { finalFlushError: true });
  assert.match(run(importLabel), /flush error/);
  assert.deepEqual(lifecycle, ["lock", "flush", "release"]);
});

for (const [label, options, diagnostic] of [
  ["insert error", { insertError: "Not Found" }, /insert failed.*Not Found/],
  ["empty response", { response: null }, /no valid ID/],
  ["blank ID", { response: { id: " " } }, /no valid ID/],
  ["write-back error", { saveError: true }, /created1.*write-back failed.*protected/],
  ["flush error", { flushError: true }, /created1.*write-back failed.*flush error/],
]) {
  test(label + " reports the affected row without retrying creation", () => {
    const rows = [["", ...row.slice(1)]];
    const { run, lifecycle, calls } = setup(rows, [], options);
    run(importLabel);
    assert.equal(lifecycle.filter(action => action === "insert").length, 1);
    assert.equal(lifecycle.at(-1), "release");
    const errors = calls.filter(([key]) => key === "error");
    assert.equal(errors.length, 1);
    assert.match(errors[0][1], /Row 2/);
    assert.match(errors[0][1], diagnostic);
    if (!options.flushError) assert.deepEqual(rows, [["", ...row.slice(1)]]);
  });
}

test("an exported timed event updates the exact same API ID", () => {
  const out = setup([], [["api123", ...row.slice(1)]]);
  out.run(exportLabel);
  const rows = out.calls.at(-1).at(-1);
  const input = setup(rows);
  input.run(importLabel);
  assert.deepEqual(input.calls.filter(([op]) => ["insert", "patch"].includes(op)), [
    ["patch", newEvent, calendarId, "api123"],
  ]);
});

test("export follows empty pages and ignores recurring entries sharing an iCalUID", () => {
  const { run, Events, calls } = setup([], [row]);
  const [event] = Events.list(calendarId, {}).items;
  const tokens = [];
  Events.list = (id, query) => {
    tokens.push(query.pageToken);
    if (!query.pageToken) return { nextPageToken: "second" };
    if (query.pageToken === "second") return {
      items: [
        { ...event, id: "series", recurrence: ["RRULE:FREQ=DAILY"] },
        { ...event, id: "one", recurringEventId: "series" },
        { ...event, id: "two", recurringEventId: "series" },
      ],
      nextPageToken: "last",
    };
    return { items: [event] };
  };
  run(exportLabel);
  assert.deepEqual(tokens, [undefined, "second", "last"]);
  assert.deepEqual(calls.filter(([op]) => op === "write"), [["write", 2, 1, 1, 6, [row]]]);
});

test("a failed page leaves the previous export intact", () => {
  const { run, Events, calls } = setup([], [row]);
  const page = Events.list(calendarId, {});
  Events.list = (_, query) => {
    if (query.pageToken) throw new Error("Page unavailable");
    return { ...page, nextPageToken: "next" };
  };
  assert.match(run(exportLabel), /Page unavailable/);
  assert.equal(calls.some(([op]) => op === "write"), false);
});

test("unresolved, cancelled and recurring targets never authorize writes", () => {
  const ids = ["legacy", "unknown", "series", "instance", "gone"];
  const rows = ids.map(id => [id, ...row.slice(1)]);
  const { run, calls, Events } = setup(rows);
  Events.get = (_, id) => {
    if (id === "legacy") throw new Error("Not Found");
    return {
      unknown: { id: "different" },
      series: { id, recurrence: ["RRULE:FREQ=DAILY"] },
      instance: { id, recurringEventId: "series" },
      gone: { id, status: "cancelled" },
    }[id];
  };
  run(importLabel);
  assert.deepEqual(rows.map(r => r[0]), ids);
  assert.equal(calls.some(([op]) => ["insert", "patch", "write"].includes(op)), false);
  assert.equal(calls.filter(([op]) => op === "error").length, ids.length);
});

test("export appends below drafts, legacy IDs, formulas and notes and ignores reordered matches", () => {
  const rows = [
    ["legacy", ...row.slice(1), "do not delete"],
    ["", "Draft", start, end, "=A2", "2", "in progress"],
    ["", "", "", "", "", "", "=COUNTA(A2:A3)"],
  ];
  const previous = structuredClone(rows);
  const second = ["def", "Next", start, end, "", ""];
  const events = [row, second];
  const { run, calls, lifecycle } = setup(rows, events, { capacity: 4 });
  run(exportLabel);
  events.reverse();
  run(exportLabel);
  assert.deepEqual(rows, [...previous, row, second]);
  assert.deepEqual(calls.filter(([op]) => ["write", "grow", "error"].includes(op)), [
    ["grow", 4, 2], ["write", 5, 1, 2, 6, [row, second]],
  ]);
  assert.deepEqual(lifecycle, ["lock", "read", "flush", "release", "lock", "read", "flush", "release"]);
});

test("export reports duplicate IDs and differing fields without touching matched rows", () => {
  const duplicate = ["dup", ...row.slice(1)];
  const rows = [
    ["abc", "Edited", start, new Date(end.getTime() + 1000), "Agenda", 5],
    duplicate, duplicate,
  ];
  const previous = structuredClone(rows);
  const fresh = ["fresh", ...row.slice(1)];
  const { run, calls } = setup(rows, [row, duplicate, fresh]);
  run(exportLabel);
  assert.deepEqual(rows, [...previous, fresh]);
  const errors = calls.filter(([op]) => op === "error");
  assert.equal(errors.length, 2);
  assert.match(errors[0][1], /Row 2 .*abc.*title, end with Calendar/);
  assert.match(errors[1][1], /Rows 3, 4: duplicate ID dup/);
});

test("export skips ambiguous Calendar results and preserves a nonempty sheet on empty results", () => {
  const rows = [["", "Draft", "", "", "", ""]];
  const events = [row, row];
  const { run, calls } = setup(rows, events);
  run(exportLabel);
  assert.ok(calls.some(([op, message]) => op === "error" && /Duplicate Calendar result/.test(message)));
  calls.length = 0;
  events.length = 0;
  run(exportLabel);
  assert.deepEqual(calls, lookup);
  assert.deepEqual(rows, [["", "Draft", "", "", "", ""]]);
});

test("export escapes leading equals and quotes exactly once, then matches literal text", () => {
  const rows = [];
  const events = [
    ["abc", "=1+1", start, end, "=SUM(1,2)", "2"],
    ["def", "'=quoted", start, end, "normal", ""],
  ];
  const { run, calls } = setup(rows, events);
  run(exportLabel);
  run(exportLabel);
  assert.deepEqual(rows, events);
  const writes = calls.filter(([op]) => op === "write");
  assert.equal(writes.length, 1);
  assert.equal(writes[0].at(-1)[0][1], "'=1+1");
  assert.equal(writes[0].at(-1)[0][4], "'=SUM(1,2)");
  assert.equal(calls.some(([op]) => op === "error"), false);
});

test("a competing export cannot read or append rows while the document is locked", () => {
  const { run, calls, lifecycle } = setup([], [row], { busy: true });
  assert.match(run(exportLabel), /cannot lock/i);
  assert.deepEqual(calls.slice(0, -1), lookup);
  assert.equal(calls.at(-1)[0], "error");
  assert.deepEqual(lifecycle, ["lock"]);
});

test("a title edit clears an empty description, preserves blank color and omits unmanaged metadata", () => {
  const { run, calls, Events } = setup([["abc", "New title", start, end, "", ""]]);
  const target = {
    ...newEvent,
    id: "abc",
    eventType: "default",
    attendees: [{ email: "guest@example.com" }],
    reminders: { useDefault: true },
    location: "Office",
    extendedProperties: { private: { note: "keep" } },
  };
  Events.get = () => target;
  const patch = Events.patch;
  Events.patch = (changes, ...args) => {
    patch(changes, ...args);
    Object.assign(target, changes);
  };
  const expected = { ...target, summary: "New title", description: "" };
  run(importLabel);
  assert.deepEqual(calls.slice(2), [[
    "patch",
    { summary: "New title", description: "", start: newEvent.start, end: newEvent.end },
    calendarId,
    "abc",
  ]]);
  assert.deepEqual(structuredClone(target), expected);
});

test("unsupported events are reported and skipped before editing or exporting", () => {
  const unsupported = [
    { id: "allday", start: { date: "2023-06-01" }, end: { date: "2023-06-02" } },
    { ...newEvent, id: "special", eventType: "focusTime" },
    { ...newEvent, id: "recurring", recurrence: ["RRULE:FREQ=DAILY"] },
    { id: "incomplete", start: newEvent.start },
  ];
  const rows = unsupported.map(({ id }) => [id, ...row.slice(1)]);
  const { run, calls, Events } = setup([...rows, row]);
  Events.get = (_, id) => unsupported.find(event => event.id === id) || { ...newEvent, id };
  Events.list = () => ({ items: unsupported });
  run(importLabel);
  run(exportLabel);
  assert.deepEqual(calls.slice(2), [
    ["error", "Row 2 (ID allday): skipped all-day event"],
    ["error", "Row 3 (ID special): skipped event type focusTime"],
    ["error", "Row 4 (ID recurring): skipped recurring event"],
    ["error", "Row 5 (ID incomplete): skipped event without start or end time"],
    ["patch", newEvent, calendarId, "abc"],
    ["calendar", calendarId],
  ]);
});

test("empty operations report once without writing", () => {
  for (const label of [importLabel, exportLabel]) {
    const { run, alerts } = setup();
    run(label);
    assert.equal(alerts.length, 1);
    assert.match(alerts[0], /Nothing to process/);
    assert.match(alerts[0], /Skipped: 0 .* Failed: 0/);
  }
});

test("both import callbacks show one summary after unlocking", () => {
  const { run, alerts, runLegacyImport, alertLifecycle } = setup([["", ...row.slice(1)]]);
  run(importLabel);
  runLegacyImport();
  assert.equal(alerts.length, 2);
  assert.deepEqual(alertLifecycle, ["release", "release"]);
  assert.match(alerts[0], /Import — Complete\nCreated: 1 .* Updated: 0/);
  assert.match(alerts[1], /Import — Complete\nCreated: 0 .* Updated: 1/);
});

test("import counts invalid rows once, skips blanks and identifies failed updates", () => {
  const { run, alerts, Events } = setup([
    ["", "", "", "", "", ""],
    ["", "", "", "", "", "bad"],
    ["", ...row.slice(1)],
    row,
  ]);
  Events.patch = () => { throw new Error("Not Found"); };
  run(importLabel);
  assert.equal(alerts.length, 1);
  assert.match(alerts[0], /Partial failure/);
  assert.match(alerts[0], /Created: 1 .* Updated: 0/);
  assert.match(alerts[0], /Skipped: 1 .* Failed: 1/);
  assert.match(alerts[0], /Row 3: title.*start.*end.*color/);
  assert.match(alerts[0], /Row 5 .*abc.*not found/);
});

test("a failed insert and an unconfirmed ID do not count as created", () => {
  for (const options of [{ insertError: "Denied" }, { response: null }]) {
    const { run, alerts } = setup([["", ...row.slice(1)]], [], options);
    run(importLabel);
    assert.match(alerts[0], /Import — Failed/);
    assert.match(alerts[0], /Created: 0/);
    assert.match(alerts[0], /Failed: 1/);
    assert.match(alerts[0], /Row 2/);
  }
});

test("write-back recovery IDs take priority over a long list of skipped rows", () => {
  const rows = Array(12).fill(["", "No dates", "", "", "", ""]);
  const { run, alerts } = setup([...rows, ["", ...row.slice(1)]], [], { saveError: true });
  run(importLabel);
  assert.match(alerts[0], /Partial failure/);
  assert.match(alerts[0], /Created: 1/);
  assert.match(alerts[0], /ID saves failed: 1.*before importing again/);
  assert.match(alerts[0], /Row 14: created1/);
  assert.match(alerts[0], /3 more.*execution logs/);
});

test("export distinguishes completed appends, unchanged rows and conflicts", () => {
  const { run, alerts } = setup([], [row]);
  run(exportLabel);
  run(exportLabel);
  assert.equal(alerts.length, 2);
  assert.match(alerts[0], /Export — Complete\nExported: 1\nSkipped: 0/);
  assert.match(alerts[1], /Export — Complete\nExported: 0\nSkipped: 1/);
  const mixed = setup([["abc", "Local title", ...row.slice(2)]], [row, ["def", ...row.slice(1)]]);
  mixed.run(exportLabel);
  assert.match(mixed.alerts[0], /Review skipped items/);
  assert.match(mixed.alerts[0], /Exported: 1\nSkipped: 1/);
  assert.match(mixed.alerts[0], /Row 2/i);
});

test("failed batch writes and flushes never claim an export succeeded", () => {
  for (const options of [{ writeError: true }, { finalFlushError: true }]) {
    const { run, alertLifecycle, calls } = setup([], [row, ["def", ...row.slice(1)]], options);
    const message = run(exportLabel);
    assert.match(message, /Export — Stopped\nExported: 0/);
    assert.match(message, /Failed: 2/);
    assert.match(message, /Check the sheet/);
    assert.deepEqual(alertLifecycle, ["release"]);
    assert.ok(calls.some(([op]) => op === "error"));
  }
});

test("deferred ID save failures keep the recovery ID visible after releasing the lock", () => {
  const { run, calls, alertLifecycle } = setup([["", ...row.slice(1)]], [], { finalFlushError: true });
  const message = run(importLabel);
  assert.match(message, /Stopped/);
  assert.match(message, /Created: 1/);
  assert.match(message, /ID saves failed: 1/);
  assert.match(message, /Row 2: created1/);
  assert.deepEqual(alertLifecycle, ["release"]);
  assert.ok(calls.some(([op, detail]) => op === "error" && /created1.*flush error/.test(detail)));
});

const selectedLabel = "Import selected rows to Calendar";

test("selected import checks IDs outside the selection and never falls back to all rows", () => {
  const rows = [row, [...row], ["", ...row.slice(1)], ["", ...row.slice(1)]];
  const { run, sheet, calls } = setup(rows);
  const selection = { getRow: () => 3, getLastRow: () => 5 };
  sheet.getActiveRangeList = () => ({ getRanges: () => [selection, selection] });
  sheet.isRowHiddenByFilter = n => n === 5;
  sheet.isRowHiddenByUser = () => false;
  assert.match(run(selectedLabel), /Row 3: duplicate id/);
  assert.equal(rows[2][0], "created1");
  sheet.getActiveRangeList = () => null;
  assert.match(run(selectedLabel), /Select visible/);
  assert.deepEqual(calls.filter(([action]) => ["save", "patch"].includes(action)), [["save", 4, 1, "created1"]]);
});

function panelFixture(rows = []) {
  const fixture = setup(rows, []);
  const { context } = fixture;
  const store = new Map();
  context.PropertiesService.getDocumentProperties = () => ({
    getProperty: key => store.get(key) ?? null,
    setProperty: (key, value) => store.set(key, value),
    deleteProperty: key => store.delete(key),
  });
  const entry = { id: calendarId, summary: "Test calendar", accessRole: "writer" };
  context.Calendar.CalendarList = { list: () => ({ items: [entry] }), get: () => entry };
  return { ...fixture, store, entry };
}

test("sidebar saves shared dates, rejects stale revisions and tabs, and prevents read-only imports", () => {
  const { context, sheet, entry, run, calls } = panelFixture([row]);
  const first = context.getSyncPanel();
  assert.equal(first.endDate, "2023-12-31");
  const saved = context.saveSyncPanel({ ...first, endDate: "2023-01-01" });
  assert.equal(saved.endDate, "2023-01-01");
  assert.throws(() => context.resetSyncPanel(first), /changed/);
  assert.throws(() => context.saveSyncPanel({ ...saved, sheetId: 42 }), /changed/);
  entry.accessRole = "reader";
  assert.match(run(importLabel), /read-only/);
  assert.ok(!calls.some(([name]) => name === "patch"));
  sheet.getName = () => "Renamed";
  assert.match(context.exportSyncRange(saved), /changed/);
  run(exportLabel);
  assert.deepEqual(calls.find(([name]) => name === "list"), ["list", "2023-01-01T03:00:00.000Z", "2023-01-02T03:00:00.000Z"]);
});

test("invalid properties block synchronization but allow recovery on an empty sheet", () => {
  const { context, store, run } = panelFixture();
  store.set("calendar-sync.tab.7", "{");
  assert.match(run(importLabel), /Invalid saved/);
  const panel = context.getSyncPanel();
  assert.equal(panel.invalid, true);
  assert.equal(context.resetSyncPanel(panel).saved, false);
  assert.equal(store.size, 0);
});

test("one-time exports respect DST boundaries without saving changes or requesting invalid windows", () => {
  const { context, calls, store } = panelFixture();
  context.Utilities.parseDate = value => new Date(value + (value === "2026-03-08" ? "T05:00:00Z" : "T04:00:00Z"));
  vm.runInContext('Object.assign(SYNC_CONFIG, {timeZone:"America/New_York"})', context);
  const panel = context.getSyncPanel();
  const input = { ...panel, startDate: "2026-03-08", endDate: "2026-03-08" };
  assert.match(context.exportSyncRange(input), /Nothing to process/);
  assert.match(context.exportSyncRange({ ...input, startDate: "2026-03-09" }), /Stopped/);
  assert.match(context.exportSyncRange({ ...input, endDate: "2026-02-30" }), /Stopped/);
  assert.deepEqual(calls.filter(([name]) => name === "list"), [["list", "2026-03-08T05:00:00.000Z", "2026-03-09T04:00:00.000Z"]]);
  assert.equal(store.size, 0);
});

test("date presets use the selected zone, Monday weeks and calendar month boundaries", () => {
  const { context } = setup();
  context.Utilities.formatDate = (_, zone) => zone === "UTC" ? "2024-01-01" : "2023-12-31";
  const preset = (key, zone) => Object.values(context.getSyncPreset(key, zone));
  assert.deepEqual(preset("week", "America/Sao_Paulo"), ["2023-12-25", "2023-12-31"]);
  assert.deepEqual(preset("month", "UTC"), ["2024-02-01", "2024-02-29"]);
  assert.deepEqual(preset("30", "America/Sao_Paulo"), ["2023-12-31", "2024-01-29"]);
});

test("history records mixed results for the correct rows and stays off by default", () => {
  const { context, run, Events } = panelFixture([row, ["", ...row.slice(1)], ["", "Bad"], ["bad", ...row.slice(1)]]);
  const outcomes = [];
  context.statusWriter_ = () => (n, status) => outcomes.push([n, status]);
  Events.patch = (_, __, id) => { if (id === "bad") throw Error("denied"); };
  const panel = context.saveSyncPanel({ ...context.getSyncPanel(), showStatus: true });
  run(importLabel);
  assert.deepEqual(outcomes, [[2,"Updated"],[3,"Created"],[4,"Skipped"],[5,"Failed"]]);
  context.saveSyncPanel({ ...panel, showStatus: false });
  run(importLabel);
  assert.equal(outcomes.length, 4);
});

test("the installed script serves the complete sidebar without a second Apps Script file", () => {
  const { context } = setup();
  const expected = readFileSync(require.resolve("../src/sidebar.html"), "utf8").replaceAll("\r\n", "\n");
  let displayed;
  context.HtmlService = {
    createHtmlOutput: html => ({ setTitle: title => ({ html, title }) }),
  };
  context.SpreadsheetApp.getUi().showSidebar = output => { displayed = output; };
  context.showSyncSettings();
  assert.equal(displayed.title, "Sync settings");
  assert.equal(displayed.html, expected);
});

test("a new tab can connect before data entry and then import a timed row", () => {
  const rows = [];
  const { context, sheet, run } = panelFixture(rows);
  sheet.getName = () => "Events 2";
  const panel = context.getSyncPanel();
  assert.equal(panel.calendarId, "");
  context.saveSyncPanel({ ...panel, calendarId });
  rows.push(["", "First event", start, end, "", ""]);
  assert.match(run(importLabel), /Created: 1/);
  assert.equal(rows[0][0], "created1");
  assert.match(run(importLabel), /Updated: 1/);
});

test("a target change while fetching Calendar pages cancels the append", () => {
  const { context, Events, run, calls } = panelFixture();
  const panel = context.saveSyncPanel(context.getSyncPanel());
  Events.list = () => {
    context.saveSyncPanel({ ...panel, showStatus: true });
    return { items: [{ ...newEvent, id: "fetched" }] };
  };
  assert.match(run(exportLabel), /settings changed/);
  assert.ok(!calls.some(([action]) => action === "write"));
});
