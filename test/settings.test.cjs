const test = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");

const script = process.env.npm_lifecycle_event === "test:build" ? "../dist/main.js" : "../main.js";
const source = readFileSync(require.resolve(script), "utf8");
const settings = {
  calendarId: "shared@example.com", timeZone: "UTC", startDate: "2026-01-01",
  endDate: "2027-01-01", showStatus: false,
};

function tab(id, name, populated = false) {
  return {
    getSheetId: () => id,
    getName: () => name,
    getLastRow: () => 2,
    getRange: (...range) => {
      assert.deepEqual(range, [2, 1, 1, 6]);
      return { isBlank: () => !populated };
    },
  };
}

function editor(store, role = "writer") {
  const context = vm.createContext({
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: key => store.get(key) ?? null,
        setProperty: (key, value) => store.set(key, value),
        deleteProperty: key => store.delete(key),
      }),
    },
    Utilities: {
      parseDate: value => new Date(value + "T00:00:00Z"),
      formatDate: date => date.toISOString().slice(0, 10),
    },
    Calendar: { CalendarList: {
      get(id) {
        if (!role) throw Error("revoked");
        return { id, accessRole: role };
      },
      list({ pageToken }) {
        return pageToken
          ? { items: [{ summary: "Work", id: "b", accessRole: "owner" }] }
          : { items: [{ summaryOverride: "Work", id: "a", accessRole: "reader" }], nextPageToken: "2" };
      },
    } },
  });
  vm.runInContext(source, context);
  return context;
}

test("tab settings persist across editors and renames, with isolated reset and no extra fields", () => {
  const store = new Map([["unrelated", "keep"]]);
  const first = editor(store);
  const a = tab(0, "Events");
  const b = tab(2, "Other");
  assert.equal(first.readSettings_(a), null);
  first.saveSettings_(a, { ...settings, token: "discard" });
  first.saveSettings_(b, { ...settings, calendarId: "other" });
  const second = editor(store, "reader");
  assert.deepEqual({ ...second.readSettings_(tab(0, "Renamed")) }, settings);
  second.resetSettings_(a);
  assert.equal(first.readSettings_(a), null);
  assert.equal(first.readSettings_(b).calendarId, "other");
  assert.equal(store.get("unrelated"), "keep");
});

test("invalid settings cannot fall back silently or overwrite a valid configuration", () => {
  const store = new Map();
  const api = editor(store);
  const sheet = tab(5, "Events");
  api.saveSettings_(sheet, settings);
  for (const invalid of [{ calendarId: "primary" }, { showStatus: "yes" }, { endDate: settings.startDate }]) {
    assert.throws(() => api.saveSettings_(sheet, { ...settings, ...invalid }));
  }
  assert.deepEqual({ ...api.readSettings_(sheet) }, settings);
  store.set([...store.keys()][0], "{broken");
  assert.throws(() => api.readSettings_(sheet), /Invalid saved/);
  api.resetSettings_(sheet);
  assert.equal(api.readSettings_(sheet), null);
});

test("saved or manual targets cannot be redirected by save or reset on populated tabs", () => {
  const api = editor(new Map());
  const sheet = tab(1, "Events", true);
  vm.runInContext('Object.assign(SYNC_CONFIG,{sheetName:"Events",calendarId:"manual"})', api);
  assert.throws(() => api.saveSettings_(sheet, settings), /empty tab/);
  api.saveSettings_(sheet, { ...settings, calendarId: "manual" });
  api.resetSettings_(sheet);
  api.saveSettings_(tab(1, "Events"), settings);
  assert.throws(() => api.saveSettings_(sheet, { ...settings, calendarId: "other" }), /empty tab/);
  assert.throws(() => api.resetSettings_(sheet), /redirect/);
  assert.equal(api.readSettings_(sheet).calendarId, settings.calendarId);
});

test("picker includes both pages and preserves duplicate names, IDs and roles", () => {
  const api = editor(new Map());
  assert.deepEqual(structuredClone(api.listCalendars_()), [
    { name: "Work", id: "a", accessRole: "reader" },
    { name: "Work", id: "b", accessRole: "owner" },
  ]);
});

test("calendar permissions are checked for each editor even after a successful save", () => {
  const store = new Map();
  const sheet = tab(1, "Events");
  const reader = editor(store, "reader");
  reader.saveSettings_(sheet, settings);
  reader.assertCalendarAccess_(settings.calendarId, false);
  assert.throws(() => reader.assertCalendarAccess_(settings.calendarId, true), /read-only/);
  editor(store).assertCalendarAccess_(settings.calendarId, true);
  const revoked = editor(store, null);
  assert.throws(() => revoked.saveSettings_(sheet, { ...settings, showStatus: true }), /access/);
  assert.equal(reader.readSettings_(sheet).showStatus, false);
});
