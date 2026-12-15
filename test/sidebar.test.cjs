const test = require("node:test");
const assert = require("node:assert/strict");
const vm = require("node:vm");
const { readFileSync } = require("node:fs");

function sidebar() {
  const html = readFileSync(require.resolve("../src/sidebar.html"), "utf8");
  const controls = {};
  for (const [, id] of html.matchAll(/ id="(\w+)"/g)) controls[id] = { id };
  controls.panel.reportValidity = () => true;
  controls.calendar.replaceChildren = first => { controls.calendar.options = [first]; };
  controls.calendar.add = option => controls.calendar.options.push(option);
  const calls = [];
  const data = {
    sheetId: 7, revision: "rev", sheetName: "Events", timeZone: "UTC",
    calendarId: "one", showStatus: false, saved: true,
    startDate: "2027-01-01", endDate: "2027-01-31",
    calendars: [
      { id: "one", name: "<img>", accessRole: "reader" },
      { id: "two", name: "<img>", accessRole: "writer" },
    ],
  };
  const run = {
    withSuccessHandler(fn) { this.success = fn; return this; },
    withFailureHandler(fn) { this.failure = fn; return this; },
    getSyncPanel() { this.success(data); },
    getSyncPreset(name, zone) {
      calls.push([name, zone]);
      this.success({ startDate: "2027-02-01", endDate: "2027-02-28" });
    },
    saveSyncPanel(values) {
      calls.push(["save", structuredClone(values)]);
      this.success({ ...data, ...values, revision: "new" });
    },
    exportSyncRange(values) {
      calls.push(["export", structuredClone(values)]);
      this.failure(new Error("Stale tab"));
    },
  };
  vm.runInNewContext(html.match(/<script>([\s\S]+?)<\/script>/)[1], {
    document: { getElementById: id => controls[id] },
    Option: class { constructor(text, value) { Object.assign(this, { text, value }); } },
    confirm: () => false,
    google: { script: { run, host: { close: () => calls.push("closed") } } },
  });
  return { controls, calls };
}

test("duplicate calendar names show access and IDs, and cancel never writes", () => {
  const { controls: ui, calls } = sidebar();
  assert.equal(ui.calendar.options[1].text, "<img> · reader · one");
  assert.equal(ui.calendar.options[2].text, "<img> · writer · two");
  assert.match(ui.access.textContent, /Read only/);
  ui.reset.onclick();
  ui.cancel.onclick();
  assert.deepEqual(calls, ["closed"]);
});

test("presets only export on confirmation and report stale tabs", () => {
  const { controls: ui, calls } = sidebar();
  ui.end.value = "2026-12-31";
  ui.export.onclick();
  assert.match(ui.message.textContent, /end date/);
  ui.preset.value = "month";
  ui.preset.onchange();
  assert.deepEqual(calls, [["month", "UTC"]]);
  ui.export.onclick();
  assert.deepEqual(calls[1], ["export", {
    sheetId: 7, revision: "rev", startDate: "2027-02-01", endDate: "2027-02-28",
  }]);
  assert.equal(ui.message.textContent, "Stale tab");
  assert.equal(ui.fields.disabled, false);
});

test("switching a target disables export until saved and refreshes the revision", () => {
  const { controls: ui, calls } = sidebar();
  ui.calendar.value = "two";
  ui.status.checked = true;
  ui.panel.oninput({ target: ui.calendar });
  assert.equal(ui.export.disabled, true);
  ui.panel.onsubmit({ preventDefault() {} });
  assert.equal(calls[0][1].calendarId, "two");
  assert.equal(calls[0][1].showStatus, true);
  assert.equal(ui.export.disabled, false);
  ui.export.onclick();
  assert.equal(calls[1][1].revision, "new");
});
