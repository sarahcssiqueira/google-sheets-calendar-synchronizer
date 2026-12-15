const test = require("node:test");
const assert = require("node:assert/strict");
const { existsSync, readFileSync, writeFileSync } = require("node:fs");
const { join } = require("node:path");
const pushDev = require("../scripts/push-dev.cjs");

function simulate({ scriptId = "sandbox", marker = "sandbox", extra = false } = {}) {
  const calls = [];
  let dir;
  const run = (command, args, { cwd }) => {
    dir = cwd;
    calls.push([command, ...args]);
    if (args[0] === "clone-script") {
      const write = (name, value) => writeFileSync(join(cwd, name), value);
      write(".clasp.json", JSON.stringify({ scriptId }));
      write("appsscript.json", '{"timeZone":"UTC"}');
      write("main.js", "// sync-development " + marker);
      if (extra) write("other.html", "keep");
    } else {
      assert.equal(readFileSync(join(cwd, "appsscript.json"), "utf8"), '{"timeZone":"UTC"}');
      assert.equal(readFileSync(join(cwd, "main.js"), "utf8"),
        "// sync-development sandbox\n" + readFileSync(__filename, "utf8"));
    }
  };
  function push() {
    try {
      pushDev("sandbox", __filename, run);
    } finally {
      assert.equal(existsSync(dir), false);
    }
  }
  return { calls, push };
}

test("clasp pushes only to the marked development script and preserves its manifest", () => {
  const fixture = simulate();
  fixture.push();
  assert.deepEqual(fixture.calls, [["clasp", "clone-script", "sandbox"], ["clasp", "push"]]);
});

test("clasp rejects missing IDs, mismatched targets, unmarked copies and extra files", () => {
  assert.throws(() => pushDev("", __filename, assert.fail), /DEV_SCRIPT_ID/);
  for (const options of [{ scriptId: "other" }, { marker: "other" }, { extra: true }]) {
    const fixture = simulate(options);
    assert.throws(fixture.push, /target|marker|manifest/);
    assert.deepEqual(fixture.calls, [["clasp", "clone-script", "sandbox"]]);
  }
});

test("a development push applies only the allowed .env settings to the uploaded copy", (t) => {
  const { mkdtempSync, rmSync } = require("node:fs");
  const dir = mkdtempSync(join(require("node:os").tmpdir(), "sync-settings-"));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const file = join(dir, ".env");
  const artifact = join(dir, "main.js");
  const source = 'const SYNC_CONFIG = { timeZone: "UTC" };';
  writeFileSync(artifact, source);
  writeFileSync(file, [
    "DEV_SCRIPT_ID=sandbox",
    "DEV_CALENDAR_ID=test@example.com",
    'DEV_SHEET_NAME="Events #1"',
    "DEV_TIME_ZONE=",
    "DEV_START_DATE=2026-01-01",
    "DEV_END_DATE=2027-01-01",
    "UNRELATED=private-value",
  ].join("\n"));
  const { id, config } = pushDev.developmentSettings(file);
  let uploaded;
  pushDev(id, artifact, (command, args, { cwd }) => {
    if (args[0] === "clone-script") {
      writeFileSync(join(cwd, ".clasp.json"), '{"scriptId":"sandbox"}');
      writeFileSync(join(cwd, "appsscript.json"), "{}");
      writeFileSync(join(cwd, "main.js"), "// sync-development sandbox");
    } else {
      uploaded = readFileSync(join(cwd, "main.js"), "utf8");
    }
  }, config);
  assert.equal(readFileSync(artifact, "utf8"), source);
  assert.doesNotMatch(uploaded, /private-value/);
  const result = require("node:vm").runInNewContext(uploaded + "\nSYNC_CONFIG");
  assert.deepEqual({ ...result }, {
    calendarId: "test@example.com", sheetName: "Events #1", timeZone: "UTC",
    startDate: "2026-01-01", endDate: "2027-01-01",
  });
});

test("the unconfigured example cannot trigger a development push", () => {
  assert.throws(() => pushDev.developmentSettings(join(__dirname, "../.env.example")), /DEV_CALENDAR_ID/);
});
