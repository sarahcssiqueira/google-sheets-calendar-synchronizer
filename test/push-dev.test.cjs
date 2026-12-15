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
