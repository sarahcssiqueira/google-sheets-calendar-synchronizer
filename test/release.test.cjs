const test = require("node:test");
const assert = require("node:assert/strict");
const releaseNotes = require("../scripts/release.cjs");

const repo = "sarahcssiqueira/google-sheets-calendar-synchronizer";

test("a release requires a matching version and links to the tagged installer", () => {
  const tag = "v1.2.3";
  assert.throws(() => releaseNotes(tag, undefined, repo), /version/i);
  const notes = releaseNotes(tag, "1.2.3", repo);
  assert.ok(notes.includes("/releases/download/" + tag + "/main.js"));
  assert.ok(notes.includes("/blob/" + tag + "/README.md"));
});

test("only numbered prereleases display the preview notice", () => {
  for (const v of ["0.1.0", "0.1.0-alpha.1", "0.1.0-beta.2", "1.0.0-rc.10"]) {
    const notes = releaseNotes("v" + v, v, repo);
    assert.equal(notes.includes("Prerelease."), v.includes("-"));
  }
});

test("mismatched or unsupported tags fail closed", () => {
  for (const tag of ["v1", "v1.2", "v1.02.3", "v1.2.3-beta.0", "v1.2.3-test", "v1.2.3-rc.01"]) {
    assert.throws(() => releaseNotes(tag, tag.slice(1), repo), /tag/);
  }
  assert.throws(() => releaseNotes("v1.2.3", "2.0.0", repo), /tag/);
});
