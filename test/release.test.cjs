const test = require("node:test");
const assert = require("node:assert/strict");
const releaseNotes = require("../scripts/release.cjs");

const repo = "sarahcssiqueira/google-sheets-calendar-synchronizer";

test("the Git tag alone determines the installer and documentation links", () => {
  const tag = "v1.2.3";
  const notes = releaseNotes(tag, repo);
  assert.ok(notes.includes("/releases/download/" + tag + "/main.js"));
  assert.ok(notes.includes("/blob/" + tag + "/README.md"));
});

test("only numbered prereleases display the preview notice", () => {
  for (const v of ["0.1.0", "0.1.0-alpha.1", "0.1.0-beta.2", "1.0.0-rc.10"]) {
    const notes = releaseNotes("v" + v, repo);
    assert.equal(notes.includes("Prerelease."), v.includes("-"));
  }
});

test("unsupported release tags are rejected", () => {
  for (const tag of [undefined, "1.2.3", "v1", "v1.2", "v1.02.3", "v1.2.3-beta.0", "v1.2.3-test", "v1.2.3-rc.01"]) {
    assert.throws(() => releaseNotes(tag, repo), /tag/);
  }
});
