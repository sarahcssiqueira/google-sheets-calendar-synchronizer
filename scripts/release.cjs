const { writeFileSync } = require("node:fs");

// Accept the project's stable and numbered preview tags only.
function releaseNotes(tag, repo) {
  const format = /^v(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)(?:-(?:alpha|beta|rc)\.[1-9]\d*)?$/;
  if (!format.test(tag)) {
    throw new Error("Expected a tag such as v1.2.3 or v1.2.3-beta.1.");
  }
  const url = "https://github.com/" + repo;
  const files = url + "/blob/" + tag;
  return [
    "**[Download main.js](" + url + "/releases/download/" + tag + "/main.js)** — the only file needed for installation.",
    "Paste it into **Extensions → Apps Script** and follow the [setup guide](" + files +
      "/README.md#install-in-a-disposable-spreadsheet-first). The sidebar is included. Skip the source archives.",
    "[Upgrade an existing sheet](" + files + "/README.md#upgrade-an-existing-sheet) · [All releases](" + url + "/releases)",
    "[Corresponding source (ZIP)](" + url + "/archive/refs/tags/" + tag + ".zip) · " +
      "[Build instructions](" + files + "/docs/build.md) · [GPL-3.0-or-later](" + files + "/LICENSE)",
    tag.includes("-") ? "Prerelease. Start with a disposable spreadsheet and a private test calendar." : "",
  ].join("\n\n");
}

if (require.main === module) {
  const notes = releaseNotes(process.env.GITHUB_REF_NAME, process.env.GITHUB_REPOSITORY);
  writeFileSync("release-notes.md", notes + "\n\n");
}

module.exports = releaseNotes;
