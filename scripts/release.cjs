const { writeFileSync } = require("node:fs");
const { version } = require("../package.json");

// Accept the project's stable and numbered preview tags only.
function releaseNotes(tag, expectedVersion, repo) {
  if (!expectedVersion) throw new Error("Set the package.json version in a release preparation PR before tagging.");
  const format = /^v(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)(?:-(?:alpha|beta|rc)\.[1-9]\d*)?$/;
  if (!format.test(tag) || tag !== "v" + expectedVersion) {
    throw new Error("Expected a supported release tag matching package.json: v" + expectedVersion);
  }
  const url = "https://github.com/" + repo;
  const files = url + "/blob/" + tag;
  return [
    "**[Download main.js](" + url + "/releases/download/" + tag + "/main.js)** — the only file needed for installation.",
    "Paste it into **Extensions → Apps Script** and follow the [setup guide](" + files +
      "/README.md#install-in-a-disposable-spreadsheet-first). The sidebar is included. Skip the source archives.",
    "[Upgrade an existing sheet](" + files + "/README.md#upgrade-an-existing-sheet) · [All releases](" + url + "/releases)",
    tag.includes("-") ? "Prerelease. Start with a disposable spreadsheet and a private test calendar." : "",
  ].join("\n\n");
}

if (require.main === module) {
  const notes = releaseNotes(process.env.GITHUB_REF_NAME, version,
    process.env.GITHUB_REPOSITORY);
  writeFileSync("release-notes.md", notes + "\n\n");
}

module.exports = releaseNotes;
