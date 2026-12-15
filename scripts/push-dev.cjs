const { execFileSync } = require("node:child_process");
const { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } = require("node:fs");
const { tmpdir } = require("node:os");
const { join, resolve } = require("node:path");

function pushDev(id, artifact, run = execFileSync) {
  if (!/^[a-zA-Z0-9_][a-zA-Z0-9_-]*$/.test(id || "")) {
    throw new Error("Set DEV_SCRIPT_ID to the private development script ID.");
  }
  const source = readFileSync(artifact, "utf8");
  if (!source.trim()) throw new Error("Empty build. Run npm run test:build first.");

  // Keep local IDs and the remote manifest outside the checkout.
  const cwd = mkdtempSync(join(tmpdir(), "calendar-dev-"));
  try {
    const clasp = (...args) => run("clasp", args, { cwd, stdio: "inherit" });
    clasp("clone-script", id);
    const read = (name) => readFileSync(join(cwd, name), "utf8");
    const config = JSON.parse(read(".clasp.json"));
    if (config.scriptId !== id || resolve(cwd, config.rootDir || ".") !== cwd) {
      throw new Error("Unexpected clasp target or root directory.");
    }

    // A push replaces project contents. Refuse additional files and unmarked copies.
    const files = readdirSync(cwd).filter(name => ![".clasp.json", "appsscript.json"].includes(name));
    if (files.length !== 1 || !/^main\.(js|gs)$/.test(files[0])) {
      throw new Error("Expected only main and the manifest in the development project.");
    }
    const marker = "// sync-development " + id;
    if (read(files[0]).split(/\r?\n/, 1)[0] !== marker) {
      throw new Error("Missing or incorrect development marker. Check docs/clasp.md.");
    }
    JSON.parse(read("appsscript.json"));
    writeFileSync(join(cwd, files[0]), marker + "\n" + source);
    clasp("push");
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
}

if (require.main === module) {
  pushDev(process.env.DEV_SCRIPT_ID, join(__dirname, "../dist/main.js"));
}
module.exports = pushDev;
