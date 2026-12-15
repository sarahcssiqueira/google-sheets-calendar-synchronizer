const { execFileSync } = require("node:child_process");
const { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } = require("node:fs");
const { tmpdir } = require("node:os");
const { join, resolve } = require("node:path");
const { parseEnv } = require("node:util");

function developmentSettings(file) {
  let env;
  try {
    env = parseEnv(readFileSync(file, "utf8"));
  } catch (error) {
    // Preserve the original shell-only workflow when no local file exists.
    if (error.code === "ENOENT") return { id: process.env.DEV_SCRIPT_ID };
    throw error;
  }
  if (!env.DEV_CALENDAR_ID?.trim()) throw new Error("Set DEV_CALENDAR_ID in .env.");

  const config = { calendarId: env.DEV_CALENDAR_ID };
  if (env.DEV_SHEET_NAME) config.sheetName = env.DEV_SHEET_NAME;
  if (env.DEV_TIME_ZONE) config.timeZone = env.DEV_TIME_ZONE;
  if (env.DEV_START_DATE) config.startDate = env.DEV_START_DATE;
  if (env.DEV_END_DATE) config.endDate = env.DEV_END_DATE;
  return { id: env.DEV_SCRIPT_ID, config };
}

function pushDev(id, artifact, run = execFileSync, overrides) {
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
    // Apply settings only to the temporary copy, leaving release artifacts untouched.
    const settings = overrides ? "\nObject.assign(SYNC_CONFIG, " + JSON.stringify(overrides) + ");\n" : "";
    writeFileSync(join(cwd, files[0]), marker + "\n" + source + settings);
    clasp("push");
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
}

if (require.main === module) {
  const { id, config } = developmentSettings(join(__dirname, "../.env"));
  pushDev(id, join(__dirname, "../dist/main.js"), execFileSync, config);
}
module.exports = pushDev;
module.exports.developmentSettings = developmentSettings;
