// Apps Script discovers named global functions. Keep one unwrapped script,
// including the sidebar, so users still install by copying only main.js.
const { readFileSync, mkdirSync, writeFileSync } = require("node:fs");
const { transformSync } = require("esbuild");

const read = name => readFileSync("src/" + name, "utf8").replaceAll("\r\n", "\n");
const source = ["main.ts", "settings.ts", "rows.ts", "panel.ts"].map(read).join("\n");
const { code } = transformSync(source, {
  loader: "ts", target: "es2020", charset: "utf8", legalComments: "inline",
  tsconfigRaw: { compilerOptions: { alwaysStrict: true } },
  define: { SIDEBAR_HTML: JSON.stringify(read("sidebar.html")) },
});
mkdirSync("dist", { recursive: true });
writeFileSync("dist/main.js", code);
