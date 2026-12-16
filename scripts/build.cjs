// Apps Script discovers named global functions. Keep one unwrapped script,
// including the sidebar, so users still install by copying only main.js.
const { readFileSync, mkdirSync, writeFileSync } = require("node:fs");
const { transformSync } = require("esbuild");

// The installer is distributed by itself. Keep the license with it, after the editable code.
const license = readFileSync("LICENSE", "utf8").replaceAll("\r\n", "\n").trimEnd();
const read = name => readFileSync("src/" + name, "utf8").replaceAll("\r\n", "\n");
const source = ["main.ts", "settings.ts", "rows.ts", "panel.ts"].map(read).join("\n");
const { code } = transformSync(source, {
  banner: `/*!
 * Google Sheets & Google Calendar Synchronizer
 * Copyright (C) 2023–2026 Sarah Siqueira
 * SPDX-License-Identifier: GPL-3.0-or-later
 * You may redistribute and modify this program under GNU GPL version 3 or later.
 * This program comes without warranty. See the full license at the end of this file.
 * Source and build instructions for each release:
 * https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases
 */`,
  footer: `/*\n${license}\n*/`,
  loader: "ts", target: "es2020", charset: "utf8", legalComments: "inline",
  tsconfigRaw: { compilerOptions: { alwaysStrict: true } },
  define: { SIDEBAR_HTML: JSON.stringify(read("sidebar.html")) },
});
mkdirSync("dist", { recursive: true });
writeFileSync("dist/main.js", code);
