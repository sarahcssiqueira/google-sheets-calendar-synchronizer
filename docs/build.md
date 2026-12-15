# Build and verify the Apps Script file

Use Node.js 22 and npm from the repository root.

```sh
npm ci
npm run typecheck
npm test
npm run test:build
```

`npm test` runs the original fixtures against `main.js`. The final command
rebuilds `dist/main.js`, checks that it matches the tracked copy, and runs
the same fixtures against that file. If the copy is stale, update it with
`npm run refresh` and review the diff before committing. The suite also
checks that the script loads without Node globals or a module loader, exposes
the menu functions and keeps `SYNC_CONFIG` editable.

To generate only the JavaScript file, run `npm run build`. [The build script](../scripts/build.cjs)
combines the TypeScript sources and embeds `src/sidebar.html` as a string.
esbuild preserves top-level function names for Apps Script.
The TypeScript callback contract in `src/callbacks.ts` checks the entry points
against the current source without adding runtime wrappers. Keep imports,
exports and Node dependencies out of the Apps Script source.

## Live compatibility check before merging the migration

Local tests cannot establish that the Apps Script editor discovers the menu
callbacks. Keep the existing release until this check passes.

1. Follow the [test spreadsheet setup](../README.md#install-in-a-disposable-spreadsheet-first)
   with a disposable calendar. Substitute the full contents of `dist/main.js`
   for the original script. Enable Calendar v3, edit `SYNC_CONFIG`, save and reload.
2. Open **Sync Data with Calendar**. Confirm **About → Documentation** opens a
   dialog. Import one valid timed row with a blank ID. Authorize as needed and
   verify the returned ID in column A.
3. Import the same row again and verify that only one event exists. Create a
   second timed event within the export window directly in Calendar. Export
   twice and confirm it appears once in the sheet.
4. Record the tested commit, menu results, row and event counts, and any
   errors in the build issue. Merge the migration only if the baseline,
   artifact and live checks pass. Otherwise retain the current source and
   report the failing step without including private IDs or calendar data.

## Phase 2 smoke checks

1. Create two templates in the disposable spreadsheet. Verify the old tabs
   are intact and connect one template to the private calendar before adding data.
2. Rename the configured tab, reopen the sidebar and verify that the calendar
   is unchanged. Switch tabs while the sidebar is open and confirm that saving
   stale settings is rejected.
3. With a second editor who can only read the test calendar, confirm that the
   saved settings are shared and that export works while import is blocked.
4. Add notes in G and enable row history. Select two timed rows and hide one
   with an ordinary filter. Import the selection and check that only the
   visible row gets an ID and a status, leaving G intact.
5. Export one day from the sidebar and check both date boundaries in Calendar.
   Reopen settings and confirm that the saved defaults are unchanged.
