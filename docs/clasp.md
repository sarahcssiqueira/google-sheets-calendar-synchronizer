# Push a local build to a disposable spreadsheet

[DEV-05 (#37)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/issues/37)
uses the `dist/main.js` artifact from [#34](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/issues/34).
Run the build commands on a checkout that includes both changes. The manual
installation in the [README](../README.md) still works without clasp.

## Link a private development project once

1. Use a development account with no edit access to the official template.
   Enable the [Apps Script API](https://script.google.com/home/usersettings).
   Install [clasp 3](https://github.com/google/clasp) and sign in to that account
   using Node.js 22 or later.

   ```sh
   npm install --global @google/clasp@3
   clasp login
   ```

2. Create a new private spreadsheet. Open **Extensions → Apps Script**, rename
   the starter file to `main` and enable Calendar v3 as `Calendar` under **Services**.
   Copy the **Script ID** from **Project Settings**.
3. Replace the starter contents with the following single line, substituting the
   actual script ID. Save the project. Only mark disposable projects.

   ```js
   // sync-development YOUR_SCRIPT_ID
   ```

4. Copy the [example](../.env.example) once from the repository root.

   ```sh
   cp .env.example .env
   ```

5. In `.env`, set `DEV_SCRIPT_ID` to the ID in the marker and `DEV_CALENDAR_ID`
   to your private test calendar ID. Quote tab names containing spaces or `#`.
   Blank optional fields keep the build defaults. For example, use
   `DEV_SHEET_NAME="Events"` for the README test tab.

Git ignores `.env`. Keep credentials in clasp. The development script's editors
can see the configured calendar ID and settings. The helper uses the local file
when present. Without it, the original shell variable `DEV_SCRIPT_ID` selects
the target and you must edit `SYNC_CONFIG` manually after each push.

## Rebuild and push

From the repository root, install locked dependencies with `npm ci` and run:

```sh
npm run test:build && node scripts/push-dev.cjs
```

Each push **replaces all code in the marked main file**, including any manual
configuration. The helper applies your local settings at the end of the uploaded
script on every push. Both `main.js` and `dist/main.js` stay unchanged.
Avoid concurrent edits. The helper clones into a temporary directory,
checks the script ID and matching first-line marker, rejects additional files,
keeps the existing manifest and pushes the generated JavaScript with the marker.
Only that script project is updated. The temporary checkout is removed afterwards.

## Verify

- Reload the development spreadsheet and run both menu actions following
  [Verify the installation](../README.md#verify-the-installation).
- Confirm the official template is unchanged. Check `git status --short` for
  unintended local files. The build output should be ignored.
- Run `node --test test/push-dev.test.cjs` for offline checks of the target
  guards, manifest preservation and cleanup. No Google credentials are needed.
- Run `clasp logout` and `unset DEV_SCRIPT_ID` when finished.
