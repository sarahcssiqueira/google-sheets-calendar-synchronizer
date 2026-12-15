# Google Sheets & Google Calendar Synchronizer

[![Project Status: WIP – Initial development is in progress, but there has not yet been a stable, usable release suitable for the public.](https://www.repostatus.org/badges/latest/wip.svg)](https://www.repostatus.org/#wip)
[![Release Version](https://img.shields.io/github/release/sarahcssiqueira/google-sheets-calendar-synchronizer.svg)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases/latest)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

Use **Sync Data with Calendar** in Google Sheets to import rows into Google Calendar
or append events to a sheet. Each action runs manually against one calendar and one
tab. Changes and deletions do not propagate automatically.

## Install in a disposable spreadsheet first

1. In Google Calendar, create a private test calendar. Open its **Settings and sharing**
   and copy the **Calendar ID** under **Integrate calendar**. Use an account that can
   read and edit events. Leave guests off test events.
2. Create a Google spreadsheet you can edit. Name the tab `Events` and set `sheetName` to `Events` in step 5. In row 1 enter
   the six headers below. Format C and D as **Date time**. Check the spreadsheet
   time zone under **File → Settings** so the displayed times match your intent.
3. From that spreadsheet, open **Extensions → Apps Script**. Paste the complete
   [main.js](main.js) into the bound script, replacing the starter code. Do not
   copy the tests. Save the project.
4. In the editor, click **+** next to **Services**. Select **Google Calendar API**,
   version **v3**, keep the identifier `Calendar` and click **Add**. If you attached a
   standard Google Cloud project, also enable **Google Calendar API** in that project.
   The default project handles this automatically. See Google's
   [advanced services guide](https://developers.google.com/apps-script/guides/services/advanced).
5. Edit `SYNC_CONFIG` as described below, save and reload the spreadsheet. Select
   the configured tab, then choose an action under **Sync Data with Calendar**.
   Review the [authorization request](https://developers.google.com/apps-script/guides/services/authorization)
   for spreadsheet and calendar access. Use the intended account. If authorization
   interrupts the run, check the sheet and calendar before repeating it.

![Opening the bound Apps Script editor](screenshots/access-google-script-editor.png)

### Configuration

| Setting | Value |
| --- | --- |
| `calendarId` | The exact ID from Calendar settings. Replace `YOUR CALENDAR ID`. |
| `sheetName` | The active tab name, for example `Events`. The spreadsheet file title is separate. |
| `timeZone` | An IANA name such as `America/Sao_Paulo`. The script leaves spreadsheet settings unchanged. |
| `startDate`, `endDate` | Export window in `YYYY-MM-DD`. Start midnight is inclusive and end midnight exclusive in the configured zone. For all of 2026 use `2026-01-01` and `2027-01-01`. |
| `columns` | Keep the default mapping below or assign each index 0–5 exactly once. |

Both actions validate the settings and active tab. **Import reads all populated
rows below the header, even outside the export window.** Neither action writes
to columns G onward.

### Sheet layout

| Column | Field | Import behavior |
| --- | --- | --- |
| A | Event ID | Leave blank only to create. The script saves the returned Calendar API ID here. Keep it unique, exact and free of surrounding spaces. |
| B | Title | Required. Whitespace alone is invalid. |
| C | Start | A Sheets date and time value. |
| D | End | A Sheets date and time strictly later than the start. |
| E | Description | Blank clears the description on update. |
| F | Color | Optional [event color ID](https://developers.google.com/apps-script/reference/calendar/event-color) from 1 to 11. Blank preserves an existing color or uses the calendar default on creation. |

Both directions support ordinary timed events. Recurring series and instances,
all-day events and special types such as birthdays and focus time are skipped.

## Choose a direction

### Export Calendar Events to Sheet

Export reads all result pages and appends unseen IDs below the last populated
row. It preserves drafts, formulas, notes in other columns and rows absent from
the results. Empty results leave the sheet unchanged. Titles and descriptions
starting with `=` are written as text.

Identical matches count as skipped. If an ID is ambiguous or values differ, export
leaves the existing rows alone. Compare the reported fields with Calendar **before
importing**. Copy the desired Calendar values to the sheet or keep the sheet values
if you intend to apply them to Calendar. Resolve duplicate IDs manually.

### Import Data from Sheet to Calendar

Import ignores empty rows, skips invalid rows and skips every occurrence of a
duplicate ID. A new event gets its ID saved immediately in the source row.
A later import uses that ID to update the same event. Import patches the title,
start, end, description and any supplied color. It leaves attendees, reminders,
location and other unmanaged fields out of the request.

A failed lookup or update keeps the ID intact. The script never recreates a missing
event from a populated ID. **Clearing an ID can create a duplicate.**

### Read the result

Each run shows one summary. Import counts created and updated events. Export
counts appended rows. Skipped items may include unchanged matches, unsupported
events or conflicts. Failed items need attention. A stopped run can include
earlier successful writes. Check **Apps Script → Executions** for the full log,
including details beyond the first ten messages.

| Problem | What to do |
| --- | --- |
| ID save failed | The event counts as created. Restore the reported ID in the indicated row before importing again. |
| Missing response ID or interrupted insert | Check Calendar for the event first. Export to a clean tab to recover its exact ID before retrying. |
| Missing event or access denied | Check the calendar ID, event ID and account permissions. Keep the original ID while investigating. |
| Menu missing or function not found | Save the bound script, reload the spreadsheet and select the configured tab. Check for older copies of `onOpen`. |
| Calendar is not defined | Add the advanced Calendar service with the identifier `Calendar`. |
| Date or duration error | Check the reported row number, column mapping, underlying date values and times, including the day for overnight events. |
| Spreadsheet locked | Let the other operation finish and check its results before retrying. |

## Upgrade an existing sheet

1. Back up the sheet, bound script and `SYNC_CONFIG`. Keep the same calendar for
   rows that already have IDs. Test the new version on disposable data first.
2. Replace the old script with [main.js](main.js), restore the settings, confirm
   the advanced service is enabled, save and reload. Review any permission changes.
3. Older versions may have stored truncated iCalUIDs. To reconcile them, point
   `sheetName` at a new empty tab with headers, select it and export the relevant
   date range. Verify matches manually before copying exact API IDs back. Restore
   the original tab setting and select that tab. There is no automatic migration.

## Verify the installation

Use the private test calendar and an empty test tab. Choose dates inside the window.

1. Enter a title, start and end in B2–D2. Import twice. Expect one creation with
   an ID in A2, then one update with the same ID and one event in Calendar.
2. Create a second ordinary timed event in Calendar titled `=1+1`. Export twice.
   Expect one appended row, then no new rows. The title should display as `=1+1`.
   In a spare cell, `=ISFORMULA(B3)` should return `FALSE`.
3. Change the second title in Calendar and export again. Confirm a conflict is
   reported and the sheet title stays unchanged. Reconcile the title before import.
4. Add a valid timed row with an invented, unused ID such as `deadbeef12345`.
   Import and confirm the summary identifies that row, its ID remains intact
   and no replacement event appears. Check the execution log for details.

### Sample Spreadsheet

See the [sample spreadsheet](https://docs.google.com/spreadsheets/d/1SO8Ealz15EUsJdb51sZYLiMsokyFSk0OQNZXXusKyvU/edit?usp=sharing) for the layout. Use a private copy and check its IDs before importing.

## Local tests

From the repository root, run the following command with Node.js 22 or later.

```sh
node --test
```

The tests run offline without Google credentials or package installation. They load
`main.js` as a standalone script and invoke both sync actions registered by the
menu. In-memory Google services simulate calendar events and sheet columns A–F.
Only copy `main.js` into Apps Script.

For development, edit [src/main.ts](src/main.ts) and follow the
[TypeScript workflow](docs/typescript.md) to regenerate `main.js`.
Run the [build and compatibility checks](docs/build.md) before merging.

## Branch naming

Use `code/issue-number-short-description` in lowercase with hyphens between words.
For example, [STAB-01 — Establish automated testing foundation (#2)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/issues/2)
uses `stab-01/2-automated-testing-foundation`.

Link to the issue in documentation and use the `#2` format in commit messages
and pull requests. Use `Closes #2` in the pull request description when it resolves the issue.

## Google API references

The [bound script](https://developers.google.com/apps-script/guides/bound) adds a [custom menu](https://developers.google.com/apps-script/guides/menus) when an editor opens the spreadsheet. Save the script and reload the sheet to refresh the menu. No deployment is required.

| Action | Google documentation |
| --- | --- |
| Import a row with a blank ID | [Create an event](https://developers.google.com/calendar/api/v3/reference/events/insert) |
| Import a row with an existing ID | [Look up the event](https://developers.google.com/calendar/api/v3/reference/events/get) and [patch its managed fields](https://developers.google.com/calendar/api/v3/reference/events/patch) |
| Export events that overlap the date window | [List events and follow page tokens](https://developers.google.com/calendar/api/v3/reference/events/list) |
| Check values for the color column | [Calendar event color IDs](https://developers.google.com/calendar/api/v3/reference/colors/get) |
| Investigate skipped rows or failed writes | [Apps Script execution logs](https://developers.google.com/apps-script/guides/logging) |

## Further reading

- [Syncing a Spreadsheet with Google Calendar using Google Scripts to be (or at least try) more productive ](https://dev.to/sarahcssiqueira/syncing-a-spreadsheet-with-google-calendar-using-google-scripts-to-be-or-at-least-try-more-productive-18cc)
- [G Suite Pro Tips](https://workspace.google.com/blog/productivity-collaboration/g-suite-pro-tip-how-to-automatically-add-a-schedule-from-google-sheets-into-calendar)
- [Google Sheets - Use Apps Script to Create Google Calendar Events Automatically](https://www.youtube.com/watch?v=FxxPq2wXcK4)

## License

This project is licensed under the [MIT](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/blob/master/LICENSE) license.
