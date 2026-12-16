# Google Sheets & Google Calendar Synchronizer

[![Latest release](https://img.shields.io/github/v/release/sarahcssiqueira/google-sheets-calendar-synchronizer?logo=github&color=8b5cf6)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases)
[![CI on master](https://img.shields.io/github/actions/workflow/status/sarahcssiqueira/google-sheets-calendar-synchronizer/ci.yml?branch=master&logo=githubactions&logoColor=white&label=CI)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/actions/workflows/ci.yml)
[![License: GPL-3.0-or-later](https://img.shields.io/badge/License-GPL--3.0--or--later-f472b6)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/sarahcssiqueira/google-sheets-calendar-synchronizer?style=social)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/stargazers)
[![GitHub forks](https://img.shields.io/github/forks/sarahcssiqueira/google-sheets-calendar-synchronizer?style=social)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/forks)

![TypeScript](https://img.shields.io/badge/TypeScript-3178C6?logo=typescript&logoColor=white)
![Google Sheets](https://img.shields.io/badge/Google%20Sheets-34A853?logo=googlesheets&logoColor=white)
![Google Calendar](https://img.shields.io/badge/Google%20Calendar-4285F4?logo=googlecalendar&logoColor=white)
![Google Apps Script](https://img.shields.io/badge/Apps%20Script-FBBC04?logo=googleappsscript&logoColor=white)

Create and update Google Calendar events in bulk from Google Sheets, or bring
events from Calendar into a spreadsheet for review.

![Six events ready to import from Google Sheets, with blank Event ID cells and a color for each event](screenshots/event-template.png)

## Features

Use the **Sync Data with Calendar** menu in Google Sheets to:

- **Import to Calendar** from selected rows or an entire tab.
- **Export to Sheets** for a date range. Export appends new events and reports
  differences without overwriting existing rows.
- **Set up a tab** with a ready-to-use template and choose a calendar, time zone
  and export dates in the sidebar.
- **Review results** after each run and optionally track the last sync per row.

## Before you sync

Each run is manual and connects one tab to one calendar. Deleting a row does
not delete the event. Only ordinary timed events are supported. All-day events,
recurring events and special event types are skipped.

**Review rows before importing.** Sheet values can overwrite changes made in
Calendar. A full import includes hidden rows and dates outside the export window.
Start with [one selected row](#create-your-first-event).

## Install in a disposable spreadsheet first

Open [GitHub Releases](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases),
choose a version (including a pre-release if you want the beta) and download
**main.js** under **Assets**. The file includes the sidebar. Skip the source
archives. You don't need Node.js, npm, clasp or the Apps Script **Deploy** button.

1. Create a private test calendar in Google Calendar. Use an account that can
   read and edit events. Leave guests off test events.
2. Create a Google spreadsheet you can edit. Check its time zone under
   **File → Settings** so displayed times match your intent.
3. From that spreadsheet, open **Extensions → Apps Script**. Open the downloaded
   `main.js` in a text editor. Copy its entire contents, replace the starter code
   in Apps Script and save the project.
4. In the editor, click **+** next to **Services**. Select **Google Calendar API**,
   version **v3**, keep the identifier `Calendar` and click **Add**. If you attached a
   standard Google Cloud project, also enable **Google Calendar API** in that project.
   The default project handles this automatically. See Google's
   [advanced services guide](https://developers.google.com/apps-script/guides/services/advanced).
5. Reload the spreadsheet. Under **Sync Data with Calendar**, choose
   **Create event template**. The script creates a fresh tab with headers,
   date and ID formats and a color dropdown. Existing tabs stay intact.
   Review the [authorization request](https://developers.google.com/apps-script/guides/services/authorization)
   for spreadsheet and calendar access. Use the intended account. If authorization
   interrupts the run, check the sheet and calendar before repeating it.
6. Before entering data, open **Sync settings**, select the test calendar
   by name and ID, check the time zone and date range, then click **Save**.

![Opening the bound Apps Script editor](screenshots/access-google-script-editor.png)

<details>
<summary>See the Sync settings sidebar</summary>

<img src="screenshots/sync-settings.png" width="320" alt="Sync settings for the Events tab with the demo calendar, São Paulo time zone and a custom January 2027 export window">

</details>

## Create your first event

On the new template tab, leave **A2 (Event ID) empty**. Enter a title in B2
and dates with times in C2 and D2. For example, use tomorrow's date in both
cells with a start time of 10:00 and an end time of 11:00.

1. Select **B2:D2** and choose **Sync Data with Calendar → Import selected rows to Calendar**.
2. Check that the event appears on your test calendar and that A2 now contains
   its Calendar ID. If A2 is still empty, [check the result](#read-the-result)
   before retrying.
3. Change the title in B2, select **B2:D2** and repeat the same command.
   Confirm that the original event changed and A2 still contains the same ID.

**Keep the generated ID.** A row number is not a Calendar ID. Clearing an
existing ID tells the next import to create another event.

## Configuration and permissions

### Shared tab settings

All editors share the saved calendar ID, export window, time zone and status
option for a tab. The script uses [document properties](https://developers.google.com/apps-script/reference/properties/properties-service)
keyed by tab ID, so renaming a configured tab preserves its settings. Reopen the
sidebar after switching tabs or after another editor changes the settings.

Each person running the script needs edit access to the spreadsheet and their
own Calendar permissions. Calendar read access is enough to export events to
the sheet. Importing requires writer or owner access to the calendar.

**Check sharing before exporting.** Anyone who can read the spreadsheet can
see exported titles and descriptions, even without access to the calendar.

**Save** changes defaults. **Cancel** discards unsaved changes. **Reset shared
settings** removes only this tab's preferences. Manual defaults apply again
on the configured tab. To prevent redirecting existing events, connecting a
different calendar requires an empty A–F data area. Use a new template for
another calendar. Reset is blocked if it could redirect existing rows.

### Manual configuration

Existing installations can keep using `SYNC_CONFIG`. Set the fields below in
your Apps Script copy. On the named tab enter the six headers in row 1 and
format the ID column as plain text and the start and end as date times.
Saved sidebar settings take precedence. The column mapping remains global.

| Setting | Value |
| --- | --- |
| `calendarId` | The exact ID from Calendar settings. Replace `YOUR CALENDAR ID`. |
| `sheetName` | The active tab name, for example `Events`. The spreadsheet file title is separate. |
| `timeZone` | An IANA name such as `America/Sao_Paulo`. The script leaves spreadsheet settings unchanged. |
| `startDate`, `endDate` | Export window in `YYYY-MM-DD`. Start midnight is inclusive and end midnight exclusive in the configured zone. For all of 2026 use `2026-01-01` and `2027-01-01`. |
| `columns` | Keep the default mapping below or assign each index 0–5 exactly once. |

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

<img src="screenshots/sync-menu.png" width="390" alt="Sync Data with Calendar menu with options to export, import all rows or import selected rows">

### Export Calendar Events to Sheet

The menu action uses the saved window. For a one-time window, open **Sync
settings** and choose **This week** (Monday through Sunday), **Next month**,
**Next 30 days** (including today) or custom dates. Both sidebar dates are
inclusive in the selected time zone. **Export once** uses the confirmed dates
without saving them. Save calendar or time zone changes before exporting.

<details>
<summary>Example of a week to export from Google Calendar</summary>

![Google Calendar week view with six color-coded events from Monday the 14th through Saturday the 19th](screenshots/calendar-week.png)

To include every event shown here, choose the 14th as **From** and the 19th
as **Through (inclusive)** in the sidebar.

</details>

Export reads all result pages and appends unseen IDs below the last populated
row. It preserves drafts, formulas, notes in other columns and rows absent from
the results. Empty results leave the sheet unchanged. Titles and descriptions
starting with `=` are written as text.

Identical matches count as skipped. If an ID is ambiguous or values differ, export
leaves the existing rows alone. Compare the reported fields with Calendar **before
importing**. Copy the desired Calendar values to the sheet or keep the sheet values
if you intend to apply them to Calendar. Resolve duplicate IDs manually.

### Import Data from Sheet to Calendar

**Import Data from Sheet to Calendar** processes all populated rows below the
header, including hidden rows and events outside the export window. Only the
optional status feature writes outside A–F.

Import ignores empty rows, skips invalid rows and skips every occurrence of a
duplicate ID. A new event gets its ID saved immediately in the source row.
A later import uses that ID to update the same event. Import patches the title,
start, end, description and any supplied color. It leaves attendees, reminders,
location and other unmanaged fields out of the request.

A failed lookup or update keeps the ID intact. The script never recreates a missing
event from a populated ID. **Clearing an ID can create a duplicate.**

### Import selected rows to Calendar

Select any cells in the event rows and use **Import selected rows to Calendar**.
Overlapping selections count once. The header, manually hidden rows and rows
hidden by ordinary filters are excluded. **Exit filter views before importing**
because [Apps Script cannot detect rows hidden by a filter view](https://developers.google.com/apps-script/reference/spreadsheet/sheet#isRowHiddenByFilter(Integer)).
Duplicate IDs are checked across the whole tab. An empty selection never
triggers a full import.

### Optional row history

Enable **Show last sync per row** in **Sync settings**. The script adds a
column after the last used column, beyond A–F, for each row's most recent
outcome and UTC timestamp. Include this column when sorting. The history
does not track live edits. Disabling the option leaves previous entries intact.

### Read the result

Each run shows one summary. Import counts created and updated events. Export
counts appended rows. Skipped items may include unchanged matches, unsupported
events or conflicts. Failed items need attention. A stopped run can include
earlier successful writes. Check **Apps Script → Executions** for the full log,
including details beyond the first ten messages.

For example, importing six rows with blank IDs creates six events. Importing
those rows again with their saved IDs updates the same six events.

| First import | Repeat import |
| --- | --- |
| <img src="screenshots/import-created.png" width="351" alt="Six events created, none updated, skipped or failed"> | <img src="screenshots/import-updated.png" width="256" alt="Six events updated, none created, skipped or failed"> |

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
2. Download `main.js` from the [release assets](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases).
   Replace the old script with its contents, restore the settings, confirm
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

For development, edit the sources in [src/](src/) and follow the
[TypeScript workflow](docs/typescript.md) to regenerate `main.js`.
Run the [build and compatibility checks](docs/build.md) before merging.

## Release process

See the [maintainer guide](docs/releases.md) for version tags, automatic
changelog generation and publishing the standalone script.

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

### Project posts on DEV

- [Syncing a Spreadsheet with Google Calendar using Google Scripts to be (or at least try) more productive](https://dev.to/sarahcssiqueira/syncing-a-spreadsheet-with-google-calendar-using-google-scripts-to-be-or-at-least-try-more-productive-18cc)
- **Coming soon** — A follow-up post about the synchronizer.

### Other tutorials

- [G Suite Pro Tips](https://workspace.google.com/blog/productivity-collaboration/g-suite-pro-tip-how-to-automatically-add-a-schedule-from-google-sheets-into-calendar)
- [Google Sheets - Use Apps Script to Create Google Calendar Events Automatically](https://www.youtube.com/watch?v=FxxPq2wXcK4)

## License

Copyright (C) 2023–2026 Sarah Siqueira.

Google Sheets & Google Calendar Synchronizer is free software. You may redistribute
and modify it under the [GNU General Public License](LICENSE) as published by
the Free Software Foundation, either version 3 of the License or, at your option,
any later version (`GPL-3.0-or-later`). It comes without warranty.

Commercial use and resale are allowed. If you distribute a modified version,
keep the required notices, identify your changes and their dates, and license
the covered work under the GPL. When distributing compiled code, provide
corresponding source under the terms of the license.

Each release links to the matching TypeScript, sidebar, build scripts and
[build instructions](docs/build.md). The standalone `main.js` includes the
license text. Copies previously distributed under MIT retain their MIT permissions.

---

⭐ If this project saves you time, consider [giving it a star](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer)!
