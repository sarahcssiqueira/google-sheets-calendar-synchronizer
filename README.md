# Google Sheets & Google Calendar Synchronizer

[![Project Status: WIP – Initial development is in progress, but there has not yet been a stable, usable release suitable for the public.](https://www.repostatus.org/badges/latest/wip.svg)](https://www.repostatus.org/#wip)
[![Release Version](https://img.shields.io/github/release/sarahcssiqueira/google-sheets-calendar-synchronizer.svg)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases/latest)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Support Level](https://img.shields.io/badge/support-may_take_time-yellow.svg)](#support-level)

[Google Sheets](https://www.google.com/sheets/about/) & [Google Calendar](https://workspace.google.com/products/calendar/) Synchronizer helps us to enhance our productivity connecting these two amazing Google tools.

## Requirements

- Google Account
- Some JavaScript Knowledge
- Google Spreadsheets and Google Calendar familiarity

## Usage

- Log in to your Google Account;
- Create a Spreadsheet;
- Go to the tab Extensions > Apps Script menu;

![Google Scripts editor](screenshots/access-google-script-editor.png)

- In the Google App Scripts editor copy and paste the code in the [main.js](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/blob/master/main.js) file of this repository;
- Enable the advanced Calendar service in Apps Script for both import and export.
- Edit `SYNC_CONFIG` at the top of the script before running either action.

### Synchronization settings

Set `calendarId` to an accessible calendar ID and `sheetName` to the exact tab name.
Select that tab before using the menu. Both actions stop if the active tab differs
or the settings are invalid.

Set `timeZone` to an IANA name such as `America/Sao_Paulo`. Export uses local
midnight on `startDate` (inclusive) through midnight on `endDate` (exclusive).
For all of 2026, use `2026-01-01` and `2027-01-01`. Import reads all data rows
after the header regardless of the export window.

By default A–F contain event ID, title, start, end, description and color.
To reorder fields, use each index from 0 (A) to 5 (F) once in `columns`.
Both actions leave columns G onward untouched.

### Safe export

Export appends unseen Calendar IDs in A–F below the last populated row, including
rows with formulas or notes in other columns. Leave row 1 for headers. Repeated
exports skip identical matches. If an ID is ambiguous or the values differ,
check the execution log and reconcile the differences before importing.
Export never changes existing rows, including drafts and events outside the window.
Titles and descriptions beginning with `=` are stored as literal text.

### Import validation

Each nonempty row needs a title and two date cells with the end later than the
start. Description and color are optional. For color, use a
[Calendar event color ID](https://developers.google.com/apps-script/reference/calendar/event-color)
from 1 to 11. Leave the ID blank for a new event. An existing ID must appear
only once and have no surrounding whitespace.

Import skips all rows sharing a duplicate ID, even the first occurrence. Check
the Apps Script execution log for each invalid row number and field. Empty rows
are ignored and valid rows continue to sync.

### Supported edits

Both directions skip all-day events, recurring series and instances, and special
event types such as birthdays, out-of-office entries and focus time. The execution
log identifies skipped events. Only ordinary timed events are supported.

When updating an event, import patches the title, start, end and description.
An empty description clears the existing description. A blank color preserves
the current color on update and uses the calendar default on creation. Supplying
a color ID sets that color. The patch omits attendees, location, reminders and
other fields outside the sheet.

### Saving new event IDs

Only one import can read and update the spreadsheet at a time. When a row has
no ID, the import creates an event and immediately saves its Calendar ID in
that row's ID cell (column A by default). The next import updates that event.

Check the Apps Script execution log after a failure. If Calendar created the
event but Sheets could not save its ID, copy the logged ID into the indicated
row before importing again. If the response lacked an ID or the run stopped
unexpectedly, check Calendar first to avoid creating a duplicate.

### Failed updates

A populated event ID only permits an update. If Calendar rejects it, the import
keeps the ID, logs the row number, ID and error in Apps Script, and continues
with the next row. Check the calendar, event ID and permissions before running
the import again. Clearing the ID requests a new event and can create a duplicate.

### Calendar event IDs

Keep the exact Calendar API `id` exported to the sheet. Import checks each populated
ID before updating it. Recurring series and instances are skipped in both directions.
If an old sheet contains truncated iCalUIDs, review the row errors in the Apps Script
execution log. Export to a separate tab and verify each match before copying its API
ID back. Clearing an ID requests creation of a new event.

### Sample Spreadsheet

That's a sample of a [spreadsheet already correctly formatted](https://docs.google.com/spreadsheets/d/1SO8Ealz15EUsJdb51sZYLiMsokyFSk0OQNZXXusKyvU/edit?usp=sharing) to work with the following script.

## Local tests

From the repository root, run the following command with Node.js 22 or later.

```sh
node --test
```

The tests run offline without Google credentials or package installation. They load
`main.js` as a standalone script and invoke both sync actions registered by the
menu. In-memory Google services simulate calendar events and sheet columns A–F.
Only copy `main.js` into Apps Script.

## Branch naming

Use `code/issue-number-short-description` in lowercase with hyphens between words.
For example, [STAB-01 — Establish automated testing foundation (#2)](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/issues/2)
uses `stab-01/2-automated-testing-foundation`.

Link to the issue in documentation and use the `#2` format in commit messages
and pull requests. Use `Closes #2` in the pull request description when it resolves the issue.

## References

- [Syncing a Spreadsheet with Google Calendar using Google Scripts to be (or at least try) more productive ](https://dev.to/sarahcssiqueira/syncing-a-spreadsheet-with-google-calendar-using-google-scripts-to-be-or-at-least-try-more-productive-18cc)
- [G Suite Pro Tips](https://workspace.google.com/blog/productivity-collaboration/g-suite-pro-tip-how-to-automatically-add-a-schedule-from-google-sheets-into-calendar)
- [Class Calendar](<https://developers.google.com/apps-script/reference/calendar/calendar?hl=pt-br#createAllDayEvent(String,Date,Object)>)
- [Google Sheets - Use Apps Script to Create Google Calendar Events Automatically](https://www.youtube.com/watch?v=FxxPq2wXcK4)
- [Custom Colors](https://developers.google.com/apps-script/reference/calendar/event-color?hl=pt-br)
- [Custom Menus](https://developers.google.com/apps-script/guides/menus?hl=pt-br)

## License

This project is licensed under the [MIT](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/blob/master/LICENSE) license.
