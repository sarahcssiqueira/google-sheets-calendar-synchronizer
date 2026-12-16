/*!
 * Google Sheets & Google Calendar Synchronizer
 * Copyright (C) 2023–2026 Sarah Siqueira
 * SPDX-License-Identifier: GPL-3.0-or-later
 * You may redistribute and modify this program under GNU GPL version 3 or later.
 * This program comes without warranty. See the full license at the end of this file.
 * Source and build instructions for each release:
 * https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases
 */
"use strict";
/** Generated from src/. Edit SYNC_CONFIG here only in your Apps Script copy.
 * The export window ends at midnight on endDate, exclusive.
 * @preserve
 */
const SYNC_CONFIG = {
  calendarId: "YOUR CALENDAR ID",
  sheetName: "Sheet1",
  timeZone: "America/Sao_Paulo",
  columns: { id: 0, title: 1, start: 2, end: 3, description: 4, color: 5 },
  startDate: "2026-01-01",
  endDate: "2027-01-01"
};
/**
 * Validates the active sheet and calendar and parses the export dates in the configured time zone.
 * @see https://developers.google.com/apps-script/reference/utilities/utilities
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
 * @preserve
 */
function syncContext_(write = false, range) {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (range) checkPanel_(range, sheet);
  const saved = readSettings_(sheet);
  const { calendarId, timeZone, startDate, endDate } = saved ?? SYNC_CONFIG;
  const { sheetName, columns } = SYNC_CONFIG;
  if (!saved && (!sheetName.trim() || sheet.getName() !== sheetName)) {
    throw new Error("Open Sync settings for this tab or select the configured sheet: " + sheetName);
  }
  if (!calendarId || /\s/.test(calendarId)) {
    throw new Error("Choose a calendar in Sync settings or set calendarId in SYNC_CONFIG.");
  }
  validateColumns_(columns);
  const { from, to } = range ? validateWindow_(range.startDate, shiftDay_(range.endDate, 1), timeZone) : validateWindow_(startDate, endDate, timeZone);
  if (saved) assertCalendarAccess_(calendarId, write);
  else if (!CalendarApp.getCalendarById(calendarId)) throw new Error("Calendar unavailable: " + calendarId);
  return { sheet, calendarId, timeZone, columns, from, to, saved };
}
function validateColumns_(columns) {
  const fields = ["id", "title", "start", "end", "description", "color"];
  if (!columns || Object.keys(columns).length !== 6 || !fields.every((field) => Number.isInteger(columns[field]) && columns[field] >= 0 && columns[field] < 6) || new Set(Object.values(columns)).size !== 6) {
    throw new Error("Map each field to a unique column from A to F (0–5).");
  }
}
function validateWindow_(startDate, endDate, timeZone) {
  if (typeof timeZone !== "string" || !timeZone.trim()) {
    throw new Error("Set timeZone in SYNC_CONFIG.");
  }
  new Intl.DateTimeFormat("en", { timeZone });
  function boundary(value) {
    const pattern = "yyyy-MM-dd";
    if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
      throw new Error("Use YYYY-MM-DD for export dates.");
    }
    const date = Utilities.parseDate(value, timeZone, pattern);
    if (Utilities.formatDate(date, timeZone, pattern) !== value) {
      throw new Error("Invalid export date: " + value);
    }
    return date;
  }
  const from = boundary(startDate);
  const to = boundary(endDate);
  if (!(from < to)) throw new Error("endDate must be after startDate.");
  return { from, to };
}
/**
 * Treats empty cells and whitespace-only values as blank.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function isBlankCell_(value) {
  return value == null || String(value).trim() === "";
}
/**
 * Checks that a sheet value is a Date with a finite timestamp.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function isValidDate_(value) {
  return value instanceof Date && Number.isFinite(value.getTime());
}
/**
 * Runs a sync action and shows its summary after any document lock has been released.
 * @see https://developers.google.com/apps-script/reference/base/ui
 * @see https://developers.google.com/apps-script/reference/lock/lock
 * @preserve
 */
function runSync_(operation, sync, alert = true) {
  const result = {
    created: 0,
    updated: 0,
    exported: 0,
    skipped: 0,
    failed: 0,
    recovery: [],
    details: []
  };
  try {
    sync(result);
  } catch (cause) {
    const error = cause;
    console.error(error.stack || String(error));
    result.stopped = error.message || String(error);
  }
  const message = syncMessage_(operation, result);
  if (alert) SpreadsheetApp.getUi().alert(message);
  return message;
}
/**
 * Formats the alert with recovery instructions before other row details.
 * @see https://developers.google.com/apps-script/reference/base/ui
 * @preserve
 */
function syncMessage_(operation, result) {
  const { created, updated, exported, skipped, failed, recovery, details, stopped } = result;
  const completed = created + updated + exported;
  let status = "Complete";
  if (stopped) status = "Stopped";
  else if (failed || recovery.length) status = completed ? "Partial failure" : "Failed";
  else if (details.length) status = "Review skipped items";
  else if (!completed && !skipped) status = "Nothing to process";
  const lines = [
    operation + " — " + status,
    operation === "Import" ? "Created: " + created + " | Updated: " + updated : "Exported: " + exported,
    "Skipped: " + skipped + " | Failed: " + failed
  ];
  if (stopped) lines.push(stopped);
  if (recovery.length) {
    lines.push("ID saves failed: " + recovery.length + ". Restore these IDs before importing again.");
  }
  const messages = recovery.concat(details);
  lines.push(...messages.slice(0, 10));
  if (messages.length > 10) {
    lines.push(messages.length - 10 + " more. See Apps Script execution logs for all details.");
  }
  return lines.join("\n");
}
/**
 * Routes older menu entries to the current import callback until the spreadsheet reloads.
 * @see https://developers.google.com/apps-script/guides/menus
 * @preserve
 */
function importFromSheetMenu() {
  createorUpdateEvents();
}
/**
 * Counts a failed or skipped item and logs diagnostic details separately from the alert.
 * @see https://developers.google.com/apps-script/guides/logging
 * @preserve
 */
function recordIssue_(result, outcome, message, diagnostic = message) {
  result[outcome]++;
  result.details.push(message);
  console.error(diagnostic);
}
/**
 * Creates or updates events in the configured calendar from spreadsheet rows.
 * @see https://developers.google.com/calendar/api/v3/reference/events/insert
 * @see https://developers.google.com/calendar/api/v3/reference/events/patch
 * @preserve
 */
function createorUpdateEvents() {
  runSync_("Import", (result) => withDocumentLock_(() => importRows_(result)));
}
/**
 * Serializes sync operations on this spreadsheet and flushes pending writes before releasing the lock.
 * @see https://developers.google.com/apps-script/reference/lock/lock
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
 * @preserve
 */
function withDocumentLock_(operation) {
  const lock = LockService.getDocumentLock();
  if (!lock || !lock.tryLock(5e3)) {
    throw new Error("Cannot lock this spreadsheet. Another sync may already be running.");
  }
  try {
    operation();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}
/**
 * Creates an event and records its ID for recovery if the sheet write fails.
 * @see https://developers.google.com/calendar/api/v3/reference/events/insert
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
 * @preserve
 */
function insertAndSaveId_(event, calendarId, sheet, rowNumber, idColumn, result) {
  let created;
  try {
    created = Calendar.Events.insert(event, calendarId);
  } catch (error) {
    recordIssue_(
      result,
      "failed",
      "Row " + rowNumber + ": insert failed. Check Calendar before retrying.",
      "Row " + rowNumber + ": insert failed. " + error.message
    );
    return "Failed";
  }
  if (!created || typeof created.id !== "string" || !created.id.trim()) {
    recordIssue_(result, "failed", "Row " + rowNumber + ": Calendar returned no valid ID. Check Calendar before importing again.");
    return "Failed";
  }
  result.created++;
  try {
    sheet.getRange(rowNumber, idColumn).setValue(created.id);
    SpreadsheetApp.flush();
    return "Created";
  } catch (error) {
    result.recovery.push("Row " + rowNumber + ": " + created.id);
    console.error("Row " + rowNumber + ": created event " + created.id + ", but ID write-back failed. Restore the ID before importing again. " + error.message);
    return "Failed";
  }
}
/**
 * Validates rows in columns A–F and skips every occurrence of a duplicate event ID.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @see https://developers.google.com/calendar/api/v3/reference/events
 * @preserve
 */
function importRows_(result, selectedOnly = false) {
  const { sheet, calendarId, timeZone, columns, saved } = syncContext_(true);
  const selection = selectedOnly ? selectedRows_(sheet) : null;
  if (selection && !selection.size) throw new Error("Select visible event rows below the header.");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const events = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const idCounts = /* @__PURE__ */ new Map();
  for (const shift of events) {
    const id = String(shift[columns.id] ?? "").trim();
    if (id) idCounts.set(id, (idCounts.get(id) || 0) + 1);
  }
  const status = saved?.showStatus ? statusWriter_(sheet, (message) => result.details.push(message)) : null;
  for (const [index, shift] of events.entries()) {
    if (shift.every(isBlankCell_)) continue;
    const rowNumber = index + 2;
    if (selection && !selection.has(rowNumber)) continue;
    const eventID = String(shift[columns.id] ?? "");
    const title = shift[columns.title];
    const startTime = shift[columns.start];
    const endTime = shift[columns.end];
    const color = shift[columns.color];
    const errors = [];
    if (eventID !== eventID.trim()) errors.push("id contains surrounding whitespace");
    if ((idCounts.get(eventID.trim()) ?? 0) > 1) errors.push("duplicate id");
    if (isBlankCell_(title)) errors.push("title is required");
    const validStart = isValidDate_(startTime);
    const validEnd = isValidDate_(endTime);
    if (!validStart) errors.push("start must be a valid date");
    if (!validEnd) errors.push("end must be a valid date");
    if (validStart && validEnd && endTime <= startTime) {
      errors.push("end must be after start");
    }
    if (!isBlankCell_(color) && !/^(?:[1-9]|10|11)$/.test(String(color))) {
      errors.push("color must be an ID from 1 to 11");
    }
    if (errors.length || !validStart || !validEnd) {
      result.skipped++;
      result.details.push("Row " + rowNumber + ": " + errors.join(", "));
      status?.(rowNumber, "Skipped");
      for (const message of errors) console.error("Row " + rowNumber + ": " + message);
      continue;
    }
    const event = {
      summary: String(title),
      description: String(shift[columns.description] ?? ""),
      start: { dateTime: startTime.toISOString(), timeZone },
      end: { dateTime: endTime.toISOString(), timeZone }
    };
    if (!isBlankCell_(color)) event.colorId = String(color);
    const outcome = eventID ? updateEvent_(event, calendarId, eventID, rowNumber, result) : insertAndSaveId_(event, calendarId, sheet, rowNumber, columns.id + 1, result);
    status?.(rowNumber, outcome);
  }
}
/**
 * Patches only managed fields and preserves the row ID if the update fails.
 * @see https://developers.google.com/calendar/api/v3/reference/events/patch
 * @preserve
 */
function updateEvent_(event, calendarId, eventID, rowNumber, result) {
  try {
    const reason = checkUpdateTarget_(calendarId, eventID);
    if (reason) {
      recordIssue_(result, "skipped", "Row " + rowNumber + " (ID " + eventID + "): skipped " + reason);
      return "Skipped";
    }
    Calendar.Events.patch(event, calendarId, eventID);
    result.updated++;
    return "Updated";
  } catch (cause) {
    const error = cause;
    const message = String(error?.message || error);
    const code = Number(error?.details?.code || error?.code);
    let reason = "update failed";
    if (code === 404 || code === 410 || /not found|gone|deleted/i.test(message)) {
      reason = "event not found";
    } else if (code === 401 || code === 403 || /forbidden|permission|access denied|unauthorized/i.test(message)) {
      reason = "access denied";
    }
    const detail = "Row " + rowNumber + " (ID " + eventID + "): " + reason;
    recordIssue_(result, "failed", detail + ". Check the ID and calendar access.", detail + " — " + message);
    return "Failed";
  }
}
/**
 * Returns a reason to skip the event, or an empty string for a supported timed event.
 * @see https://developers.google.com/calendar/api/v3/reference/events
 * @preserve
 */
function unsupportedReason_(event) {
  if (event.status === "cancelled") return "cancelled event";
  if (event.recurringEventId || event.originalStartTime || event.recurrence?.length) {
    return "recurring event";
  }
  if (event.eventType && event.eventType !== "default") return "event type " + event.eventType;
  if (event.start?.date || event.end?.date) return "all-day event";
  if (!event.start?.dateTime || !event.end?.dateTime) return "event without start or end time";
  return "";
}
/**
 * Verifies the exact Calendar API event ID before editing. An iCalUID cannot replace this ID.
 * @see https://developers.google.com/calendar/api/v3/reference/events/get
 * @see https://developers.google.com/calendar/api/v3/reference/events
 * @preserve
 */
function checkUpdateTarget_(calendarId, id) {
  const target = Calendar.Events.get(calendarId, id);
  if (!target || target.id !== id || target.status === "cancelled") {
    throw new Error("Unresolved event ID. Reconcile the row with Calendar.");
  }
  return unsupportedReason_(target);
}
/**
 * Appends unseen calendar events in the configured date range to columns A–F.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range#setValues(Object)
 * @preserve
 */
function exportCalendarEventsToSheet() {
  runSync_("Export", exportEvents_);
}
/**
 * Collects supported events from every result page before writing to the sheet.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @preserve
 */
function exportEvents_(result, range) {
  const { sheet, calendarId, columns, from, to, saved } = syncContext_(false, range);
  const query = {
    timeMin: from.toISOString(),
    timeMax: to.toISOString(),
    singleEvents: true,
    orderBy: "startTime"
  };
  const data = [];
  do {
    const page = Calendar.Events.list(calendarId, query);
    for (const event of page.items || []) {
      const reason = unsupportedReason_(event);
      if (reason) {
        const message = "Skipping " + reason + " (ID " + event.id + ")";
        result.skipped++;
        result.details.push(message);
        console.log(message);
        continue;
      }
      if (!event.id) throw new Error("Calendar returned an event without an ID.");
      const row = [];
      row[columns.id] = event.id;
      row[columns.title] = event.summary || "";
      row[columns.start] = new Date(event.start.dateTime);
      row[columns.end] = new Date(event.end.dateTime);
      row[columns.description] = event.description || "";
      row[columns.color] = event.colorId || "";
      data.push(row);
    }
    query.pageToken = page.nextPageToken;
  } while (query.pageToken);
  if (!data.length) return;
  try {
    withDocumentLock_(() => {
      if (range) checkPanel_(range, SpreadsheetApp.getActiveSheet());
      if (JSON.stringify(readSettings_(sheet)) !== JSON.stringify(saved)) {
        throw new Error("Sync settings changed during export. Try again.");
      }
      appendNewEvents_(sheet, columns, data, result, saved?.showStatus);
    });
    result.exported = result.pending || 0;
  } catch (error) {
    if (result.pending) {
      result.failed = result.pending;
      const message = "Could not confirm " + result.pending + " appended rows. Check the sheet before retrying.";
      result.details.unshift(message);
      console.error(message);
    }
    throw error;
  }
}
/**
 * Escapes leading equals signs and apostrophes so Sheets preserves the original text.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function literalCell_(value) {
  return typeof value === "string" && /^[=']/.test(value) ? "'" + value : value;
}
/**
 * Appends unique unseen IDs and reports differences without replacing existing rows.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function appendNewEvents_(sheet, columns, data, result, showStatus = false) {
  const lastRow = Math.max(1, sheet.getLastRow());
  const existing = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 6).getValues() : [];
  const byId = /* @__PURE__ */ new Map();
  existing.forEach((row, index) => {
    const id = String(row[columns.id] ?? "").trim();
    if (!id) return;
    const matches = byId.get(id) ?? [];
    matches.push(index + 2);
    byId.set(id, matches);
  });
  const counts = /* @__PURE__ */ new Map();
  for (const row of data) {
    const id = String(row[columns.id]);
    counts.set(id, (counts.get(id) || 0) + 1);
  }
  const status = showStatus ? statusWriter_(sheet, (message) => result.details.push(message)) : null;
  const pending = [];
  for (const row of data) {
    const id = String(row[columns.id]);
    const matches = byId.get(id) || [];
    if (status) for (const match of matches) status(match, "Skipped");
    if ((counts.get(id) ?? 0) > 1) {
      recordIssue_(result, "skipped", "Duplicate Calendar result for ID " + id + ". Check the event before exporting.");
    } else if (matches.length > 1) {
      recordIssue_(result, "skipped", "Rows " + matches.join(", ") + ": duplicate ID " + id + ". Resolve duplicate rows.");
    } else if (matches.length === 1) {
      const rowNumber = matches[0];
      const current = existing[rowNumber - 2];
      const differences = Object.keys(columns).filter((field) => {
        const index = columns[field];
        const value = current[index];
        const expected = row[index];
        return expected instanceof Date ? !isValidDate_(value) || value.getTime() !== expected.getTime() : String(value) !== String(expected);
      });
      if (differences.length) {
        recordIssue_(result, "skipped", "Row " + rowNumber + " (ID " + id + "): compare " + differences.join(", ") + " with Calendar before importing.");
      } else {
        result.skipped++;
      }
    } else {
      pending.push(row.map(literalCell_));
    }
  }
  if (!pending.length) return;
  result.pending = pending.length;
  const capacity = sheet.getMaxRows();
  const required = lastRow + pending.length;
  if (required > capacity) sheet.insertRowsAfter(capacity, required - capacity);
  sheet.getRange(lastRow + 1, 1, pending.length, 6).setValues(pending);
  if (status) pending.forEach((_, i) => status(lastRow + i + 1, "Exported"));
}
/**
 * Adds the synchronization menu when an editor opens the spreadsheet.
 * @see https://developers.google.com/apps-script/guides/menus
 * @preserve
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("Sync Data with Calendar").addItem("Export Calendar Events to Sheet", "exportCalendarEventsToSheet").addItem("Import Data from Sheet to Calendar", "createorUpdateEvents").addItem("Import selected rows to Calendar", "importSelectedRows").addSeparator().addItem("Sync settings", "showSyncSettings").addItem("Create event template", "createSyncTemplate").addSeparator().addSubMenu(
    ui.createMenu("About").addItem("Documentation", "showDocumentation")
  ).addToUi();
}
/**
 * Opens a dialog with a link to the project documentation.
 * @see https://developers.google.com/apps-script/guides/dialogs
 * @preserve
 */
function showDocumentation() {
  var htmlOutput = HtmlService.createHtmlOutput(
    '<p>For more info, visit <a href="https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer" target="_blank">this link</a>.'
  );
  var ui = SpreadsheetApp.getUi();
  ui.showModalDialog(htmlOutput, "Documentation");
}
/**
 * Calls the HTML service client API to close a dialog when run in the browser.
 * @see https://developers.google.com/apps-script/guides/html/reference/host
 * @preserve
 */
function closeDialog() {
  google.script.host.close();
}
/**
 * Import only selected visible rows, retaining duplicate checks across the tab.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range-list
 * @preserve
 */
function importSelectedRows() {
  runSync_("Import", (result) => withDocumentLock_(() => importRows_(result, true)));
}
class InvalidSettingsError extends Error {
}
/**
 * Scope shared settings to a tab even when its name changes.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#getSheetId()
 * @preserve
 */
function settingsKey_(sheet) {
  return "calendar-sync.tab." + sheet.getSheetId();
}
/**
 * Validate stored and incoming settings and discard fields outside the shared schema.
 * @see https://developers.google.com/apps-script/guides/properties
 * @preserve
 */
function checkedSettings_(value) {
  const { calendarId, timeZone, startDate, endDate, showStatus } = value;
  if (typeof calendarId !== "string" || !calendarId || /\s/.test(calendarId) || calendarId === "primary" || typeof showStatus !== "boolean") {
    throw new Error("Choose a specific calendar and a valid status option.");
  }
  validateWindow_(startDate, endDate, timeZone);
  return { calendarId, timeZone, startDate, endDate, showStatus };
}
/**
 * Fall back to manual setup only when the tab has no stored settings.
 * @see https://developers.google.com/apps-script/reference/properties/properties-service
 * @preserve
 */
function readSettings_(sheet) {
  const raw = PropertiesService.getDocumentProperties().getProperty(settingsKey_(sheet));
  if (raw === null) return null;
  try {
    return checkedSettings_(JSON.parse(raw));
  } catch {
    throw new InvalidSettingsError("Invalid saved settings. Back up the tab and reset its settings before syncing.");
  }
}
/**
 * A tab with event rows must stay bound to its existing calendar.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range#isBlank()
 * @preserve
 */
function hasSyncRows_(sheet) {
  const count = sheet.getLastRow() - 1;
  return count > 0 && !sheet.getRange(2, 1, count, 6).isBlank();
}
/**
 * Save settings shared by all editors after checking the current editor's access.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function saveSettings_(sheet, settings) {
  const next = checkedSettings_(settings);
  const manual = sheet.getName() === SYNC_CONFIG.sheetName ? SYNC_CONFIG.calendarId : null;
  const current = readSettings_(sheet)?.calendarId ?? manual;
  if (next.calendarId !== current && hasSyncRows_(sheet)) {
    throw new Error("Choose a new empty tab to connect a different calendar.");
  }
  assertCalendarAccess_(next.calendarId, false);
  PropertiesService.getDocumentProperties().setProperty(settingsKey_(sheet), JSON.stringify(next));
}
/**
 * Remove only the active tab's preferences when the fallback target is safe.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function resetSettings_(sheet) {
  if (hasSyncRows_(sheet)) {
    const saved = readSettings_(sheet);
    if (saved && saved.calendarId !== SYNC_CONFIG.calendarId) {
      throw new Error("Reset could redirect existing rows. Back up and clear the tab first.");
    }
  }
  PropertiesService.getDocumentProperties().deleteProperty(settingsKey_(sheet));
}
/**
 * Return readable calendars including hidden entries, retaining IDs for duplicate names.
 * @see https://developers.google.com/calendar/api/v3/reference/calendarList/list
 * @preserve
 */
function listCalendars_() {
  const calendars = [];
  let pageToken;
  do {
    const page = Calendar.CalendarList.list({ minAccessRole: "reader", showHidden: true, pageToken });
    for (const entry of page.items || []) {
      const { id, accessRole } = entry;
      if (id && accessRole && ["reader", "writer", "owner"].includes(accessRole)) {
        calendars.push({ id, name: entry.summaryOverride || entry.summary || id, accessRole });
      }
    }
    pageToken = page.nextPageToken;
  } while (pageToken);
  return calendars;
}
/**
 * Recheck the current editor's permissions before using a shared target.
 * @see https://developers.google.com/calendar/api/v3/reference/calendarList/get
 * @preserve
 */
function assertCalendarAccess_(id, write) {
  let entry;
  try {
    entry = Calendar.CalendarList.get(id);
  } catch {
    throw new Error("Cannot verify access to the selected calendar. Check permissions and Calendar v3.");
  }
  if (!entry || entry.id !== id || !["reader", "writer", "owner"].includes(entry.accessRole || "")) {
    throw new Error("Selected calendar is unavailable to this account.");
  }
  if (write && entry.accessRole === "reader") {
    throw new Error("This calendar is read-only. Import requires edit access.");
  }
}
/**
 * Creates a new tab using the configured A–F layout without modifying existing tabs.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet#insertSheet(String)
 * @see https://developers.google.com/apps-script/reference/spreadsheet/data-validation-builder
 * @preserve
 */
function createSyncTemplate() {
  const columns = SYNC_CONFIG.columns;
  validateColumns_(columns);
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const names = new Set(book.getSheets().map((sheet2) => sheet2.getName().toLowerCase()));
  let name = "Events";
  for (let n = 2; names.has(name.toLowerCase()); n++) name = "Events " + n;
  const sheet = book.insertSheet(name);
  const labels = {
    id: "Event ID",
    title: "Title",
    start: "Start",
    end: "End",
    description: "Description",
    color: "Color"
  };
  const headers = [];
  for (const field of Object.keys(labels)) headers[columns[field]] = labels[field];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.getRange(1, columns.id + 1).setNote(
    "Calendar assigns event IDs. Leave blank for new events. Clearing an existing ID can create a duplicate."
  );
  const cells = (column) => sheet.getRange(2, column + 1, sheet.getMaxRows() - 1, 1);
  cells(columns.id).setNumberFormat("@");
  for (const column of [columns.start, columns.end]) {
    cells(column).setNumberFormat("yyyy-mm-dd hh:mm");
    sheet.setColumnWidth(column + 1, 155);
  }
  const colors = Array.from({ length: 11 }, (_, i) => String(i + 1));
  cells(columns.color).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(colors, true).setAllowInvalid(false).build()
  );
  book.toast("Open Sync settings to choose a calendar for " + name + ".");
}
/**
 * Collects distinct selected rows below the header, excluding hidden and filtered rows.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#getActiveRangeList()
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#isRowHiddenByFilter(Integer)
 * @preserve
 */
function selectedRows_(sheet) {
  const rows = /* @__PURE__ */ new Set();
  const last = sheet.getLastRow();
  for (const range of sheet.getActiveRangeList()?.getRanges() ?? []) {
    const end = Math.min(last, range.getLastRow());
    for (let row = Math.max(2, range.getRow()); row <= end; row++) rows.add(row);
  }
  for (const row of rows) {
    if (sheet.isRowHiddenByUser(row) || sheet.isRowHiddenByFilter(row)) rows.delete(row);
  }
  return rows;
}
/**
 * Records historical outcomes in a dedicated column. Leaves manual edits and formulas alone.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#insertColumnAfter(Integer)
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range#getFormula()
 * @preserve
 */
function statusWriter_(sheet, warn = (message) => console.error(message)) {
  const label = "Last sync outcome (UTC)";
  const note = "Calendar sync history. Shows the last operation, not live Calendar state.";
  let column = 0;
  function findColumn() {
    const last = Math.max(6, sheet.getLastColumn());
    if (last > 6) {
      const headers = sheet.getRange(1, 7, 1, last - 6);
      const notes = headers.getNotes()[0];
      const index = headers.getValues()[0].findIndex((v, i) => v === label && notes[i] === note);
      if (index !== -1) return index + 7;
    }
    sheet.insertColumnAfter(last);
    sheet.getRange(1, last + 1).setValue(label).setNote(note);
    return last + 1;
  }
  return (row, outcome) => {
    if (column < 0) return;
    try {
      if (!column) column = findColumn();
      const cell = sheet.getRange(row, column);
      const current = cell.getValue();
      const previous = /^(Created|Updated|Skipped|Failed|Exported) · \d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/;
      if (cell.getFormula() || cell.isPartOfMerge() || current !== "" && !previous.test(String(current))) {
        warn("Row " + row + ": occupied sync history cell left unchanged.");
        return;
      }
      cell.setValue(outcome + " · " + (/* @__PURE__ */ new Date()).toISOString());
    } catch (error) {
      column = -1;
      console.error(error);
      warn("Sync history unavailable from row " + row + ". Check column permissions.");
    }
  };
}
/**
 * Open the embedded settings form without adding files to the bound script.
 * @see https://developers.google.com/apps-script/guides/dialogs
 * @preserve
 */
function showSyncSettings() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(`<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box }
  body { margin: 16px; color: #182b36; font: 14px/1.45 system-ui, sans-serif; overflow-wrap: anywhere }
  h1 { font-size: 18px; margin: 0 }
  h2 { font-size: 15px; border-top: 1px solid #d9e1e3; margin: 16px 0 6px; padding-top: 14px }
  p { font-size: 13px; color: #4a5c65; margin: 5px 0 10px }
  fieldset { border: 0; margin: 0; padding: 0; min-width: 0 }
  label { display: block; margin-top: 10px; font-weight: 600 }
  input, select, button { font: inherit; color: inherit; background: white; border: 1px solid #81939d; border-radius: 6px; padding: 8px; min-width: 0 }
  input:not([type=checkbox]), select { display: block; margin-top: 4px; width: 100% }
  input[type=checkbox] { accent-color: #096654; margin: 0 4px 0 0 }
  button { cursor: pointer; color: #096654; font-weight: 600 }
  button:disabled { opacity: .55; cursor: default }
  button:hover:enabled { background: #edf8f5 }
  :focus-visible { outline: 3px solid #2864ce; outline-offset: 2px }
  #save { background: #096654; color: white; border-color: #096654 }
  #save:hover:enabled { background: #054c40 }
  .actions { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-top: 16px }
  #message { white-space: pre-wrap; color: #096654; margin-top: 12px }
  #message.error { color: #a42424 }
  #reset, #cancel { border-color: transparent; padding-inline: 2px; font-size: 13px }
  #cancel { float: right }
</style>
</head>
<body>
<button id="cancel" type="button">Cancel</button>
<h1 id="sheet">Sync settings</h1>
<p>Saved settings apply to all editors of this tab.</p>
<form id="panel">
  <fieldset id="fields" disabled>
    <label for="calendar">Calendar</label>
    <select id="calendar" required aria-describedby="access"></select>
    <p id="access"></p>
    <label for="zone">Time zone</label>
    <input id="zone" required placeholder="America/Sao_Paulo">
    <label><input id="status" type="checkbox">Show last sync per row</label>
    <p>Records the last outcome and time in a separate column. This history does not track live changes.</p>
    <h2>Calendar to sheet</h2>
    <label for="preset">Date range</label>
    <select id="preset">
      <option value="">Custom dates</option>
      <option value="week">This week</option>
      <option value="month">Next month</option>
      <option value="30">Next 30 days</option>
    </select>
    <label for="start">From</label>
    <input id="start" type="date" required>
    <label for="end">Through (inclusive)</label>
    <input id="end" type="date" required>
    <p>Save sets these dates as defaults. Export once appends new events for these dates without changing defaults.</p>
    <div class="actions">
      <button id="save" type="submit">Save</button>
      <button id="export" type="button">Export once</button>
    </div>
    <button id="reset" type="button">Reset shared settings…</button>
  </fieldset>
</form>
<p id="message" role="status" aria-live="polite"></p>
<script>
  const el = id => document.getElementById(id);
  let panel;
  function notify(text, error = false) {
    el('message').className = error ? 'error' : '';
    el('message').textContent = text;
  }
  function request(label, success) {
    el('fields').disabled = el('cancel').disabled = true;
    notify(label);
    function finish() {
      el('fields').disabled = !panel;
      el('cancel').disabled = false;
    }
    return google.script.run.withSuccessHandler(value => {
      success(value);
      finish();
    }).withFailureHandler(error => {
      finish();
      notify(error.message || String(error), true);
    });
  }
  function updateAccess() {
    const target = panel.calendars.find(c => c.id === el('calendar').value);
    const savedTarget = target && target.id === panel.calendarId &&
      el('zone').value === panel.timeZone && el('status').checked === panel.showStatus;
    el('export').disabled = !savedTarget;
    el('save').disabled = !target || !!panel.invalid;
    if (panel.invalid) {
      el('export').disabled = true;
      notify('Invalid saved settings. Back up the tab and reset on an empty tab before syncing.', true);
      return;
    }
    el('access').textContent = target
      ? target.id + ' · ' + (['owner','writer'].includes(target.accessRole) ? 'Read and write' : 'Read only. Export only.')
      : 'Choose an accessible calendar.';
    notify(target && !savedTarget ? 'Save the tab settings before exporting.' : '');
  }
  function setDates(range) {
    el('start').value = range.startDate;
    el('end').value = range.endDate;
  }
  function render(data) {
    panel = data;
    el('sheet').textContent = data.sheetName;
    const picker = el('calendar');
    picker.replaceChildren(new Option('Select a calendar', ''));
    for (const c of data.calendars) {
      picker.add(new Option(c.name + ' · ' + c.accessRole + ' · ' + c.id, c.id));
    }
    picker.value = data.calendarId;
    el('zone').value = data.timeZone;
    el('status').checked = data.showStatus;
    el('reset').disabled = !data.saved;
    el('preset').value = '';
    setDates(data);
    updateAccess();
    if (data.calendarId && !picker.value) notify('Configured calendar unavailable. Check access or reopen the sidebar.', true);
  }
  const identity = () => ({ sheetId: panel.sheetId, revision: panel.revision });
  function dates() {
    return { startDate: el('start').value, endDate: el('end').value };
  }
  function valid() {
    if (!el('panel').reportValidity()) return false;
    if (el('end').value < el('start').value) {
      notify('Choose an end date on or after the start date.', true);
      return false;
    }
    return true;
  }
  el('panel').oninput = event => {
    if (['start','end','zone'].includes(event.target.id)) el('preset').value = '';
    updateAccess();
  };
  el('preset').onchange = () => {
    const preset = el('preset').value;
    if (preset) {
      el('preset').value = '';
      request('Calculating dates…', range => {
        el('preset').value = preset;
        setDates(range);
        updateAccess();
      }).getSyncPreset(preset, el('zone').value);
    }
  };
  el('panel').onsubmit = event => {
    event.preventDefault();
    if (el('save').disabled || !valid()) return;
    request('Saving…', data => {
      render(data);
      notify('Settings saved for this tab.');
    }).saveSyncPanel({ ...identity(), ...dates(), calendarId: el('calendar').value,
      timeZone: el('zone').value, showStatus: el('status').checked });
  };
  el('export').onclick = () => {
    if (!el('export').disabled && valid()) {
      request('Exporting…', summary => notify(summary)).exportSyncRange({ ...identity(), ...dates() });
    }
  };
  el('reset').onclick = () => {
    if (confirm('Remove the shared settings for this tab and return to the script defaults?')) {
      request('Resetting…', render).resetSyncPanel(identity());
    }
  };
  el('cancel').onclick = () => google.script.host.close();
  request('Loading calendars…', render).getSyncPanel();
<\/script>
</body>
</html>
`).setTitle("Sync settings"));
}
function shiftDay_(value, offset) {
  const date = /* @__PURE__ */ new Date(value + "T00:00:00Z");
  if (!isValidDate_(date) || date.toISOString().slice(0, 10) !== value) {
    throw new Error("Enter a valid date in YYYY-MM-DD format.");
  }
  date.setUTCDate(date.getUTCDate() + offset);
  return date.toISOString().slice(0, 10);
}
/**
 * Compute inclusive presets from today's date in the selected calendar time zone.
 * @see https://developers.google.com/apps-script/reference/utilities/utilities
 * @preserve
 */
function getSyncPreset(preset, timeZone) {
  new Intl.DateTimeFormat("en", { timeZone });
  const today = Utilities.formatDate(/* @__PURE__ */ new Date(), timeZone, "yyyy-MM-dd");
  const date = /* @__PURE__ */ new Date(today + "T00:00:00Z");
  if (preset === "week") {
    const monday = shiftDay_(today, -((date.getUTCDay() + 6) % 7));
    return { startDate: monday, endDate: shiftDay_(monday, 6) };
  }
  if (preset === "month") {
    date.setUTCMonth(date.getUTCMonth() + 1, 1);
    const startDate = date.toISOString().slice(0, 10);
    date.setUTCMonth(date.getUTCMonth() + 1, 0);
    return { startDate, endDate: date.toISOString().slice(0, 10) };
  }
  if (preset === "30") return { startDate: today, endDate: shiftDay_(today, 29) };
  throw new Error("Unknown date preset.");
}
function panelState_(sheet) {
  let saved = null;
  let invalid = false;
  try {
    saved = readSettings_(sheet);
  } catch (error) {
    if (!(error instanceof InvalidSettingsError)) throw error;
    invalid = true;
  }
  const sheetName = sheet.getName();
  const manual = !invalid && sheetName === SYNC_CONFIG.sheetName && SYNC_CONFIG.calendarId !== "YOUR CALENDAR ID";
  const calendarId = saved?.calendarId ?? (manual ? SYNC_CONFIG.calendarId : "");
  const { timeZone, startDate, endDate } = saved ?? SYNC_CONFIG;
  return {
    sheetId: sheet.getSheetId(),
    sheetName,
    invalid,
    saved: !!saved || invalid,
    calendarId,
    timeZone,
    startDate,
    endDate: shiftDay_(endDate, -1),
    showStatus: saved?.showStatus ?? false,
    revision: JSON.stringify([sheetName, saved, invalid, calendarId, timeZone, startDate, endDate])
  };
}
function checkPanel_(target, sheet) {
  if (target.sheetId !== sheet.getSheetId() || target.revision !== panelState_(sheet).revision) {
    throw new Error("The active tab or its settings changed. Reopen Sync settings.");
  }
}
/**
 * Load the shared settings and the current editor's accessible calendars.
 * @see https://developers.google.com/apps-script/guides/html/communication
 * @preserve
 */
function getSyncPanel() {
  return { ...panelState_(SpreadsheetApp.getActiveSheet()), calendars: listCalendars_() };
}
function changePanel_(target, change) {
  withDocumentLock_(() => {
    const sheet = SpreadsheetApp.getActiveSheet();
    checkPanel_(target, sheet);
    change(sheet);
  });
  return getSyncPanel();
}
/**
 * Save an inclusive date range as a half-open Calendar query window.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @preserve
 */
function saveSyncPanel(input) {
  return changePanel_(input, (sheet) => saveSettings_(sheet, {
    ...input,
    endDate: shiftDay_(input.endDate, 1)
  }));
}
/**
 * Reset the current tab only if the sidebar still refers to its latest settings.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function resetSyncPanel(target) {
  return changePanel_(target, resetSettings_);
}
/**
 * Export the confirmed inclusive range once without changing the saved defaults.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @preserve
 */
function exportSyncRange(input) {
  return runSync_("Export", (result) => exportEvents_(result, input), false);
}
/*
                    GNU GENERAL PUBLIC LICENSE
                       Version 3, 29 June 2007

 Copyright (C) 2007 Free Software Foundation, Inc. <https://fsf.org/>
 Everyone is permitted to copy and distribute verbatim copies
 of this license document, but changing it is not allowed.

                            Preamble

  The GNU General Public License is a free, copyleft license for
software and other kinds of works.

  The licenses for most software and other practical works are designed
to take away your freedom to share and change the works.  By contrast,
the GNU General Public License is intended to guarantee your freedom to
share and change all versions of a program--to make sure it remains free
software for all its users.  We, the Free Software Foundation, use the
GNU General Public License for most of our software; it applies also to
any other work released this way by its authors.  You can apply it to
your programs, too.

  When we speak of free software, we are referring to freedom, not
price.  Our General Public Licenses are designed to make sure that you
have the freedom to distribute copies of free software (and charge for
them if you wish), that you receive source code or can get it if you
want it, that you can change the software or use pieces of it in new
free programs, and that you know you can do these things.

  To protect your rights, we need to prevent others from denying you
these rights or asking you to surrender the rights.  Therefore, you have
certain responsibilities if you distribute copies of the software, or if
you modify it: responsibilities to respect the freedom of others.

  For example, if you distribute copies of such a program, whether
gratis or for a fee, you must pass on to the recipients the same
freedoms that you received.  You must make sure that they, too, receive
or can get the source code.  And you must show them these terms so they
know their rights.

  Developers that use the GNU GPL protect your rights with two steps:
(1) assert copyright on the software, and (2) offer you this License
giving you legal permission to copy, distribute and/or modify it.

  For the developers' and authors' protection, the GPL clearly explains
that there is no warranty for this free software.  For both users' and
authors' sake, the GPL requires that modified versions be marked as
changed, so that their problems will not be attributed erroneously to
authors of previous versions.

  Some devices are designed to deny users access to install or run
modified versions of the software inside them, although the manufacturer
can do so.  This is fundamentally incompatible with the aim of
protecting users' freedom to change the software.  The systematic
pattern of such abuse occurs in the area of products for individuals to
use, which is precisely where it is most unacceptable.  Therefore, we
have designed this version of the GPL to prohibit the practice for those
products.  If such problems arise substantially in other domains, we
stand ready to extend this provision to those domains in future versions
of the GPL, as needed to protect the freedom of users.

  Finally, every program is threatened constantly by software patents.
States should not allow patents to restrict development and use of
software on general-purpose computers, but in those that do, we wish to
avoid the special danger that patents applied to a free program could
make it effectively proprietary.  To prevent this, the GPL assures that
patents cannot be used to render the program non-free.

  The precise terms and conditions for copying, distribution and
modification follow.

                       TERMS AND CONDITIONS

  0. Definitions.

  "This License" refers to version 3 of the GNU General Public License.

  "Copyright" also means copyright-like laws that apply to other kinds of
works, such as semiconductor masks.

  "The Program" refers to any copyrightable work licensed under this
License.  Each licensee is addressed as "you".  "Licensees" and
"recipients" may be individuals or organizations.

  To "modify" a work means to copy from or adapt all or part of the work
in a fashion requiring copyright permission, other than the making of an
exact copy.  The resulting work is called a "modified version" of the
earlier work or a work "based on" the earlier work.

  A "covered work" means either the unmodified Program or a work based
on the Program.

  To "propagate" a work means to do anything with it that, without
permission, would make you directly or secondarily liable for
infringement under applicable copyright law, except executing it on a
computer or modifying a private copy.  Propagation includes copying,
distribution (with or without modification), making available to the
public, and in some countries other activities as well.

  To "convey" a work means any kind of propagation that enables other
parties to make or receive copies.  Mere interaction with a user through
a computer network, with no transfer of a copy, is not conveying.

  An interactive user interface displays "Appropriate Legal Notices"
to the extent that it includes a convenient and prominently visible
feature that (1) displays an appropriate copyright notice, and (2)
tells the user that there is no warranty for the work (except to the
extent that warranties are provided), that licensees may convey the
work under this License, and how to view a copy of this License.  If
the interface presents a list of user commands or options, such as a
menu, a prominent item in the list meets this criterion.

  1. Source Code.

  The "source code" for a work means the preferred form of the work
for making modifications to it.  "Object code" means any non-source
form of a work.

  A "Standard Interface" means an interface that either is an official
standard defined by a recognized standards body, or, in the case of
interfaces specified for a particular programming language, one that
is widely used among developers working in that language.

  The "System Libraries" of an executable work include anything, other
than the work as a whole, that (a) is included in the normal form of
packaging a Major Component, but which is not part of that Major
Component, and (b) serves only to enable use of the work with that
Major Component, or to implement a Standard Interface for which an
implementation is available to the public in source code form.  A
"Major Component", in this context, means a major essential component
(kernel, window system, and so on) of the specific operating system
(if any) on which the executable work runs, or a compiler used to
produce the work, or an object code interpreter used to run it.

  The "Corresponding Source" for a work in object code form means all
the source code needed to generate, install, and (for an executable
work) run the object code and to modify the work, including scripts to
control those activities.  However, it does not include the work's
System Libraries, or general-purpose tools or generally available free
programs which are used unmodified in performing those activities but
which are not part of the work.  For example, Corresponding Source
includes interface definition files associated with source files for
the work, and the source code for shared libraries and dynamically
linked subprograms that the work is specifically designed to require,
such as by intimate data communication or control flow between those
subprograms and other parts of the work.

  The Corresponding Source need not include anything that users
can regenerate automatically from other parts of the Corresponding
Source.

  The Corresponding Source for a work in source code form is that
same work.

  2. Basic Permissions.

  All rights granted under this License are granted for the term of
copyright on the Program, and are irrevocable provided the stated
conditions are met.  This License explicitly affirms your unlimited
permission to run the unmodified Program.  The output from running a
covered work is covered by this License only if the output, given its
content, constitutes a covered work.  This License acknowledges your
rights of fair use or other equivalent, as provided by copyright law.

  You may make, run and propagate covered works that you do not
convey, without conditions so long as your license otherwise remains
in force.  You may convey covered works to others for the sole purpose
of having them make modifications exclusively for you, or provide you
with facilities for running those works, provided that you comply with
the terms of this License in conveying all material for which you do
not control copyright.  Those thus making or running the covered works
for you must do so exclusively on your behalf, under your direction
and control, on terms that prohibit them from making any copies of
your copyrighted material outside their relationship with you.

  Conveying under any other circumstances is permitted solely under
the conditions stated below.  Sublicensing is not allowed; section 10
makes it unnecessary.

  3. Protecting Users' Legal Rights From Anti-Circumvention Law.

  No covered work shall be deemed part of an effective technological
measure under any applicable law fulfilling obligations under article
11 of the WIPO copyright treaty adopted on 20 December 1996, or
similar laws prohibiting or restricting circumvention of such
measures.

  When you convey a covered work, you waive any legal power to forbid
circumvention of technological measures to the extent such circumvention
is effected by exercising rights under this License with respect to
the covered work, and you disclaim any intention to limit operation or
modification of the work as a means of enforcing, against the work's
users, your or third parties' legal rights to forbid circumvention of
technological measures.

  4. Conveying Verbatim Copies.

  You may convey verbatim copies of the Program's source code as you
receive it, in any medium, provided that you conspicuously and
appropriately publish on each copy an appropriate copyright notice;
keep intact all notices stating that this License and any
non-permissive terms added in accord with section 7 apply to the code;
keep intact all notices of the absence of any warranty; and give all
recipients a copy of this License along with the Program.

  You may charge any price or no price for each copy that you convey,
and you may offer support or warranty protection for a fee.

  5. Conveying Modified Source Versions.

  You may convey a work based on the Program, or the modifications to
produce it from the Program, in the form of source code under the
terms of section 4, provided that you also meet all of these conditions:

    a) The work must carry prominent notices stating that you modified
    it, and giving a relevant date.

    b) The work must carry prominent notices stating that it is
    released under this License and any conditions added under section
    7.  This requirement modifies the requirement in section 4 to
    "keep intact all notices".

    c) You must license the entire work, as a whole, under this
    License to anyone who comes into possession of a copy.  This
    License will therefore apply, along with any applicable section 7
    additional terms, to the whole of the work, and all its parts,
    regardless of how they are packaged.  This License gives no
    permission to license the work in any other way, but it does not
    invalidate such permission if you have separately received it.

    d) If the work has interactive user interfaces, each must display
    Appropriate Legal Notices; however, if the Program has interactive
    interfaces that do not display Appropriate Legal Notices, your
    work need not make them do so.

  A compilation of a covered work with other separate and independent
works, which are not by their nature extensions of the covered work,
and which are not combined with it such as to form a larger program,
in or on a volume of a storage or distribution medium, is called an
"aggregate" if the compilation and its resulting copyright are not
used to limit the access or legal rights of the compilation's users
beyond what the individual works permit.  Inclusion of a covered work
in an aggregate does not cause this License to apply to the other
parts of the aggregate.

  6. Conveying Non-Source Forms.

  You may convey a covered work in object code form under the terms
of sections 4 and 5, provided that you also convey the
machine-readable Corresponding Source under the terms of this License,
in one of these ways:

    a) Convey the object code in, or embodied in, a physical product
    (including a physical distribution medium), accompanied by the
    Corresponding Source fixed on a durable physical medium
    customarily used for software interchange.

    b) Convey the object code in, or embodied in, a physical product
    (including a physical distribution medium), accompanied by a
    written offer, valid for at least three years and valid for as
    long as you offer spare parts or customer support for that product
    model, to give anyone who possesses the object code either (1) a
    copy of the Corresponding Source for all the software in the
    product that is covered by this License, on a durable physical
    medium customarily used for software interchange, for a price no
    more than your reasonable cost of physically performing this
    conveying of source, or (2) access to copy the
    Corresponding Source from a network server at no charge.

    c) Convey individual copies of the object code with a copy of the
    written offer to provide the Corresponding Source.  This
    alternative is allowed only occasionally and noncommercially, and
    only if you received the object code with such an offer, in accord
    with subsection 6b.

    d) Convey the object code by offering access from a designated
    place (gratis or for a charge), and offer equivalent access to the
    Corresponding Source in the same way through the same place at no
    further charge.  You need not require recipients to copy the
    Corresponding Source along with the object code.  If the place to
    copy the object code is a network server, the Corresponding Source
    may be on a different server (operated by you or a third party)
    that supports equivalent copying facilities, provided you maintain
    clear directions next to the object code saying where to find the
    Corresponding Source.  Regardless of what server hosts the
    Corresponding Source, you remain obligated to ensure that it is
    available for as long as needed to satisfy these requirements.

    e) Convey the object code using peer-to-peer transmission, provided
    you inform other peers where the object code and Corresponding
    Source of the work are being offered to the general public at no
    charge under subsection 6d.

  A separable portion of the object code, whose source code is excluded
from the Corresponding Source as a System Library, need not be
included in conveying the object code work.

  A "User Product" is either (1) a "consumer product", which means any
tangible personal property which is normally used for personal, family,
or household purposes, or (2) anything designed or sold for incorporation
into a dwelling.  In determining whether a product is a consumer product,
doubtful cases shall be resolved in favor of coverage.  For a particular
product received by a particular user, "normally used" refers to a
typical or common use of that class of product, regardless of the status
of the particular user or of the way in which the particular user
actually uses, or expects or is expected to use, the product.  A product
is a consumer product regardless of whether the product has substantial
commercial, industrial or non-consumer uses, unless such uses represent
the only significant mode of use of the product.

  "Installation Information" for a User Product means any methods,
procedures, authorization keys, or other information required to install
and execute modified versions of a covered work in that User Product from
a modified version of its Corresponding Source.  The information must
suffice to ensure that the continued functioning of the modified object
code is in no case prevented or interfered with solely because
modification has been made.

  If you convey an object code work under this section in, or with, or
specifically for use in, a User Product, and the conveying occurs as
part of a transaction in which the right of possession and use of the
User Product is transferred to the recipient in perpetuity or for a
fixed term (regardless of how the transaction is characterized), the
Corresponding Source conveyed under this section must be accompanied
by the Installation Information.  But this requirement does not apply
if neither you nor any third party retains the ability to install
modified object code on the User Product (for example, the work has
been installed in ROM).

  The requirement to provide Installation Information does not include a
requirement to continue to provide support service, warranty, or updates
for a work that has been modified or installed by the recipient, or for
the User Product in which it has been modified or installed.  Access to a
network may be denied when the modification itself materially and
adversely affects the operation of the network or violates the rules and
protocols for communication across the network.

  Corresponding Source conveyed, and Installation Information provided,
in accord with this section must be in a format that is publicly
documented (and with an implementation available to the public in
source code form), and must require no special password or key for
unpacking, reading or copying.

  7. Additional Terms.

  "Additional permissions" are terms that supplement the terms of this
License by making exceptions from one or more of its conditions.
Additional permissions that are applicable to the entire Program shall
be treated as though they were included in this License, to the extent
that they are valid under applicable law.  If additional permissions
apply only to part of the Program, that part may be used separately
under those permissions, but the entire Program remains governed by
this License without regard to the additional permissions.

  When you convey a copy of a covered work, you may at your option
remove any additional permissions from that copy, or from any part of
it.  (Additional permissions may be written to require their own
removal in certain cases when you modify the work.)  You may place
additional permissions on material, added by you to a covered work,
for which you have or can give appropriate copyright permission.

  Notwithstanding any other provision of this License, for material you
add to a covered work, you may (if authorized by the copyright holders of
that material) supplement the terms of this License with terms:

    a) Disclaiming warranty or limiting liability differently from the
    terms of sections 15 and 16 of this License; or

    b) Requiring preservation of specified reasonable legal notices or
    author attributions in that material or in the Appropriate Legal
    Notices displayed by works containing it; or

    c) Prohibiting misrepresentation of the origin of that material, or
    requiring that modified versions of such material be marked in
    reasonable ways as different from the original version; or

    d) Limiting the use for publicity purposes of names of licensors or
    authors of the material; or

    e) Declining to grant rights under trademark law for use of some
    trade names, trademarks, or service marks; or

    f) Requiring indemnification of licensors and authors of that
    material by anyone who conveys the material (or modified versions of
    it) with contractual assumptions of liability to the recipient, for
    any liability that these contractual assumptions directly impose on
    those licensors and authors.

  All other non-permissive additional terms are considered "further
restrictions" within the meaning of section 10.  If the Program as you
received it, or any part of it, contains a notice stating that it is
governed by this License along with a term that is a further
restriction, you may remove that term.  If a license document contains
a further restriction but permits relicensing or conveying under this
License, you may add to a covered work material governed by the terms
of that license document, provided that the further restriction does
not survive such relicensing or conveying.

  If you add terms to a covered work in accord with this section, you
must place, in the relevant source files, a statement of the
additional terms that apply to those files, or a notice indicating
where to find the applicable terms.

  Additional terms, permissive or non-permissive, may be stated in the
form of a separately written license, or stated as exceptions;
the above requirements apply either way.

  8. Termination.

  You may not propagate or modify a covered work except as expressly
provided under this License.  Any attempt otherwise to propagate or
modify it is void, and will automatically terminate your rights under
this License (including any patent licenses granted under the third
paragraph of section 11).

  However, if you cease all violation of this License, then your
license from a particular copyright holder is reinstated (a)
provisionally, unless and until the copyright holder explicitly and
finally terminates your license, and (b) permanently, if the copyright
holder fails to notify you of the violation by some reasonable means
prior to 60 days after the cessation.

  Moreover, your license from a particular copyright holder is
reinstated permanently if the copyright holder notifies you of the
violation by some reasonable means, this is the first time you have
received notice of violation of this License (for any work) from that
copyright holder, and you cure the violation prior to 30 days after
your receipt of the notice.

  Termination of your rights under this section does not terminate the
licenses of parties who have received copies or rights from you under
this License.  If your rights have been terminated and not permanently
reinstated, you do not qualify to receive new licenses for the same
material under section 10.

  9. Acceptance Not Required for Having Copies.

  You are not required to accept this License in order to receive or
run a copy of the Program.  Ancillary propagation of a covered work
occurring solely as a consequence of using peer-to-peer transmission
to receive a copy likewise does not require acceptance.  However,
nothing other than this License grants you permission to propagate or
modify any covered work.  These actions infringe copyright if you do
not accept this License.  Therefore, by modifying or propagating a
covered work, you indicate your acceptance of this License to do so.

  10. Automatic Licensing of Downstream Recipients.

  Each time you convey a covered work, the recipient automatically
receives a license from the original licensors, to run, modify and
propagate that work, subject to this License.  You are not responsible
for enforcing compliance by third parties with this License.

  An "entity transaction" is a transaction transferring control of an
organization, or substantially all assets of one, or subdividing an
organization, or merging organizations.  If propagation of a covered
work results from an entity transaction, each party to that
transaction who receives a copy of the work also receives whatever
licenses to the work the party's predecessor in interest had or could
give under the previous paragraph, plus a right to possession of the
Corresponding Source of the work from the predecessor in interest, if
the predecessor has it or can get it with reasonable efforts.

  You may not impose any further restrictions on the exercise of the
rights granted or affirmed under this License.  For example, you may
not impose a license fee, royalty, or other charge for exercise of
rights granted under this License, and you may not initiate litigation
(including a cross-claim or counterclaim in a lawsuit) alleging that
any patent claim is infringed by making, using, selling, offering for
sale, or importing the Program or any portion of it.

  11. Patents.

  A "contributor" is a copyright holder who authorizes use under this
License of the Program or a work on which the Program is based.  The
work thus licensed is called the contributor's "contributor version".

  A contributor's "essential patent claims" are all patent claims
owned or controlled by the contributor, whether already acquired or
hereafter acquired, that would be infringed by some manner, permitted
by this License, of making, using, or selling its contributor version,
but do not include claims that would be infringed only as a
consequence of further modification of the contributor version.  For
purposes of this definition, "control" includes the right to grant
patent sublicenses in a manner consistent with the requirements of
this License.

  Each contributor grants you a non-exclusive, worldwide, royalty-free
patent license under the contributor's essential patent claims, to
make, use, sell, offer for sale, import and otherwise run, modify and
propagate the contents of its contributor version.

  In the following three paragraphs, a "patent license" is any express
agreement or commitment, however denominated, not to enforce a patent
(such as an express permission to practice a patent or covenant not to
sue for patent infringement).  To "grant" such a patent license to a
party means to make such an agreement or commitment not to enforce a
patent against the party.

  If you convey a covered work, knowingly relying on a patent license,
and the Corresponding Source of the work is not available for anyone
to copy, free of charge and under the terms of this License, through a
publicly available network server or other readily accessible means,
then you must either (1) cause the Corresponding Source to be so
available, or (2) arrange to deprive yourself of the benefit of the
patent license for this particular work, or (3) arrange, in a manner
consistent with the requirements of this License, to extend the patent
license to downstream recipients.  "Knowingly relying" means you have
actual knowledge that, but for the patent license, your conveying the
covered work in a country, or your recipient's use of the covered work
in a country, would infringe one or more identifiable patents in that
country that you have reason to believe are valid.

  If, pursuant to or in connection with a single transaction or
arrangement, you convey, or propagate by procuring conveyance of, a
covered work, and grant a patent license to some of the parties
receiving the covered work authorizing them to use, propagate, modify
or convey a specific copy of the covered work, then the patent license
you grant is automatically extended to all recipients of the covered
work and works based on it.

  A patent license is "discriminatory" if it does not include within
the scope of its coverage, prohibits the exercise of, or is
conditioned on the non-exercise of one or more of the rights that are
specifically granted under this License.  You may not convey a covered
work if you are a party to an arrangement with a third party that is
in the business of distributing software, under which you make payment
to the third party based on the extent of your activity of conveying
the work, and under which the third party grants, to any of the
parties who would receive the covered work from you, a discriminatory
patent license (a) in connection with copies of the covered work
conveyed by you (or copies made from those copies), or (b) primarily
for and in connection with specific products or compilations that
contain the covered work, unless you entered into that arrangement,
or that patent license was granted, prior to 28 March 2007.

  Nothing in this License shall be construed as excluding or limiting
any implied license or other defenses to infringement that may
otherwise be available to you under applicable patent law.

  12. No Surrender of Others' Freedom.

  If conditions are imposed on you (whether by court order, agreement or
otherwise) that contradict the conditions of this License, they do not
excuse you from the conditions of this License.  If you cannot convey a
covered work so as to satisfy simultaneously your obligations under this
License and any other pertinent obligations, then as a consequence you may
not convey it at all.  For example, if you agree to terms that obligate you
to collect a royalty for further conveying from those to whom you convey
the Program, the only way you could satisfy both those terms and this
License would be to refrain entirely from conveying the Program.

  13. Use with the GNU Affero General Public License.

  Notwithstanding any other provision of this License, you have
permission to link or combine any covered work with a work licensed
under version 3 of the GNU Affero General Public License into a single
combined work, and to convey the resulting work.  The terms of this
License will continue to apply to the part which is the covered work,
but the special requirements of the GNU Affero General Public License,
section 13, concerning interaction through a network will apply to the
combination as such.

  14. Revised Versions of this License.

  The Free Software Foundation may publish revised and/or new versions of
the GNU General Public License from time to time.  Such new versions will
be similar in spirit to the present version, but may differ in detail to
address new problems or concerns.

  Each version is given a distinguishing version number.  If the
Program specifies that a certain numbered version of the GNU General
Public License "or any later version" applies to it, you have the
option of following the terms and conditions either of that numbered
version or of any later version published by the Free Software
Foundation.  If the Program does not specify a version number of the
GNU General Public License, you may choose any version ever published
by the Free Software Foundation.

  If the Program specifies that a proxy can decide which future
versions of the GNU General Public License can be used, that proxy's
public statement of acceptance of a version permanently authorizes you
to choose that version for the Program.

  Later license versions may give you additional or different
permissions.  However, no additional obligations are imposed on any
author or copyright holder as a result of your choosing to follow a
later version.

  15. Disclaimer of Warranty.

  THERE IS NO WARRANTY FOR THE PROGRAM, TO THE EXTENT PERMITTED BY
APPLICABLE LAW.  EXCEPT WHEN OTHERWISE STATED IN WRITING THE COPYRIGHT
HOLDERS AND/OR OTHER PARTIES PROVIDE THE PROGRAM "AS IS" WITHOUT WARRANTY
OF ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING, BUT NOT LIMITED TO,
THE IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR
PURPOSE.  THE ENTIRE RISK AS TO THE QUALITY AND PERFORMANCE OF THE PROGRAM
IS WITH YOU.  SHOULD THE PROGRAM PROVE DEFECTIVE, YOU ASSUME THE COST OF
ALL NECESSARY SERVICING, REPAIR OR CORRECTION.

  16. Limitation of Liability.

  IN NO EVENT UNLESS REQUIRED BY APPLICABLE LAW OR AGREED TO IN WRITING
WILL ANY COPYRIGHT HOLDER, OR ANY OTHER PARTY WHO MODIFIES AND/OR CONVEYS
THE PROGRAM AS PERMITTED ABOVE, BE LIABLE TO YOU FOR DAMAGES, INCLUDING ANY
GENERAL, SPECIAL, INCIDENTAL OR CONSEQUENTIAL DAMAGES ARISING OUT OF THE
USE OR INABILITY TO USE THE PROGRAM (INCLUDING BUT NOT LIMITED TO LOSS OF
DATA OR DATA BEING RENDERED INACCURATE OR LOSSES SUSTAINED BY YOU OR THIRD
PARTIES OR A FAILURE OF THE PROGRAM TO OPERATE WITH ANY OTHER PROGRAMS),
EVEN IF SUCH HOLDER OR OTHER PARTY HAS BEEN ADVISED OF THE POSSIBILITY OF
SUCH DAMAGES.

  17. Interpretation of Sections 15 and 16.

  If the disclaimer of warranty and limitation of liability provided
above cannot be given local legal effect according to their terms,
reviewing courts shall apply local law that most closely approximates
an absolute waiver of all civil liability in connection with the
Program, unless a warranty or assumption of liability accompanies a
copy of the Program in return for a fee.

                     END OF TERMS AND CONDITIONS

            How to Apply These Terms to Your New Programs

  If you develop a new program, and you want it to be of the greatest
possible use to the public, the best way to achieve this is to make it
free software which everyone can redistribute and change under these terms.

  To do so, attach the following notices to the program.  It is safest
to attach them to the start of each source file to most effectively
state the exclusion of warranty; and each file should have at least
the "copyright" line and a pointer to where the full notice is found.

    <one line to give the program's name and a brief idea of what it does.>
    Copyright (C) <year>  <name of author>

    This program is free software: you can redistribute it and/or modify
    it under the terms of the GNU General Public License as published by
    the Free Software Foundation, either version 3 of the License, or
    (at your option) any later version.

    This program is distributed in the hope that it will be useful,
    but WITHOUT ANY WARRANTY; without even the implied warranty of
    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
    GNU General Public License for more details.

    You should have received a copy of the GNU General Public License
    along with this program.  If not, see <https://www.gnu.org/licenses/>.

Also add information on how to contact you by electronic and paper mail.

  If the program does terminal interaction, make it output a short
notice like this when it starts in an interactive mode:

    <program>  Copyright (C) <year>  <name of author>
    This program comes with ABSOLUTELY NO WARRANTY; for details type `show w'.
    This is free software, and you are welcome to redistribute it
    under certain conditions; type `show c' for details.

The hypothetical commands `show w' and `show c' should show the appropriate
parts of the General Public License.  Of course, your program's commands
might be different; for a GUI interface, you would use an "about box".

  You should also get your employer (if you work as a programmer) or school,
if any, to sign a "copyright disclaimer" for the program, if necessary.
For more information on this, and how to apply and follow the GNU GPL, see
<https://www.gnu.org/licenses/>.

  The GNU General Public License does not permit incorporating your program
into proprietary programs.  If your program is a subroutine library, you
may consider it more useful to permit linking proprietary applications with
the library.  If this is what you want to do, use the GNU Lesser General
Public License instead of this License.  But first, please read
<https://www.gnu.org/licenses/why-not-lgpl.html>.
*/
