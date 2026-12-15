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
