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
  endDate: "2027-01-01",
};

/**
 * Validates the active sheet and calendar and parses the export dates in the configured time zone.
 * @see https://developers.google.com/apps-script/reference/utilities/utilities
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
 * @preserve
 */
function syncContext_(write = false, range?: PanelTarget & DateRange): SyncContext {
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
  const { from, to } = range
    ? validateWindow_(range.startDate, shiftDay_(range.endDate, 1), timeZone)
    : validateWindow_(startDate, endDate, timeZone);
  if (saved) assertCalendarAccess_(calendarId, write);
  else if (!CalendarApp.getCalendarById(calendarId)) throw new Error("Calendar unavailable: " + calendarId);
  return { sheet, calendarId, timeZone, columns, from, to, saved };
}

function validateColumns_(columns: Columns) {
  const fields: (keyof Columns)[] = ["id", "title", "start", "end", "description", "color"];
  if (!columns || Object.keys(columns).length !== 6 ||
      !fields.every(field => Number.isInteger(columns[field]) &&
        columns[field] >= 0 && columns[field] < 6) ||
      new Set(Object.values(columns)).size !== 6) {
    throw new Error("Map each field to a unique column from A to F (0–5).");
  }
}

function validateWindow_(startDate: string, endDate: string, timeZone: string) {
  if (typeof timeZone !== "string" || !timeZone.trim()) {
    throw new Error("Set timeZone in SYNC_CONFIG.");
  }
  // Reject unknown zones before Utilities can silently fall back to GMT.
  new Intl.DateTimeFormat("en", { timeZone });
  function boundary(value: string) {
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
function isBlankCell_(value: unknown) {
  return value == null || String(value).trim() === "";
}

/**
 * Checks that a sheet value is a Date with a finite timestamp.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function isValidDate_(value: unknown): value is Date {
  return value instanceof Date && Number.isFinite(value.getTime());
}

/**
 * Runs a sync action and shows its summary after any document lock has been released.
 * @see https://developers.google.com/apps-script/reference/base/ui
 * @see https://developers.google.com/apps-script/reference/lock/lock
 * @preserve
 */
function runSync_(operation: Operation, sync: (result: SyncResult) => void, alert = true) {
  const result: SyncResult = {
    created: 0, updated: 0, exported: 0, skipped: 0, failed: 0,
    recovery: [], details: [],
  };
  try {
    sync(result);
  } catch (cause) {
    const error = cause as Error;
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
function syncMessage_(operation: Operation, result: SyncResult) {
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
    "Skipped: " + skipped + " | Failed: " + failed,
  ];
  if (stopped) lines.push(stopped);
  if (recovery.length) {
    lines.push("ID saves failed: " + recovery.length + ". Restore these IDs before importing again.");
  }
  const messages = recovery.concat(details);
  lines.push(...messages.slice(0, 10));
  if (messages.length > 10) {
    lines.push((messages.length - 10) + " more. See Apps Script execution logs for all details.");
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
function recordIssue_(result: SyncResult, outcome: "failed" | "skipped", message: string, diagnostic = message) {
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
  runSync_("Import", result => withDocumentLock_(() => importRows_(result)));
}

/**
 * Serializes sync operations on this spreadsheet and flushes pending writes before releasing the lock.
 * @see https://developers.google.com/apps-script/reference/lock/lock
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
 * @preserve
 */
function withDocumentLock_(operation: () => void) {
  const lock = LockService.getDocumentLock();
  if (!lock || !lock.tryLock(5000)) {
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
function insertAndSaveId_(
  event: ManagedEvent, calendarId: string, sheet: Sheet, rowNumber: number, idColumn: number, result: SyncResult
): RowOutcome {
  let created;
  try {
    created = Calendar!.Events.insert(event, calendarId);
  } catch (error) {
    recordIssue_(result, "failed", "Row " + rowNumber + ": insert failed. Check Calendar before retrying.",
      "Row " + rowNumber + ": insert failed. " + (error as Error).message);
    return "Failed";
  }
  if (!created || typeof created.id !== "string" || !created.id.trim()) {
    recordIssue_(result, "failed", "Row " + rowNumber + ": Calendar returned no valid ID. Check Calendar before importing again.");
    return "Failed";
  }

  result.created++;
  try {
    sheet.getRange(rowNumber, idColumn).setValue(created.id);
    // Catch deferred Sheets errors while we still know the row and Calendar ID.
    SpreadsheetApp.flush();
    return "Created";
  } catch (error) {
    result.recovery.push("Row " + rowNumber + ": " + created.id);
    console.error("Row " + rowNumber + ": created event " + created.id +
      ", but ID write-back failed. Restore the ID before importing again. " + (error as Error).message);
    return "Failed";
  }
}

/**
 * Validates rows in columns A–F and skips every occurrence of a duplicate event ID.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @see https://developers.google.com/calendar/api/v3/reference/events
 * @preserve
 */
function importRows_(result: SyncResult, selectedOnly = false) {
  const { sheet, calendarId, timeZone, columns, saved } = syncContext_(true);
  const selection = selectedOnly ? selectedRows_(sheet) : null;
  if (selection && !selection.size) throw new Error("Select visible event rows below the header.");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const events: unknown[][] = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

  // Count IDs before writing so even the first occurrence of a duplicate is skipped.
  const idCounts = new Map<string, number>();
  for (const shift of events) {
    const id = String(shift[columns.id] ?? "").trim();
    if (id) idCounts.set(id, (idCounts.get(id) || 0) + 1);
  }

  const status = saved?.showStatus ? statusWriter_(sheet, message => result.details.push(message)) : null;
  for (const [index, shift] of events.entries()) {
    if (shift.every(isBlankCell_)) continue;
    const rowNumber = index + 2;
    if (selection && !selection.has(rowNumber)) continue;
    const eventID = String(shift[columns.id] ?? "");
    const title = shift[columns.title];
    const startTime = shift[columns.start];
    const endTime = shift[columns.end];
    const color = shift[columns.color];

    const errors: string[] = [];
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

    const event: ManagedEvent = {
      summary: String(title),
      description: String(shift[columns.description] ?? ""),
      start: { dateTime: startTime.toISOString(), timeZone },
      end: { dateTime: endTime.toISOString(), timeZone },
    };
    if (!isBlankCell_(color)) event.colorId = String(color);

    const outcome = eventID
      ? updateEvent_(event, calendarId, eventID, rowNumber, result)
      : insertAndSaveId_(event, calendarId, sheet, rowNumber, columns.id + 1, result);
    status?.(rowNumber, outcome);
  }
}

/**
 * Patches only managed fields and preserves the row ID if the update fails.
 * @see https://developers.google.com/calendar/api/v3/reference/events/patch
 * @preserve
 */
function updateEvent_(
  event: ManagedEvent, calendarId: string, eventID: string, rowNumber: number, result: SyncResult
): RowOutcome {
  try {
    const reason = checkUpdateTarget_(calendarId, eventID);
    if (reason) {
      recordIssue_(result, "skipped", "Row " + rowNumber + " (ID " + eventID + "): skipped " + reason);
      return "Skipped";
    }
    Calendar!.Events.patch(event, calendarId, eventID);
    result.updated++;
    return "Updated";
  } catch (cause) {
    const error = cause as Error & { code?: number; details?: { code?: number } };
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
function unsupportedReason_(event: CalendarResource) {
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
function checkUpdateTarget_(calendarId: string, id: string) {
  const target = Calendar!.Events.get(calendarId, id);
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
function exportEvents_(result: SyncResult, range?: PanelTarget & DateRange) {
  const { sheet, calendarId, columns, from, to, saved } = syncContext_(false, range);
  const query: ListQuery = {
    timeMin: from.toISOString(),
    timeMax: to.toISOString(),
    singleEvents: true,
    orderBy: "startTime",
  };
  const data: ExportRow[] = [];
  do {
    const page = Calendar!.Events.list(calendarId, query);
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
      const row: ExportRow = [];
      row[columns.id] = event.id;
      row[columns.title] = event.summary || "";
      row[columns.start] = new Date(event.start!.dateTime!);
      row[columns.end] = new Date(event.end!.dateTime!);
      row[columns.description] = event.description || "";
      row[columns.color] = event.colorId || "";
      data.push(row);
    }
    query.pageToken = page.nextPageToken;
  } while (query.pageToken);

  // Wait for every page so a failed request cannot leave a partial export.
  if (!data.length) return;
  // Read the latest sheet rows and append under the same lock used by imports.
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
    // A spreadsheet error can surface during flush, after setValues returned.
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
function literalCell_(value: string | Date) {
  return typeof value === "string" && /^[=']/.test(value) ? "'" + value : value;
}

/**
 * Appends unique unseen IDs and reports differences without replacing existing rows.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range
 * @preserve
 */
function appendNewEvents_(sheet: Sheet, columns: Columns, data: ExportRow[], result: SyncResult, showStatus = false) {
  const lastRow = Math.max(1, sheet.getLastRow());
  const existing: unknown[][] = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 6).getValues() : [];
  const byId = new Map<string, number[]>();
  existing.forEach((row, index) => {
    const id = String(row[columns.id] ?? "").trim();
    if (!id) return;
    const matches = byId.get(id) ?? [];
    matches.push(index + 2);
    byId.set(id, matches);
  });

  const counts = new Map<string, number>();
  for (const row of data) {
    const id = String(row[columns.id]);
    counts.set(id, (counts.get(id) || 0) + 1);
  }

  const status = showStatus ? statusWriter_(sheet, message => result.details.push(message)) : null;
  const pending: ExportRow[] = [];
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
      const differences = (Object.keys(columns) as (keyof Columns)[]).filter(field => {
        const index = columns[field];
        const value = current[index];
        const expected = row[index];
        return expected instanceof Date
          ? !isValidDate_(value) || value.getTime() !== expected.getTime()
          : String(value) !== String(expected);
      });
      if (differences.length) {
        recordIssue_(result, "skipped", "Row " + rowNumber + " (ID " + id + "): compare " +
          differences.join(", ") + " with Calendar before importing.");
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
  ui.createMenu("Sync Data with Calendar")
    .addItem("Export Calendar Events to Sheet", "exportCalendarEventsToSheet")
    .addItem("Import Data from Sheet to Calendar", "createorUpdateEvents")
    .addItem("Import selected rows to Calendar", "importSelectedRows")
    .addSeparator()
    .addItem("Sync settings", "showSyncSettings")
    .addItem("Create event template", "createSyncTemplate")
    .addSeparator()
    .addSubMenu(
      ui.createMenu("About").addItem("Documentation", "showDocumentation")
    )
    .addToUi();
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
  runSync_("Import", result => withDocumentLock_(() => importRows_(result, true)));
}
