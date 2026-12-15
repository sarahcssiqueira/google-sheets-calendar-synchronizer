const SYNC_CONFIG = {
  calendarId: "YOUR CALENDAR ID",
  sheetName: "Sheet1",
  timeZone: "America/Sao_Paulo",
  columns: { id: 0, title: 1, start: 2, end: 3, description: 4, color: 5 },
  startDate: "2026-01-01",
  endDate: "2027-01-01", // Exclusive
};

function syncContext_() {
  const { calendarId, sheetName, timeZone, columns, startDate, endDate } = SYNC_CONFIG;
  if (typeof calendarId !== "string" || !calendarId || /\s/.test(calendarId)) {
    throw new Error("Set a valid calendarId in SYNC_CONFIG.");
  }
  if (typeof sheetName !== "string" || !sheetName.trim()) {
    throw new Error("Set sheetName in SYNC_CONFIG.");
  }
  const fields = ["id", "title", "start", "end", "description", "color"];
  if (!columns || Object.keys(columns).length !== 6 ||
      !fields.every(field => Number.isInteger(columns[field]) &&
        columns[field] >= 0 && columns[field] < 6) ||
      new Set(Object.values(columns)).size !== 6) {
    throw new Error("Map each field to a unique column from A to F (0–5).");
  }
  if (typeof timeZone !== "string" || !timeZone.trim()) {
    throw new Error("Set timeZone in SYNC_CONFIG.");
  }
  // Reject unknown zones before Utilities can silently fall back to GMT.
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

  const sheet = SpreadsheetApp.getActiveSheet();
  if (!sheet || sheet.getName() !== sheetName) {
    throw new Error("Select the configured sheet: " + sheetName);
  }
  const calendar = CalendarApp.getCalendarById(calendarId);
  if (!calendar) throw new Error("Calendar unavailable: " + calendarId);
  return { sheet, calendarId, timeZone, columns, from, to };
}

function isBlankCell_(value) {
  return value == null || String(value).trim() === "";
}

function isValidDate_(value) {
  return value instanceof Date && Number.isFinite(value.getTime());
}

/**
 * Creates or updates events in the configured calendar from spreadsheet rows.
 * @see https://developers.google.com/calendar/api/v3/reference/events/insert
 * @see https://developers.google.com/calendar/api/v3/reference/events/patch
 */
function createorUpdateEvents() {
  const lock = LockService.getDocumentLock();
  if (!lock || !lock.tryLock(5000)) {
    throw new Error("Cannot lock this spreadsheet. Another import may already be running.");
  }
  try {
    importRows_();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function insertAndSaveId_(event, calendarId, sheet, rowNumber, idColumn) {
  let created;
  try {
    created = Calendar.Events.insert(event, calendarId);
  } catch (error) {
    console.error("Row " + rowNumber + ": insert failed. " + error.message);
    return;
  }
  if (!created || typeof created.id !== "string" || !created.id.trim()) {
    console.error("Row " + rowNumber + ": Calendar returned no valid ID. Check Calendar before importing again.");
    return;
  }

  try {
    sheet.getRange(rowNumber, idColumn).setValue(created.id);
    // Catch deferred Sheets errors while we still know the row and Calendar ID.
    SpreadsheetApp.flush();
  } catch (error) {
    console.error("Row " + rowNumber + ": created event " + created.id +
      ", but ID write-back failed. Restore the ID before importing again. " + error.message);
  }
}

function importRows_() {
  const { sheet, calendarId, timeZone, columns } = syncContext_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const events = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

  // Count IDs before writing so even the first occurrence of a duplicate is skipped.
  const idCounts = new Map();
  for (const shift of events) {
    const id = String(shift[columns.id] ?? "").trim();
    if (id) idCounts.set(id, (idCounts.get(id) || 0) + 1);
  }

  for (const [index, shift] of events.entries()) {
    if (shift.every(isBlankCell_)) continue;
    const rowNumber = index + 2;
    const eventID = String(shift[columns.id] ?? "");
    const title = shift[columns.title];
    const startTime = shift[columns.start];
    const endTime = shift[columns.end];
    const color = shift[columns.color];

    const errors = [];
    if (eventID !== eventID.trim()) errors.push("id contains surrounding whitespace");
    if (idCounts.get(eventID.trim()) > 1) errors.push("duplicate id");
    if (isBlankCell_(title)) errors.push("title is required");
    if (!isValidDate_(startTime)) errors.push("start must be a valid date");
    if (!isValidDate_(endTime)) errors.push("end must be a valid date");
    if (isValidDate_(startTime) && isValidDate_(endTime) && endTime <= startTime) {
      errors.push("end must be after start");
    }
    if (!isBlankCell_(color) && !/^(?:[1-9]|10|11)$/.test(String(color))) {
      errors.push("color must be an ID from 1 to 11");
    }
    if (errors.length) {
      for (const message of errors) console.error("Row " + rowNumber + ": " + message);
      continue;
    }

    const event = {
      summary: String(title),
      description: String(shift[columns.description] ?? ""),
      start: { dateTime: startTime.toISOString(), timeZone },
      end: { dateTime: endTime.toISOString(), timeZone },
    };
    if (!isBlankCell_(color)) event.colorId = String(color);

    if (!eventID) {
      insertAndSaveId_(event, calendarId, sheet, rowNumber, columns.id + 1);
      continue;
    }

    updateEvent_(event, calendarId, eventID, rowNumber);
  }
}

/** Keep the original ID for reconciliation if an update fails. */
function updateEvent_(event, calendarId, eventID, rowNumber) {
  try {
    const reason = checkUpdateTarget_(calendarId, eventID);
    if (reason) {
      console.error("Row " + rowNumber + " (ID " + eventID + "): skipped " + reason);
      return;
    }
    Calendar.Events.patch(event, calendarId, eventID);
  } catch (error) {
    const message = String(error?.message || error);
    const code = Number(error?.details?.code || error?.code);
    let reason = "update failed";
    if (code === 404 || code === 410 || /not found|gone|deleted/i.test(message)) {
      reason = "event not found";
    } else if (code === 401 || code === 403 || /forbidden|permission|access denied|unauthorized/i.test(message)) {
      reason = "access denied";
    }
    console.error("Row " + rowNumber + " (ID " + eventID + "): " + reason + " — " + message);
  }
}

/** Only ordinary, non-recurring timed events map to the sheet's managed fields. */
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

/** Resolve only exact API IDs. Never infer an ID from an iCalUID. */
function checkUpdateTarget_(calendarId, id) {
  const target = Calendar.Events.get(calendarId, id);
  if (!target || target.id !== id || target.status === "cancelled") {
    throw new Error("Unresolved event ID. Reconcile the row with Calendar.");
  }
  return unsupportedReason_(target);
}

/**
 * Writes calendar events in the configured date range to columns A–F of the sheet.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range#setValues(Object)
 */
function exportCalendarEventsToSheet() {
  const { sheet, calendarId, columns, from, to } = syncContext_();
  const query = {
    timeMin: from.toISOString(),
    timeMax: to.toISOString(),
    singleEvents: true,
    orderBy: "startTime",
  };
  const data = [];
  do {
    const page = Calendar.Events.list(calendarId, query);
    for (const event of page.items || []) {
      const reason = unsupportedReason_(event);
      if (reason) {
        console.log("Skipping " + reason + " (ID " + event.id + ")");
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

  // Wait for every page so a failed request cannot leave a partial export.
  if (!data.length) return;
  const overlap = Math.min(data.length, sheet.getLastRow() - 1);
  if (overlap > 0) {
    const ids = new Set(data.map(row => row[columns.id]));
    const existing = sheet.getRange(2, columns.id + 1, overlap, 1).getValues();
    const conflicts = [];
    existing.forEach(([id], index) => {
      if (id !== "" && !ids.has(String(id))) conflicts.push("Row " + (index + 2) + ": " + id);
    });
    if (conflicts.length) {
      throw new Error("Export stopped. Reconcile IDs absent from this export: " + conflicts.join(", "));
    }
  }
  sheet.getRange(2, 1, data.length, 6).setValues(data);
}

/*
 * Menu
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("Sync Data with Calendar")
    .addItem("Export Calendar Events to Sheet", "exportCalendarEventsToSheet")
    .addItem("Import Data from Sheet to Calendar", "createorUpdateEvents")
    .addSeparator()
    .addSubMenu(
      ui.createMenu("About").addItem("Documentation", "showDocumentation")
    )
    .addToUi();
}

function showDocumentation() {
  var htmlOutput = HtmlService.createHtmlOutput(
    '<p>For more info, visit <a href="https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer" target="_blank">this link</a>.'
  );
  var ui = SpreadsheetApp.getUi();
  ui.showModalDialog(htmlOutput, "Documentation");
}

function closeDialog() {
  google.script.host.close();
}
