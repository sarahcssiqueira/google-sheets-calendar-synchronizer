class InvalidSettingsError extends Error {}

interface TabSettings {
  calendarId: string;
  timeZone: string;
  startDate: string;
  endDate: string;
  showStatus: boolean;
}

/**
 * Scope shared settings to a tab even when its name changes.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#getSheetId()
 * @preserve
 */
function settingsKey_(sheet: Sheet) {
  return "calendar-sync.tab." + sheet.getSheetId();
}

/**
 * Validate stored and incoming settings and discard fields outside the shared schema.
 * @see https://developers.google.com/apps-script/guides/properties
 * @preserve
 */
function checkedSettings_(value: TabSettings): TabSettings {
  const { calendarId, timeZone, startDate, endDate, showStatus } = value;
  if (typeof calendarId !== "string" || !calendarId || /\s/.test(calendarId) ||
      calendarId === "primary" || typeof showStatus !== "boolean") {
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
function readSettings_(sheet: Sheet): TabSettings | null {
  const raw = PropertiesService.getDocumentProperties()!.getProperty(settingsKey_(sheet));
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
function hasSyncRows_(sheet: Sheet) {
  const count = sheet.getLastRow() - 1;
  return count > 0 && !sheet.getRange(2, 1, count, 6).isBlank();
}

/**
 * Save settings shared by all editors after checking the current editor's access.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function saveSettings_(sheet: Sheet, settings: TabSettings) {
  const next = checkedSettings_(settings);
  const manual = sheet.getName() === SYNC_CONFIG.sheetName ? SYNC_CONFIG.calendarId : null;
  const current = readSettings_(sheet)?.calendarId ?? manual;
  if (next.calendarId !== current && hasSyncRows_(sheet)) {
    throw new Error("Choose a new empty tab to connect a different calendar.");
  }
  assertCalendarAccess_(next.calendarId, false);
  PropertiesService.getDocumentProperties()!.setProperty(settingsKey_(sheet), JSON.stringify(next));
}

/**
 * Remove only the active tab's preferences when the fallback target is safe.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function resetSettings_(sheet: Sheet) {
  if (hasSyncRows_(sheet)) {
    const saved = readSettings_(sheet);
    if (saved && saved.calendarId !== SYNC_CONFIG.calendarId) {
      throw new Error("Reset could redirect existing rows. Back up and clear the tab first.");
    }
  }
  PropertiesService.getDocumentProperties()!.deleteProperty(settingsKey_(sheet));
}

/**
 * Return readable calendars including hidden entries, retaining IDs for duplicate names.
 * @see https://developers.google.com/calendar/api/v3/reference/calendarList/list
 * @preserve
 */
function listCalendars_() {
  const calendars: { id: string; name: string; accessRole: string }[] = [];
  let pageToken: string | undefined;
  do {
    const page = Calendar!.CalendarList.list({ minAccessRole: "reader", showHidden: true, pageToken });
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
function assertCalendarAccess_(id: string, write: boolean) {
  let entry;
  try {
    entry = Calendar!.CalendarList.get(id);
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
