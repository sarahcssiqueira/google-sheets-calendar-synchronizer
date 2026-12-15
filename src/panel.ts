declare const SIDEBAR_HTML: string;
type PanelTarget = { sheetId: number; revision: string };
type DateRange = { startDate: string; endDate: string };

/**
 * Open the embedded settings form without adding files to the bound script.
 * @see https://developers.google.com/apps-script/guides/dialogs
 * @preserve
 */
function showSyncSettings() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(SIDEBAR_HTML).setTitle("Sync settings"));
}

// UTC here is a calendar-day counter. Only validateWindow_ converts to local instants.
function shiftDay_(value: string, offset: number) {
  const date = new Date(value + "T00:00:00Z");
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
function getSyncPreset(preset: string, timeZone: string) {
  new Intl.DateTimeFormat("en", { timeZone });
  const today = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd");
  const date = new Date(today + "T00:00:00Z");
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

function panelState_(sheet: Sheet) {
  let saved: TabSettings | null = null;
  let invalid = false;
  try {
    saved = readSettings_(sheet);
  } catch (error) {
    if (!(error instanceof InvalidSettingsError)) throw error;
    // Keep reset reachable without allowing fallback sync on corrupted settings.
    invalid = true;
  }
  const sheetName = sheet.getName();
  const manual = !invalid && sheetName === SYNC_CONFIG.sheetName && SYNC_CONFIG.calendarId !== "YOUR CALENDAR ID";
  const calendarId = saved?.calendarId ?? (manual ? SYNC_CONFIG.calendarId : "");
  const { timeZone, startDate, endDate } = saved ?? SYNC_CONFIG;
  return {
    sheetId: sheet.getSheetId(), sheetName, invalid, saved: !!saved || invalid, calendarId, timeZone,
    startDate, endDate: shiftDay_(endDate, -1), showStatus: saved?.showStatus ?? false,
    revision: JSON.stringify([sheetName, saved, invalid, calendarId, timeZone, startDate, endDate]),
  };
}

function checkPanel_(target: PanelTarget, sheet: Sheet) {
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

function changePanel_(target: PanelTarget, change: (sheet: Sheet) => void) {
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
function saveSyncPanel(input: PanelTarget & TabSettings) {
  return changePanel_(input, sheet => saveSettings_(sheet, {
    ...input, endDate: shiftDay_(input.endDate, 1),
  }));
}

/**
 * Reset the current tab only if the sidebar still refers to its latest settings.
 * @see https://developers.google.com/apps-script/reference/properties/properties
 * @preserve
 */
function resetSyncPanel(target: PanelTarget) {
  return changePanel_(target, resetSettings_);
}

/**
 * Export the confirmed inclusive range once without changing the saved defaults.
 * @see https://developers.google.com/calendar/api/v3/reference/events/list
 * @preserve
 */
function exportSyncRange(input: PanelTarget & DateRange) {
  return runSync_("Export", result => exportEvents_(result, input), false);
}
