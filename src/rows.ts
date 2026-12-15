/**
 * Creates a new tab using the configured A–F layout without modifying existing tabs.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet#insertSheet(String)
 * @see https://developers.google.com/apps-script/reference/spreadsheet/data-validation-builder
 * @preserve
 */
function createSyncTemplate(): void {
  const columns = SYNC_CONFIG.columns;
  validateColumns_(columns);
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const names = new Set(book.getSheets().map(sheet => sheet.getName().toLowerCase()));
  let name = "Events";
  for (let n = 2; names.has(name.toLowerCase()); n++) name = "Events " + n;
  const sheet = book.insertSheet(name);
  const labels: Record<keyof Columns, string> = {
    id: "Event ID", title: "Title", start: "Start", end: "End", description: "Description", color: "Color",
  };
  const headers: string[] = [];
  for (const field of Object.keys(labels) as (keyof Columns)[]) headers[columns[field]] = labels[field];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.getRange(1, columns.id + 1).setNote(
    "Calendar assigns event IDs. Leave blank for new events. Clearing an existing ID can create a duplicate."
  );
  const cells = (column: number) => sheet.getRange(2, column + 1, sheet.getMaxRows() - 1, 1);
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
function selectedRows_(sheet: Sheet): Set<number> {
  const rows = new Set<number>();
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

type RowOutcome = "Created" | "Updated" | "Skipped" | "Failed" | "Exported";

/**
 * Records historical outcomes in a dedicated column. Leaves manual edits and formulas alone.
 * @see https://developers.google.com/apps-script/reference/spreadsheet/sheet#insertColumnAfter(Integer)
 * @see https://developers.google.com/apps-script/reference/spreadsheet/range#getFormula()
 * @preserve
 */
function statusWriter_(sheet: Sheet, warn: (message: string) => void = message => console.error(message)) {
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
  return (row: number, outcome: RowOutcome) => {
    if (column < 0) return;
    try {
      if (!column) column = findColumn();
      const cell = sheet.getRange(row, column);
      const current = cell.getValue();
      const previous = /^(Created|Updated|Skipped|Failed|Exported) · \d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/;
      if (cell.getFormula() || cell.isPartOfMerge() || (current !== "" && !previous.test(String(current)))) {
        warn("Row " + row + ": occupied sync history cell left unchanged.");
        return;
      }
      cell.setValue(outcome + " · " + new Date().toISOString());
    } catch (error) {
      column = -1;
      console.error(error);
      warn("Sync history unavailable from row " + row + ". Check column permissions.");
    }
  };
}
