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
