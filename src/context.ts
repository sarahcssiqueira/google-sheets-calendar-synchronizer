// Check the existing JavaScript boundary without emitting a runtime wrapper.
type SyncContextContract<T extends {
  sheet: GoogleAppsScript.Spreadsheet.Sheet;
  calendarId: string;
  timeZone: string;
  from: Date;
  to: Date;
}> = T;

type ValidatedSyncContext = SyncContextContract<ReturnType<typeof syncContext_>>;
