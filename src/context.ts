type Columns = Record<"id" | "title" | "start" | "end" | "description" | "color", number>;
type Sheet = GoogleAppsScript.Spreadsheet.Sheet;
type ExportRow = (string | Date)[];
type CalendarResource = GoogleAppsScript.Calendar.Schema.Event;
type ManagedEvent = {
  summary: string;
  description: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  colorId?: string;
};

interface ListQuery {
  timeMin: string;
  timeMax: string;
  orderBy: "startTime";
  singleEvents: boolean;
  pageToken?: string;
}

interface SyncContext {
  saved: TabSettings | null;
  sheet: Sheet;
  calendarId: string;
  timeZone: string;
  columns: Columns;
  from: Date;
  to: Date;
}

type Operation = "Import" | "Export";

interface SyncResult {
  created: number;
  updated: number;
  exported: number;
  skipped: number;
  failed: number;
  recovery: string[];
  details: string[];
  stopped?: string;
  pending?: number;
}

// Provided by HTML Service in the browser for the legacy closeDialog callback.
declare const google: { script: { host: { close(): void } } };
