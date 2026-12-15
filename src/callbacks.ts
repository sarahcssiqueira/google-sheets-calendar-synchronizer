// Apps Script invokes these entry points by name, without arguments.
type MenuCallback<T extends () => void> = T;
type SyncCallbacks = MenuCallback<
  | typeof onOpen
  | typeof createorUpdateEvents
  | typeof importFromSheetMenu
  | typeof exportCalendarEventsToSheet
  | typeof importSelectedRows
  | typeof createSyncTemplate
  | typeof showSyncSettings
  | typeof showDocumentation
>;
