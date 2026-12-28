/**
 * @rspreadsheet/react — Public Entry Point
 * Licensed under MIT OR Apache-2.0.
 */

export { RSpreadsheet } from './RSpreadsheet.js';

export {
  useRSpreadsheet,
  useSheetCollabStatus,
  useSheetSelection,
} from './hooks.js';

export type {
  CellChangeEvent,
  ExportEvent,
  HyperlinkOpenEvent,
  PrintRequestEvent,
  CellCoord,
  CellRange,
  CellSnapshot,
  GridDisplayMode,
  LanCollabOptions,
  PluginRegistry,
  RSpreadsheetElement,
  RSpreadsheetErrorEvent,
  RSpreadsheetHandle,
  RSpreadsheetLocale,
  RSpreadsheetPlugin,
  RSpreadsheetProps,
  SaveWarningEvent,
  SelectionChangeEvent,
  SheetBackend,
  SheetChangeEvent,
  SheetCollabStatus,
  SheetSelectionState,
  SheetTabInfo,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncAuthConfig,
  SyncConnectionState,
  SyncPeerPresence,
  SyncSessionConfig,
  ThemePreference,
  UnsupportedContentReport,
  UseRSpreadsheetResult,
} from './types.js';
