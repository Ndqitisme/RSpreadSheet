/**
 * @rspreadsheet/core — Self-Contained Soft-UI `<r-spreadsheet>` Web Component & Headless Controller
 *
 * - Consumes `@rspreadsheet/theme` (`resolveThemeTokens`, `toRustThemeArgs`, `getPeerPresenceColor`,
 *   `renderIconSvg`), `@rspreadsheet/plugin-sdk` (`PluginRegistry`), and optional `@rspreadsheet/collab`
 *   (`SyncAdapterSession` / `LanCollabClient`).
 * - Supports `theme="light"|"dark"|"auto"`, `mode="sheet"|"table"|"viewer"`, `locale="vi-VN"|"en-US"|"zh-CN"`,
 *   `compact-toolbar`, `readonly`, and `viewer`.
 * - Safe to import in headless Node.js (`node --test`, SSR) where `HTMLElement` / `customElements` do not exist.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  getPeerPresenceColor,
  relativeLuminance,
  renderIconSvg,
  resolveThemeTokens,
  toRustThemeArgs,
  type CanvasThemeOverrides,
  type CanvasThemeTokens,
  type IconName,
  type ThemeMode,
} from '@rspreadsheet/theme';
import {
  PluginRegistry,
  type CellCoord,
  type CellRange,
  type ContextMenuTarget,
  type FunctionAutocompleteEntry,
  type RSpreadsheetPlugin,
  type SyncAdapterSession,
  type SyncConnectionState,
  type SyncErrorPayload,
  type SyncPeerPresence,
  type SyncSessionConfig,
  type UiSlotActionContext,
} from '@rspreadsheet/plugin-sdk';
import { localizeWasmEngineErrorMessage } from './engine-errors.js';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  colIndexToLetters,
  detectBrowserLocale,
  formatNumberForLocale,
  getLocaleMetadata,
  getNumberCulture,
  normalizeRange,
  normalizeSupportedLocale,
  resolveInitialLocale,
  type ClipboardSerializedPayload,
  type SupportedLocaleCode,
  type SupportedLocaleId,
} from './clipboard.js';
import { escapeHtml } from './html-escape.js';
import {
  getLoadedLocalePack,
  isLocalePackLoaded,
  loadLocalePack,
  localize,
} from './locales/loader.js';
import { createLocalePickerPopover } from './locales/picker.js';
import {
  EMPTY_UNSUPPORTED_CONTENT_REPORT,
  PASTE_ALL,
  normalizeUnsupportedContentReport,
  type BackendSheetChangeNotification,
  type CellStylePatch,
  type GridDisplayMode,
  type SheetBackend,
  type SheetEdit,
  type UnsupportedContentReport,
} from './backend.js';
import { createDefaultSheetBackend } from './default-backend.js';
import { downloadFile, type ExportFormat } from './download.js';
import { deleteVisibleRows } from './filtered-rows.js';
import { CanvasViewportRenderer } from './canvas-renderer.js';
import { CellPrompt } from './cell-prompt.js';
import { filterRange } from './features/data-range.js';
import { showDialog, type DialogSpec } from './features/dialog.js';
import { iconFilterPanel } from './features/filter-icons.js';
import { conditionEntry, openCondition } from './features/filter.js';
import { FILL_OPTIONS } from './features/fill.js';
import { canFollow, findPlace, type Place } from './features/links.js';
import { whenChartsCanPrint, withCharts } from './charts/print.js';
import { DELETE_CHART, EDIT_CHART, editChart } from './features/on-demand.js';
import { quickSort } from './features/sort.js';
import { validationAlertDialog } from './features/validation-alert.js';
import {
  featureById,
  featuresFor,
  type Feature,
  type FeatureHost,
  type FeatureMenu,
  type Localized,
} from './features/index.js';
import type { HyperlinkTarget } from './rules.js';
import {
  SpreadsheetInputController,
  commandForKey,
  neighbourSheet,
  toggleFormulaReferenceLock,
  type FillAction,
  type GridKeyEventLike,
  type InputSelectionAndEditSnapshot,
  type SelectionInfo,
} from './input-controller.js';
import {
  DEFAULT_PRINT_PAGE_SETUP,
  EMPTY_PRINT_PLAN_SUMMARY,
  formatPrintAreaA1,
  mergePrintPageSetup,
  repeatedRowsChoice,
  type PrintPageSetup,
  type PrintPlanSummary,
  type PrintRenderOverride,
} from './print.js';
import {
  NO_MANUAL_BREAKS,
  hasManualBreaks,
  insertPageBreaks,
  movePageBreak,
  removePageBreaks,
  type PageBreakDrop,
  type SetupPatch,
} from './page-breaks.js';
import {
  EXCEL_STANDARD_SWATCHES,
  EXCEL_THEME_SWATCHES,
  buildSpreadsheetShadowCss,
  extractFormulaFunctionPrefix,
  formatCollabProtocolMismatchError,
  formatCollabRejectedOpError,
  formatSheetNameList,
  formatUnsupportedContentItems,
  getChromeMessages,
  getFormulaParameterHint,
  queryFormulaAutocomplete,
  safeRenderIcon,
  shortcutText,
  type ChromeMessages,
} from './chrome.js';
import type { FormulaParameterHint } from './formula-catalog.js';
import {
  formatSheetPrefixForFormula,
  getFormulaRefColor,
  parseFormulaReferences,
  type FormulaRefHighlight,
  type FormulaRefToken,
} from './formula-refs.js';
import {
  renderSpreadsheetRibbon,
  type HostActionId,
  type HostLanState,
  type PluginToolbarButtonSpec,
  type RibbonTabId,
  type ScrollableStripBinding,
} from './ribbon-builder.js';
import {
  bindRibbonScrollableStrip,
  hasCoarsePointer,
  fitRibbonDensity,
} from './ribbon-overflow.js';
import {
  bindOverlayMotion,
  flashBlock,
  glideIndicator,
  indicatorBox,
  settleFigure,
  settleTabs,
  tabPositions,
  turnIcon,
} from './motion.js';
import type { GridPointerEventLike } from './input-controller.js';
import { bindTouchGestures, type TouchPoint } from '@rspreadsheet/theme';
import { loadCollab, loadedExtras, loadExtras, withExtras } from './lazy-extras.js';
import type { OutlineGutter } from './outline-gutter.js';
import {
  FONT_SIZE_STEPS,
  RIBBON_BAR_PARTS,
  type HostFileMenuItem,
  type RibbonBarItem,
} from './ribbon-dom.js';
import {
  stepExcelFontSizePt,
  stepExcelNumberFormatDecimals,
} from './number-format-step.js';

/** Well below the largest frame a collaboration server accepts (16 MiB). */
const MAX_DELTA_BYTES = 4 * 1024 * 1024;
/** Error code of the RSWS protocol for protocol/handshake incompatibility. */
const INVALID_PROTOCOL = 1001;
/** Error code of the RSWS protocol when an incoming op payload is malformed. */
const MALFORMED_FRAME = 1002;
/** Error code of the RSWS protocol when an incoming op exceeds the 16 MiB frame ceiling. */
const FRAME_TOO_LARGE = 1003;
/** Error code of the RSWS protocol for a change by someone who may only read. */
const FORBIDDEN_WRITE = 2004;
/** Error code of the RSWS protocol when the server fails to persist the room's `.xlsx` file. */
const SAVE_FAILED = 4001;
/** Error code of the RSWS protocol when oversized attachments are omitted from live room sync. */
const ATTACHMENTS_OMITTED = 4002;

/**
 * Synchronizes a Zoom `<select>` (`statusZoomSelectEl` or `ribbon-zoom`) to `pct` without ever
 * leaving `selectedIndex === -1` (blank select) or accumulating duplicate custom `<option>` nodes.
 */
function syncZoomSelectValue(select: HTMLSelectElement | null | undefined, pct: number): void {
  if (!select) return;
  const val = String(pct);
  const customOpt = select.querySelector<HTMLOptionElement>('option[data-custom-zoom="true"]');
  let hasStandard = false;
  for (let i = 0; i < select.options.length; i++) {
    const opt = select.options[i]!;
    if (opt !== customOpt && opt.value === val) {
      hasStandard = true;
      break;
    }
  }
  if (hasStandard) {
    customOpt?.remove();
  } else if (customOpt) {
    customOpt.value = val;
    customOpt.textContent = `${val}%`;
  } else {
    const doc = select.ownerDocument ?? (typeof document !== 'undefined' ? document : null);
    if (doc) {
      const opt = doc.createElement('option');
      opt.value = val;
      opt.textContent = `${val}%`;
      opt.dataset['customZoom'] = 'true';
      opt.setAttribute('data-custom-zoom', 'true');
      select.appendChild(opt);
    }
  }
  if (select.value !== val) {
    select.value = val;
  }
}

function stripTrailingShortcut(label: string): string {
  return label.replace(/\s*\((?:Ctrl|Cmd|Shift|Alt|[⌥⇧⌘])[^)]+\)\s*$/i, '').trim();
}

export type ThemePreference = 'light' | 'dark' | 'auto';
export type ElementDisplayMode = GridDisplayMode | 'viewer';
export type SpreadsheetViewMode = 'normal' | 'page-break' | 'page-layout';

export interface RSpreadsheetControllerOptions {
  readonly backend?: SheetBackend;
  readonly plugins?: PluginRegistry;
  readonly theme?: ThemePreference;
  readonly mode?: ElementDisplayMode;
  readonly viewer?: boolean;
  readonly locale?: SupportedLocaleId;
  readonly systemPrefersDark?: boolean;
  readonly onUiInvalidate?: () => void;
  /** Invoked when dynamic overlays (peer presence) change and only an overlay repaint is needed. */
  readonly onOverlayInvalidate?: () => void;
  readonly onSheetChange?: (event: BackendSheetChangeNotification) => void;
  /** The workbook changed, through the UI, the API, Undo or another user. */
  readonly onEdit?: (edit: SheetEdit) => void;
  /** The workbook refused an edit asked for in the UI. */
  readonly onEditError?: (err: unknown) => void;
  /** The collaboration server refused something after the session was joined. */
  readonly onCollabError?: (err: SyncErrorPayload) => void;
}

/**
 * Platform-independent spreadsheet orchestrator linking `SheetBackend`, `PluginRegistry`,
 * `SyncAdapterSession` (`@rspreadsheet/collab`), `PrintPageSetup`, and theme/locale resolution.
 * Testable 100% in headless Node.js as well as driving `<r-spreadsheet>` in the browser.
 */
export class RSpreadsheetController {
  private _backend: SheetBackend;
  readonly plugins: PluginRegistry;

  private _themePref: ThemePreference;
  private _systemDark: boolean;
  private _resolvedTokens: CanvasThemeTokens;
  private _mode: GridDisplayMode;
  private _locale: SupportedLocaleId;
  private _printSetup: PrintPageSetup = { ...DEFAULT_PRINT_PAGE_SETUP };

  private collabSession: SyncAdapterSession | null = null;
  private collabUnsub: (() => void) | null = null;
  private ownsCollabSession = false;
  private backendUnsub: (() => void) | null = null;
  readOnly = false;
  private _syncState: SyncConnectionState = 'disconnected';
  private _unsyncedRejectedCount = 0;
  private _activePeers: readonly SyncPeerPresence[] = [];
  private _localPeerId = 1;
  private _localColorSlot = 0;
  private _localDisplayName = 'User';

  private searchGeneration = 0;
  private readonly onUiInvalidate?: () => void;
  private readonly onOverlayInvalidate?: () => void;
  private readonly onSheetChange?: (event: BackendSheetChangeNotification) => void;
  private readonly onEdit?: (edit: SheetEdit) => void;
  private readonly onEditError?: (err: unknown) => void;
  private readonly onCollabError?: (err: SyncErrorPayload) => void;

  constructor(options: RSpreadsheetControllerOptions = {}) {
    this._locale = resolveInitialLocale(options.locale);
    this._printSetup = { ...DEFAULT_PRINT_PAGE_SETUP };
    const isViewer = Boolean(options.viewer) || options.mode === 'viewer';
    this._mode = options.mode === 'table' ? 'table' : 'sheet';
    this._themePref = options.theme ?? 'light';
    this._systemDark = Boolean(options.systemPrefersDark);
    this.readOnly = isViewer;

    this.plugins =
      options.plugins ??
      new PluginRegistry({
        getLocaleId: () => this._locale,
        getThemeMode: () => this.effectiveThemeMode,
      });

    this._backend =
      options.backend ??
      createDefaultSheetBackend({
        localeId: this._locale,
        mode: this._mode,
      });
    this._backend.setLocale(this._locale);
    this._backend.setDisplayMode(this._mode);
    this._backend.attachPluginRegistry(this.plugins);

    this._resolvedTokens = this.computeThemeTokens();
    this.pushThemeToBackend();
    if (options.onUiInvalidate) {
      this.onUiInvalidate = options.onUiInvalidate;
    }
    if (options.onOverlayInvalidate) {
      this.onOverlayInvalidate = options.onOverlayInvalidate;
    }
    if (options.onSheetChange) {
      this.onSheetChange = options.onSheetChange;
    }
    if (options.onEdit) this.onEdit = options.onEdit;
    if (options.onEditError) this.onEditError = options.onEditError;
    if (options.onCollabError) this.onCollabError = options.onCollabError;
    this.bindBackendSubscriptions(this._backend);

    this.plugins.on('registered', () => {
      this._backend.attachPluginRegistry(this.plugins);
      this.refreshTheme();
      this.onUiInvalidate?.();
    });
    this.plugins.on('unregistered', () => {
      this._backend.attachPluginRegistry(this.plugins);
      this.refreshTheme();
      this.onUiInvalidate?.();
    });
  }

  private bindBackendSubscriptions(target: SheetBackend): void {
    this.backendUnsub?.();
    const unsubSheets = target.subscribeSheetChanges?.((ev) => {
      this.onUiInvalidate?.();
      this.onSheetChange?.(ev);
    });
    const unsubEdits = target.subscribeEdits?.((edit) => {
      // Another file is another workbook, not a change to the shared one.
      if (edit.kind === 'load') this.detachCollabSession();
      else if (edit.kind !== 'remote-delta') this.queueBroadcast();
      this.onEdit?.(edit);
    });
    this.backendUnsub = () => {
      unsubSheets?.();
      unsubEdits?.();
    };
  }

  /**
   * Runs an edit asked for by the user. Does nothing while read-only; a refused edit is reported
   * through `onEditError`.
   */
  edit<T>(run: (backend: SheetBackend) => T): T | undefined {
    if (this.readOnly) return undefined;
    try {
      return run(this._backend);
    } catch (err) {
      if (!this.onEditError) throw err;
      this.onEditError(err);
      return undefined;
    }
  }

  get backend(): SheetBackend {
    return this._backend;
  }

  set backend(next: SheetBackend) {
    this._backend = next;
    next.setLocale(this._locale);
    next.setDisplayMode(this._mode);
    next.attachPluginRegistry(this.plugins);
    this.pushThemeToBackend();
    next.setPeerPresences(this._activePeers);
    this.bindBackendSubscriptions(next);
    this.onUiInvalidate?.();
  }

  get themePreference(): ThemePreference {
    return this._themePref;
  }

  get effectiveThemeMode(): ThemeMode {
    if (this._themePref === 'auto') {
      return this._systemDark ? 'dark' : 'light';
    }
    return this._themePref;
  }

  get themeTokens(): CanvasThemeTokens {
    return this._resolvedTokens;
  }

  get mode(): GridDisplayMode {
    return this._mode;
  }

  get locale(): SupportedLocaleId {
    return this._locale;
  }

  get messages(): ChromeMessages {
    return getChromeMessages(this._locale);
  }

  get printSetup(): PrintPageSetup {
    const sheetIdx = this._backend.getActiveSheetIndex();
    if (typeof this._backend.getSheetPageSetup === 'function') {
      return this._backend.getSheetPageSetup(sheetIdx);
    }
    return this._printSetup;
  }

  get syncState(): SyncConnectionState {
    return this._syncState;
  }

  /** Number of local edits rejected by the collaboration server and quarantined unsynced. */
  get unsyncedRejectedCount(): number {
    return this._unsyncedRejectedCount;
  }

  get activePeers(): readonly SyncPeerPresence[] {
    return this._activePeers;
  }

  /** Name of the user in the shared workbook, blank outside of one. */
  get localDisplayName(): string {
    return this.collabSession ? this._localDisplayName : '';
  }

  registerPlugin(plugin: RSpreadsheetPlugin) {
    return this.plugins.register(plugin);
  }

  setThemePreference(pref: ThemePreference, systemPrefersDark?: boolean): void {
    this._themePref = pref;
    if (systemPrefersDark !== undefined) {
      this._systemDark = systemPrefersDark;
    }
    this.refreshTheme();
  }

  setSystemPrefersDark(prefersDark: boolean): void {
    if (this._systemDark !== prefersDark) {
      this._systemDark = prefersDark;
      if (this._themePref === 'auto') {
        this.refreshTheme();
      }
    }
  }

  refreshTheme(): void {
    this._resolvedTokens = this.computeThemeTokens();
    this.pushThemeToBackend();
    this.onUiInvalidate?.();
  }

  private computeThemeTokens(): CanvasThemeTokens {
    const baseMode = this.effectiveThemeMode;
    let overrides: CanvasThemeOverrides | undefined;
    for (const themeSpec of this.plugins.listThemeOverrides()) {
      if (themeSpec.baseMode === baseMode && themeSpec.canvasTokens) {
        overrides = { ...(overrides ?? {}), ...(themeSpec.canvasTokens as CanvasThemeOverrides) };
      }
    }
    return resolveThemeTokens(baseMode, overrides);
  }

  private pushThemeToBackend(): void {
    const args = toRustThemeArgs(this._resolvedTokens);
    this._backend.setThemeTokens(args.darkMode, args.cellBack, args.cellText, args.gridLine);
  }

  setMode(mode: GridDisplayMode): void {
    this._mode = mode;
    this._backend.setDisplayMode(mode);
    this.onUiInvalidate?.();
  }

  setLocale(localeId: SupportedLocaleId): void {
    const normalized = normalizeSupportedLocale(localeId);
    this._locale = normalized;
    this._backend.setLocale(normalized);
    this.onUiInvalidate?.();
  }

  updatePrintSetup(patch: Partial<PrintPageSetup>): PrintPageSetup {
    this._printSetup = mergePrintPageSetup(this._printSetup, patch);
    if (typeof this._backend.setSheetPageSetup === 'function') {
      this._backend.setSheetPageSetup(this._backend.getActiveSheetIndex(), patch, Date.now());
    }
    this.onUiInvalidate?.();
    return this.printSetup;
  }

  // hygiene-ignore: HYG-DUP-FUNC -- phương thức ủy quyền sang SheetBackend.computePrintPlan
  computePrintPlan(override?: PrintRenderOverride): PrintPlanSummary {
    const sheetIdx = this._backend.getActiveSheetIndex();
    if (typeof this._backend.computePrintPlan === 'function') {
      return this._backend.computePrintPlan(sheetIdx, { locale: this._locale, ...override });
    }
    return EMPTY_PRINT_PLAN_SUMMARY;
  }

  renderPrintPagesHtml(
    startPage = 1,
    endPage = 0,
    workbookTitle = 'RSpreadsheet',
    override?: PrintRenderOverride,
  ): string {
    const sheetIdx = this._backend.getActiveSheetIndex();
    const mergedOverride: PrintRenderOverride = {
      locale: this._locale,
      ...override,
    };
    if (typeof this._backend.renderPrintPagesHtml === 'function') {
      const html = this._backend.renderPrintPagesHtml(
        sheetIdx,
        startPage,
        endPage,
        workbookTitle,
        mergedOverride,
      );
      return withCharts(html, this._backend);
    }
    return '';
  }

  /** Generates paginated vector print HTML that ALWAYS ignores Dark Mode (`#FFFFFF` bg, `#22252A` ink). */
  generatePrintHtml(
    workbookTitle = 'RSpreadsheet',
    setupOverride?: PrintRenderOverride,
  ): string {
    return this.renderPrintPagesHtml(1, 0, workbookTitle, setupOverride);
  }

  getFormulaSuggestions(formulaText: string, caretPos: number): readonly FunctionAutocompleteEntry[] {
    const extracted = extractFormulaFunctionPrefix(formulaText, caretPos);
    if (!extracted) return [];
    return queryFormulaAutocomplete(extracted.prefix, this._locale, this.plugins, 12);
  }

  getFormulaParameterHint(formulaText: string, caretPos: number): FormulaParameterHint | null {
    return getFormulaParameterHint(formulaText, caretPos, this._locale, this.plugins);
  }

  /** Generation-guarded search (blocks stale async/rapid search overwrites). */
  runSearch(
    query: string,
    matchCase = false,
    matchEntireCell = false,
  ): {
    readonly generation: number;
    readonly matches: readonly CellCoord[];
  } {
    const generation = ++this.searchGeneration;
    const sheetIdx = this._backend.getActiveSheetIndex();
    const matches = this._backend.findMatches(sheetIdx, query, matchCase, matchEntireCell);
    if (generation === this.searchGeneration) {
      this._backend.setFindHighlights({
        matches,
        currentIndex: matches.length > 0 ? 0 : -1,
      });
      this.onUiInvalidate?.();
    }
    return { generation, matches };
  }

  /* --------------------------------------------------------------------------
   * LAN Collaboration Wiring (`@rspreadsheet/collab` / `SyncAdapterSession`)
   * -------------------------------------------------------------------------- */

  attachCollabSession(
    session: SyncAdapterSession,
    options: {
      readonly displayName?: string;
      readonly onRemoteMutation?: () => void;
      readonly ownsSession?: boolean;
      readonly suppressHandshakeCollabError?: boolean;
    } = {},
  ): () => void {
    this.detachCollabSession();
    this.collabSession = session;
    this.ownsCollabSession = Boolean(options.ownsSession);
    this._localDisplayName = options.displayName ?? 'User';
    this._syncState = session.state;

    let joined = false;
    let sentSv: Uint8Array = new Uint8Array(0);
    /** Local changes the session has not accepted, oldest first. */
    const outbox: Uint8Array[] = [];
    let sending: Promise<void> | null = null;
    let welcomeReceived = false;

    const refreshPersistedRejectedCount = (notifyIfPresent: boolean): void => {
      if (!session.getRejectedCount) return;
      void session
        .getRejectedCount()
        .then((count) => {
          if (this.collabSession !== session) return;
          const next = count > 0 ? count : 0;
          if (next !== this._unsyncedRejectedCount) {
            this._unsyncedRejectedCount = next;
            this.onUiInvalidate?.();
          }
          if (notifyIfPresent && next > 0) {
            this.onCollabError?.({
              code: 'UNSYNCED_REJECTED_DELTAS',
              message: `${next} previously rejected local change(s) remain saved locally and unsynced.`,
              retryable: false,
              rejectedCount: next,
              localChangeUnsynced: true,
            });
          }
        })
        .catch((err) => {
          console.warn('[rspreadsheet] The rejected local changes could not be counted:', err);
        });
    };

    const collectLocalChanges = (): void => {
      const now = this._backend.collabStateVector();
      if (sameBytes(now, sentSv)) return;
      const deltas = this._backend.collabExportDeltas?.(sentSv, MAX_DELTA_BYTES);
      outbox.push(...(deltas ?? [this._backend.collabExportDelta(sentSv)]));
      sentSv = now;
    };
    const isNonRetryableSendError = (err: unknown): boolean => {
      if (!err || typeof err !== 'object') return false;
      const e = err as { code?: unknown; retryable?: unknown; name?: unknown };
      if (e.retryable === false) return true;
      return (
        e.code === 'FRAME_TOO_LARGE' ||
        e.code === 1003 ||
        e.code === 'MALFORMED_FRAME' ||
        e.code === 1002 ||
        e.code === 'PAYLOAD_TOO_LARGE' ||
        e.code === 'INVALID_ROOM_ID' ||
        e.name === 'RswsProtocolError'
      );
    };
    const sendOutbox = async (): Promise<void> => {
      try {
        while (outbox.length > 0 && this.collabSession === session) {
          try {
            await session.sendDelta(outbox[0]!);
            outbox.shift();
            if (this._syncState !== session.state) {
              this._syncState = session.state;
              this.onUiInvalidate?.();
            }
          } catch (err) {
            if (isNonRetryableSendError(err)) {
              outbox.shift();
              this.onUiInvalidate?.();
              continue;
            }
            throw err;
          }
        }
      } catch {
        this._syncState = 'error';
        this.onUiInvalidate?.();
      } finally {
        sending = null;
      }
    };
    const receive = (delta: Uint8Array, nowMs: number): void => {
      // Collected first: afterwards they could not be told apart from what was received.
      collectLocalChanges();
      const applied = this._backend.collabImportDelta(delta, nowMs);
      sentSv = this._backend.collabStateVector();
      if (applied > 0) options.onRemoteMutation?.();
    };

    this.broadcastLocalChanges = async () => {
      if (!joined || this.collabSession !== session) return;
      collectLocalChanges();
      if (outbox.length > 0) await (sending ??= sendOutbox());
    };

    /** What the room sent cannot be opened here: going on would only look like working together. */
    const endAfter = (step: () => void): void => {
      try {
        step();
      } catch (err) {
        if (this.collabSession !== session) return;
        this.detachCollabSession();
        // A session of the page stays its own to dispose of; it must not go on as if joined.
        if (!options.ownsSession) void Promise.resolve(session.disconnect()).catch(() => {});
        this._syncState = 'error';
        this.onCollabError?.({ code: 'SYNC_FAILED', message: err instanceof Error ? err.message : String(err), retryable: false });
        this.onUiInvalidate?.();
      }
    };

    // The room may answer before the engine has loaded.
    let waiting: Promise<void> | null = null;
    const afterReady = (handle: () => void): void => {
      if (!waiting) {
        endAfter(handle);
        return;
      }
      const turn = waiting.then(() => {
        if (this.collabSession === session) endAfter(handle);
        if (waiting === turn) waiting = null;
      });
      waiting = turn;
    };
    if (this._backend.whenReady) {
      waiting = this._backend.whenReady();
      afterReady(() => {});
    }

    const unsub = session.subscribe({
      onStateChange: (state) => {
        this._syncState = state;
        if (state === 'disconnected' || state === 'error') {
          welcomeReceived = false;
          this._activePeers = [];
          this._backend.setPeerPresences([]);
          if (joined) {
            joined = false;
            sentSv = new Uint8Array(0);
            outbox.length = 0;
            this._backend.collabLeave();
          }
          this.onOverlayInvalidate?.();
        } else if (state === 'reconnecting' && joined) {
          session.updateLocalStateVector?.(this._backend.collabStateVector());
        }
        this.onUiInvalidate?.();
      },
      onWelcome: (info) => {
        welcomeReceived = true;
        afterReady(() => {
          this._localColorSlot = info.colorSlot;
          this._localPeerId = info.assignedPeerId;
          const tzOffset = info.roomTimezoneOffsetMinutes ?? 0;
          const workbook = info.missingDelta?.byteLength ? info.missingDelta : null;
          if (!joined) {
            this._backend.collabJoin(info.assignedPeerId, workbook, Date.now(), tzOffset);
            joined = true;
            sentSv = this._backend.collabStateVector();
            options.onRemoteMutation?.();
          } else {
            this._backend.setRoomTimezoneOffsetMinutes?.(tzOffset, Date.now());
            if (workbook) {
              receive(workbook, Date.now());
            } else {
              options.onRemoteMutation?.();
            }
          }
          this._activePeers = info.activePeers;
          this._backend.setPeerPresences(info.activePeers);
          this.onOverlayInvalidate?.();
          this.onUiInvalidate?.();
          refreshPersistedRejectedCount(false);
          void this.broadcastLocalChanges();
        });
      },
      onDelta: (envelope) =>
        afterReady(() => {
          receive(envelope.delta, envelope.receivedAtMs);
          this.onUiInvalidate?.();
          void this.broadcastLocalChanges();
        }),
      onPresence: (peers) => {
        this._activePeers = peers;
        this._backend.setPeerPresences(peers);
        this.onOverlayInvalidate?.();
        this.onUiInvalidate?.();
      },
      onError: (error) => {
        if (typeof error.rejectedCount === 'number' && error.rejectedCount > 0) {
          this._unsyncedRejectedCount = error.rejectedCount;
          this.onUiInvalidate?.();
        } else if (error.localChangeUnsynced) {
          this._unsyncedRejectedCount += 1;
          this.onUiInvalidate?.();
        }
        const isPreWelcomeProtocolMismatch =
          !options.suppressHandshakeCollabError &&
          (error.code === INVALID_PROTOCOL || error.code === 'UNSUPPORTED_PROTOCOL_VERSION');
        const isRoomNotice =
          error.code === ATTACHMENTS_OMITTED || error.code === 'UNSYNCED_REJECTED_DELTAS';
        if ((joined || welcomeReceived || isRoomNotice || isPreWelcomeProtocolMismatch) && !error.retryable) {
          this.onCollabError?.(error);
        }
      },
    });

    refreshPersistedRejectedCount(true);

    const ownedByController = this.ownsCollabSession;
    this.collabUnsub = () => {
      unsub();
      this._backend.collabLeave();
      if (ownedByController) {
        void Promise.resolve(session.dispose ? session.dispose() : session.disconnect()).catch(
          () => {},
        );
      }
    };

    return () => {
      if (this.collabSession === session) this.detachCollabSession();
    };
  }

  broadcastLocalChanges: () => Promise<void> = async () => {};

  private broadcastQueued = false;

  /** Sends the changes made in the current task together. */
  private queueBroadcast(): void {
    if (this.broadcastQueued || !this.collabSession) return;
    this.broadcastQueued = true;
    queueMicrotask(() => {
      this.broadcastQueued = false;
      void this.broadcastLocalChanges();
    });
  }

  broadcastLocalPresence(activeCell: CellCoord | null, selection: CellRange | null): void {
    if (!this.collabSession || this._syncState !== 'connected') return;
    const sheetIdx = this._backend.getActiveSheetIndex();
    const sheetId = this._backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    this.collabSession.sendPresence({
      peerId: this._localPeerId,
      displayName: this._localDisplayName,
      colorSlot: this._localColorSlot,
      activeSheetId: sheetId,
      ...(activeCell ? { cursor: activeCell } : {}),
      ...(selection ? { selection } : {}),
    });
  }

  async connectViaRegisteredSyncPlugin(
    protocolId: string,
    config: SyncSessionConfig,
    onRemoteMutation?: () => void,
  ): Promise<SyncAdapterSession | null> {
    let session = this.plugins.createSyncSession(protocolId, config);
    if (!session && protocolId === 'rsws-lan') {
      const { LanCollabClient } = await loadCollab();
      session = new LanCollabClient(config, { handshakeTimeoutMs: 4_000 });
    }
    if (!session) return null;
    await this._backend.whenReady?.();

    this.attachCollabSession(session, {
      displayName: config.displayName,
      ownsSession: true,
      suppressHandshakeCollabError: true,
      ...(onRemoteMutation ? { onRemoteMutation } : {}),
    });

    // Fail fast if the initial handshake drops into 'reconnecting' / 'error' before ever reaching 'connected'
    // (prevents infinite background retry hang when user enters an unreachable LAN endpoint).
    let reachedConnected = false;
    let initialFailure: Error | null = null;
    let rejectHandshake: ((err: Error) => void) | null = null;

    const handshakeAbortPromise = new Promise<never>((_resolve, reject) => {
      rejectHandshake = reject;
    });

    const unsubHandshakeWatch = session.subscribe({
      onStateChange: (st) => {
        if (st === 'connected') {
          reachedConnected = true;
        } else if (!reachedConnected && (st === 'reconnecting' || st === 'error')) {
          const err = initialFailure ?? new Error(this.messages.lanConnectError);
          rejectHandshake?.(err);
        }
      },
      onError: (syncErr) => {
        if (!reachedConnected) {
          initialFailure = Object.assign(
            new Error(syncErr.message || this.messages.lanConnectError),
            {
              code: syncErr.code,
              retryable: syncErr.retryable,
              ...(syncErr.clientProtocolVersion !== undefined
                ? { clientProtocolVersion: syncErr.clientProtocolVersion }
                : {}),
              ...(syncErr.serverProtocolVersion !== undefined
                ? { serverProtocolVersion: syncErr.serverProtocolVersion }
                : {}),
              ...(syncErr.upgradeTarget !== undefined
                ? { upgradeTarget: syncErr.upgradeTarget }
                : {}),
            },
          );
          if (!syncErr.retryable) {
            rejectHandshake?.(initialFailure);
          }
        }
      },
    });

    const connectPromise = session.connect(this._backend.collabStateVector());
    // Attach no-op catch so if handshakeAbortPromise settles first and detachCollabSession()
    // disconnects the pending socket, the losing connectPromise never emits UnhandledRejection!
    connectPromise.catch(() => {});

    try {
      await Promise.race([
        connectPromise,
        handshakeAbortPromise,
      ]);
    } catch (err) {
      unsubHandshakeWatch();
      this.detachCollabSession();
      this._syncState = 'error';
      this.onUiInvalidate?.();
      throw err;
    }
    unsubHandshakeWatch();

    if (session.state !== 'connected') {
      this.detachCollabSession();
      this._syncState = 'error';
      this.onUiInvalidate?.();
      throw new Error(this.messages.lanConnectError);
    }
    return session;
  }

  async requeueRejectedCollabChanges(): Promise<number> {
    const session = this.collabSession;
    if (!session?.requeueRejectedDeltas) return 0;
    const moved = await session.requeueRejectedDeltas();
    const remaining = (await session.getRejectedCount?.()) ?? 0;
    if (this.collabSession === session) {
      this._unsyncedRejectedCount = remaining > 0 ? remaining : 0;
      this.onUiInvalidate?.();
    }
    return moved;
  }

  async discardRejectedCollabChanges(): Promise<number> {
    const session = this.collabSession;
    if (!session?.discardRejectedDeltas) return 0;
    const removed = await session.discardRejectedDeltas();
    const remaining = (await session.getRejectedCount?.()) ?? 0;
    if (this.collabSession === session) {
      this._unsyncedRejectedCount = remaining > 0 ? remaining : 0;
      this.onUiInvalidate?.();
    }
    return removed;
  }

  get hasCollabRejectedActions(): boolean {
    const session = this.collabSession;
    return Boolean(session?.requeueRejectedDeltas || session?.discardRejectedDeltas);
  }

  detachCollabSession(): void {
    if (this.collabUnsub) {
      const fn = this.collabUnsub;
      this.collabUnsub = null;
      fn();
    }
    this.collabSession = null;
    this.ownsCollabSession = false;
    this._syncState = 'disconnected';
    this._unsyncedRejectedCount = 0;
    this._activePeers = [];
    this._backend.setPeerPresences([]);
    this.onOverlayInvalidate?.();
    this.onUiInvalidate?.();
  }
}

function resolveHtmlElementBase(): typeof HTMLElement {
  if (typeof HTMLElement !== 'undefined') {
    return HTMLElement;
  }
  const FallbackElement: unknown = class {};
  return FallbackElement as typeof HTMLElement;
}

const SafeHTMLElement: typeof HTMLElement = resolveHtmlElementBase();

interface MenuItem {
  readonly label: string;
  readonly run: () => void;
  readonly icon?: string | undefined;
  readonly shortcut?: string | undefined;
  readonly danger?: boolean | undefined;
  readonly disabled?: boolean | undefined;
  readonly checked?: boolean | undefined;
}
type MenuEntry = MenuItem | 'separator';

/**How long the outcome of a command stays on screen. */
const NOTICE_MS = 6000;

/** Commands whose keys open a search, reload or bookmark the page when the sheet lets them through. */
const KEYS_KEPT_FROM_BROWSER = new Set(['flash-fill', 'fill-right', 'fill-down', 'edit-link']);

/** Portable view snapshot of a document tab (active sheet, per-sheet scroll, zoom, selection & edit draft). */
export interface SpreadsheetViewState {
  readonly activeSheetIndex: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly zoom: number;
  readonly sheetScrolls: Readonly<Record<number, { readonly scrollX: number; readonly scrollY: number }>>;
  /** What was selected on the sheets that are not shown, by sheet id. */
  readonly sheetPlaces?: readonly (readonly [number, InputSelectionAndEditSnapshot])[];
  readonly inputState: InputSelectionAndEditSnapshot | null;
}

export class RSpreadsheetElement extends SafeHTMLElement {
  static get observedAttributes(): readonly string[] {
    return [
      'theme',
      'mode',
      'locale',
      'compact-toolbar',
      'readonly',
      'viewer',
      'hide-app-actions',
      'host-actions',
      'is-share-lan',
      'flat',
    ];
  }

  readonly controller: RSpreadsheetController;
  private renderer: CanvasViewportRenderer | null = null;
  private inputController: SpreadsheetInputController | null = null;
  private reportedSelection = '';

  private rootEl: HTMLDivElement | null = null;
  private toolbarEl: HTMLDivElement | null = null;
  private formulaBarEl: HTMLDivElement | null = null;
  private errorBannerEl: HTMLDivElement | null = null;
  private errorBannerTextEl: HTMLSpanElement | null = null;
  private errorBannerActionsEl: HTMLSpanElement | null = null;
  private errorBannerRetryBtn: HTMLButtonElement | null = null;
  private errorBannerDiscardBtn: HTMLButtonElement | null = null;
  private errorBannerCloseBtn: HTMLButtonElement | null = null;
  private errorBannerSource: 'data' | 'plugin' | 'collab' | 'element' | null = null;
  private errorBannerRecord: { readonly err: unknown; readonly fallbackKey: keyof ChromeMessages } | null = null;
  private nameBoxEl: HTMLInputElement | null = null;
  private lastAddressLabel = 'A1';
  private formulaInputEl: HTMLTextAreaElement | null = null;
  private formulaStatusBadgeEl: HTMLSpanElement | null = null;
  private lastKnownUnshiftedFormulaCount = 0;
  private autocompleteEl: HTMLDivElement | null = null;
  private paramHintEl: HTMLDivElement | null = null;
  private formulaRefsBarEl: HTMLDivElement | null = null;
  private filterViewBarEl: HTMLDivElement | null = null;
  private filterViewInfoEl: HTMLSpanElement | null = null;
  private filterViewExitBtnEl: HTMLButtonElement | null = null;
  private findBarEl: HTMLDivElement | null = null;
  private workspaceEl: HTMLDivElement | null = null;
  private canvasStageEl: HTMLDivElement | null = null;
  private outlineGutter: OutlineGutter | null = null;
  private outlineAskedFor: unknown = null;
  private cellPrompt: CellPrompt | null = null;
  private canvasEl: HTMLCanvasElement | null = null;
  private mirrorEl: HTMLTextAreaElement | null = null;
  private ariaLiveEl: HTMLDivElement | null = null;
  private ariaCellEl: HTMLDivElement | null = null;
  private tabsStripEl: HTMLDivElement | null = null;
  private tabsScrollEl: HTMLDivElement | null = null;
  private tabsPrevBtnEl: HTMLDivElement | null = null;
  private tabsNextBtnEl: HTMLDivElement | null = null;
  private tabsOverflowHandle: ScrollableStripBinding | null = null;
  private allSheetsBtnEl: HTMLButtonElement | null = null;
  private addSheetBtnEl: HTMLButtonElement | null = null;
  private statusRightEl: HTMLDivElement | null = null;
  private statusStaleChipEl: HTMLSpanElement | null = null;
  private statusSyncChipEl: HTMLSpanElement | null = null;
  private statusPeerPillsEl: HTMLSpanElement | null = null;
  private statusAggGroupEl: HTMLSpanElement | null = null;
  private statusAggTextEl: HTMLSpanElement | null = null;
  private statusPluginWidgetsEl: HTMLSpanElement | null = null;
  private statusViewModeGroupEl: HTMLDivElement | null = null;
  private readonly statusViewModeBtns = new Map<SpreadsheetViewMode, HTMLButtonElement>();
  private statusZoomSelectEl: HTMLSelectElement | null = null;
  private lastStatusStaleText = '';
  private lastStatusSyncState = '';
  private lastStatusSyncText = '';
  private lastStatusPeersKey = '';
  private lastStatusAggText = '';
  private lastStatusPluginsKey = '';
  private overlayLayerEl: HTMLDivElement | null = null;
  private loadingOverlayEl: HTMLDivElement | null = null;
  private loadingTitleEl: HTMLDivElement | null = null;
  private loadingPhaseEl: HTMLDivElement | null = null;
  private loadingBarEl: HTMLDivElement | null = null;
  private loadingPctEl: HTMLSpanElement | null = null;
  private loadingShowTimer: ReturnType<typeof setTimeout> | null = null;
  private loadingDepth = 0;
  private loadingCustomLabel = '';
  private fileInputEl: HTMLInputElement | null = null;

  private resizeObserver: ResizeObserver | null = null;
  private ribbonOverflowHandle: ScrollableStripBinding | null = null;
  private readonly selectionListeners = new Set<() => void>();
  private selectionListenersQueued = false;
  private lastFindQuery = '';
  private darkMediaQuery: MediaQueryList | null = null;
  private reducedMotionQuery: MediaQueryList | null = null;
  private readonly cleanupFns: (() => void)[] = [];
  private activeFormulaResizeCleanup: (() => void) | null = null;
  private activeParamHintDragCleanup: (() => void) | null = null;
  private paramHintDragOffset: { dx: number; dy: number } | null = null;
  private activeFindDragCleanup: (() => void) | null = null;
  private activeTabDragCleanup: (() => void) | null = null;
  private activeCanvasDragCleanup: (() => void) | null = null;
  private lastFocusedRefEditInput: HTMLInputElement | null = null;
  private cachedStageWidth = 0;
  private cachedStageHeight = 0;
  private animationsPaused = false;
  private focusCrosshairEnabled = false;
  private currentViewMode: SpreadsheetViewMode = 'normal';
  private pageLayoutStageEl: HTMLDivElement | null = null;
  private pageLayoutTrackEl: HTMLDivElement | null = null;
  private pageLayoutHudTextEl: HTMLSpanElement | null = null;
  private pageLayoutHudPrintBtnEl: HTMLButtonElement | null = null;
  private readonly pageLayoutCardMap = new Map<
    number,
    { readonly card: HTMLDivElement; readonly iframe: HTMLIFrameElement; htmlKey: string }
  >();
  private readonly pageLayoutHtmlLru = new Map<string, string>();
  private cachedPageBreakPlan: { key: string; plan: PrintPlanSummary } | null = null;
  private cachedPageLayoutPlan: { key: string; plan: PrintPlanSummary } | null = null;
  private readonly pageBreaksBySheetKey = new Map<string, boolean>();
  private lastPageBreakOverlayKey = '';
  private lastRibbonStateKey = '';
  private aggComputeGeneration = 0;
  private pendingAggTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly recentSwatchColors: string[] = [];
  private ribbonActiveTab: RibbonTabId = 'home';
  private ribbonCollapsedState = false;
  /** The page or the user opened or closed the ribbon: its room no longer decides. */
  private ribbonCollapseChosen = false;
  private hostLanState: HostLanState = { active: false, peers: 0 };
  private customHostFileMenuItems: readonly HostFileMenuItem[] = [];
  private ribbonBarItems: readonly RibbonBarItem[] | null = null;
  private lastRenderedHideAppActions = false;
  private lastRenderedHostActions = false;
  private lastRenderedIsShareLan = false;
  private lastRenderedCompactToolbar = false;
  private lastRenderedToolbarLocale = '';
  private readonly toolbarCmdButtons = new Map<string, HTMLButtonElement>();
  private readonly toolbarCmdSelects = new Map<string, HTMLSelectElement>();
  private lastTabsStructureKey = '';
  private lastTabsActiveIdx = -1;
  private lastTabsPeersKey = '';
  private renderedTabButtons: HTMLButtonElement[] = [];

  private fillSwatchColor = '#FEF3C7';
  private textSwatchColor = '#1D6AD0';
  private acEntries: readonly FunctionAutocompleteEntry[] = [];
  private acSelectedIndex = 0;
  private lastStatusAggAt = 0;
  private acUserNavigated = false;
  private lastParamHintKey = '';
  /** Whether the user folded the list of arguments; until then it is folded where there is little room. */
  private paramHintFoldChosen: boolean | null = null;
  private lastFormulaRefsBarKey = '';
  private lastFormulaHighlightsKey = '';
  private findMatches: readonly CellCoord[] = [];
  private findIndex = -1;
  private lastPopupTrigger: HTMLElement | null = null;
  private noticeEl: HTMLElement | null = null;
  private noticeTimer: ReturnType<typeof setTimeout> | null = null;
  private fillOptionsEl: HTMLElement | null = null;
  private noteEl: HTMLElement | null = null;
  private hoveredCell: CellCoord | null = null;
  private hoveredLink: HyperlinkTarget | null = null;
  private resizeRafId: number | null = null;
  private activeTabRename: {
    readonly sheetId: number;
    readonly sheetIdx: number;
    readonly inputEl: HTMLInputElement;
  } | null = null;
  private chromeSyncQueued = false;
  private handlingFallbackCopy = false;
  private loadBytesGeneration = 0;
  private loadBytesIndicatorActive = false;
  private committingFromFormulaBlur = false;
  private activeSaveWarningCancel: (() => void) | null = null;
  private readonly sheetScrollById = new Map<number, { scrollX: number; scrollY: number }>();
  /** What was selected on each sheet when it was left. */
  private readonly sheetPlaces = new Map<number, InputSelectionAndEditSnapshot>();
  /** Id of the sheet the scroll position belongs to, and of the one the selection belongs to. */
  private scrolledSheet = -1;
  private selectedSheet = -1;
  /** For each step of a workbook's undo history: where it was made. */
  private readonly undoPlaces = new WeakMap<
    SheetBackend,
    { depth: number; readonly steps: { readonly sheet: number; readonly place: InputSelectionAndEditSnapshot }[] }
  >();
  /** Toolbar controls that change the workbook; disabled while read-only. */
  private readonly editControls: (HTMLButtonElement | HTMLSelectElement)[] = [];

  constructor() {
    super();
    const prefersDark =
      typeof window !== 'undefined' && typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-color-scheme: dark)').matches
        : false;

    this.controller = new RSpreadsheetController({
      systemPrefersDark: prefersDark,
      onUiInvalidate: () => this.syncDomChrome(),
      onOverlayInvalidate: () => this.renderer?.invalidateOverlay(),
      onEdit: (edit) => this.handleEdit(edit),
      onEditError: (err) => {
        this.reportUiError('data', err, 'editError');
      },
      onCollabError: (err) => {
        if (err.code === 'UNSYNCED_REJECTED_DELTAS') {
          const count = err.rejectedCount ?? this.controller.unsyncedRejectedCount;
          if (count > 0) {
            this.showCollabUnsyncedBanner(count);
          }
          return;
        }
        const isProtocolMismatch =
          err.code === 'UNSUPPORTED_PROTOCOL_VERSION' ||
          (err.code === INVALID_PROTOCOL &&
            formatCollabProtocolMismatchError(err, this.controller.messages) !== null);
        const fallbackKey: keyof ChromeMessages = isProtocolMismatch
          ? 'syncVersionMismatchUnknown'
          : err.code === FORBIDDEN_WRITE
            ? 'syncRejected'
            : err.code === FRAME_TOO_LARGE
              ? 'syncFrameTooLarge'
              : err.code === MALFORMED_FRAME
                ? 'syncMalformedRejected'
                : err.code === SAVE_FAILED
                  ? 'syncSaveFailed'
                  : err.code === ATTACHMENTS_OMITTED
                    ? 'syncAttachmentsOmitted'
                    : 'syncFailed';
        this.reportUiError('collab', err, fallbackKey);
      },
      onSheetChange: (ev) => {
        if (ev.kind === 'load') {
          this.lastKnownUnshiftedFormulaCount = this.getUnsupportedContent().unshiftedFormulaCount;
        } else if (ev.kind === 'rename' || ev.kind === 'delete') {
          this.checkUnshiftedFormulaIncrease();
        }
        if (this.errorBannerSource === 'data') {
          this.dismissErrorBanner();
        }
        this.syncDomChrome();
        this.inputController?.repositionTextareaMirror();
        this.renderer?.invalidate();
        if (typeof CustomEvent !== 'undefined') {
          this.dispatchEvent(
            new CustomEvent('rs-sheet-change', {
              detail: ev,
              bubbles: true,
            }),
          );
        }
      },
    });
  }

  private reportSelection({ activeCell, primaryRange, extraRanges, addressLabel }: SelectionInfo): void {
    if (typeof CustomEvent === 'undefined') return;
    const sheetIndex = this.backend.getActiveSheetIndex();
    const sheetName = this.backend.listSheets()[sheetIndex]?.name ?? '';
    const detail = { activeCell, primaryRange, extraRanges, addressLabel, sheetIndex, sheetName };
    const key = JSON.stringify(detail);
    if (key === this.reportedSelection) return;
    this.reportedSelection = key;
    this.dispatchEvent(new CustomEvent('rs-selection-change', { detail: structuredClone(detail), bubbles: true }));
  }

  private handleEdit(edit: SheetEdit): void {
    this.cachedPageLayoutPlan = null;
    this.pageLayoutHtmlLru.clear();
    this.notePlaceOfEdit(edit.kind);
    this.placeActiveSheet();
    if (edit.kind !== 'remote-delta' && this.errorBannerSource === 'data') {
      this.dismissErrorBanner();
    }
    if (
      edit.kind === 'structure' ||
      edit.kind === 'sheet' ||
      edit.kind === 'undo' ||
      edit.kind === 'redo'
    ) {
      this.checkUnshiftedFormulaIncrease();
    }
    if (typeof CustomEvent !== 'undefined') {
      const { kind, sheetIndex, row, col } = edit;
      const snapshot =
        kind === 'cell-input' && row !== undefined && col !== undefined
          ? { snapshot: this.backend.getCellSnapshot(sheetIndex, row, col) }
          : {};
      this.dispatchEvent(
        new CustomEvent('rs-cell-change', { detail: { ...edit, ...snapshot }, bubbles: true }),
      );
    }
    this.renderer?.invalidate();
    this.fillOptionsEl?.remove();
    if (this.chromeSyncQueued) return;
    this.chromeSyncQueued = true;
    queueMicrotask(() => {
      this.chromeSyncQueued = false;
      if (!this.inputController) return;
      this.syncDomChrome();
      this.inputController.repositionTextareaMirror();
      this.syncNote();
    });
  }

  private checkUnshiftedFormulaIncrease(): void {
    const report = this.getUnsupportedContent();
    if (report.unshiftedFormulaCount > this.lastKnownUnshiftedFormulaCount) {
      const added = report.unshiftedFormulaCount - this.lastKnownUnshiftedFormulaCount;
      this.lastKnownUnshiftedFormulaCount = report.unshiftedFormulaCount;
      const msg = this.controller.messages.unshiftedFormulaNotice
        .replace('{0}', String(added))
        .replace('{1}', formatSheetNameList(report.unshiftedFormulaSheets));
      this.showErrorMessage(msg);
    } else {
      this.lastKnownUnshiftedFormulaCount = report.unshiftedFormulaCount;
    }
  }

  private refreshFormulaBar(activeCell?: CellCoord | null): void {
    if (!this.formulaInputEl || this.inputController?.isEditing) return;
    this.clearFormulaAssist();
    this.hideAutocomplete();
    const ac =
      activeCell !== undefined ? activeCell : (this.inputController?.currentActiveCell ?? null);
    if (!ac) {
      this.formulaInputEl.value = '';
      if (this.formulaStatusBadgeEl) {
        this.formulaStatusBadgeEl.hidden = true;
        this.formulaStatusBadgeEl.textContent = '';
        this.formulaStatusBadgeEl.title = '';
        delete this.formulaStatusBadgeEl.dataset['kind'];
      }
      return;
    }
    const sheet = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheet, ac.row, ac.col);
    this.formulaInputEl.value = snap.formula ?? snap.editText;
    if (this.formulaStatusBadgeEl) {
      const m = this.controller.messages;
      let text = '';
      let kind = '';
      if (snap.unshiftedFormula) {
        text = m.unshiftedFormulaHint;
        kind = 'unshifted';
      } else if (snap.unparseableFormula) {
        text = m.unparseableFormulaHint;
        kind = 'unparseable';
      } else if (snap.staleExternalFormula) {
        text = m.staleExternalFormulaHint;
        kind = 'stale-external';
      } else if (snap.staleCachedFormula) {
        text = m.staleCachedFormulaHint;
        kind = 'stale-cached';
      } else if (snap.formula && snap.displayText === '#CALC!') {
        text = m.calcErrorHint;
        kind = 'calc-error';
      }
      if (text) {
        this.formulaStatusBadgeEl.textContent = text;
        this.formulaStatusBadgeEl.title = text;
        this.formulaStatusBadgeEl.dataset['kind'] = kind;
        this.formulaStatusBadgeEl.hidden = false;
      } else {
        this.formulaStatusBadgeEl.hidden = true;
        this.formulaStatusBadgeEl.textContent = '';
        this.formulaStatusBadgeEl.title = '';
        delete this.formulaStatusBadgeEl.dataset['kind'];
      }
    }
  }

  private get readOnly(): boolean {
    return this.controller.readOnly;
  }

  private get isViewerMode(): boolean {
    return this.hasAttribute('viewer') || this.getAttribute('mode') === 'viewer';
  }

  private syncViewerMode(): void {
    const isViewer = this.isViewerMode;
    if (this.rootEl) {
      this.rootEl.dataset['viewer'] = isViewer ? 'true' : 'false';
    }
    if (this.toolbarEl) {
      this.toolbarEl.hidden = isViewer;
    }
    if (this.formulaBarEl) {
      this.formulaBarEl.hidden = isViewer;
    }
    if (isViewer) {
      this.hideAutocomplete();
      this.clearFormulaAssist();
    }
    this.syncReadOnly();
    this.renderer?.renderNow();
  }

  /** A whole column spans every row, so row commands there would act on the entire sheet. */
  private get axisCommands(): { readonly rows: boolean; readonly cols: boolean } {
    const scope = this.inputController?.currentScope ?? 'cells';
    return {
      rows: scope === 'cells' || scope === 'whole-rows',
      cols: scope === 'cells' || scope === 'whole-cols',
    };
  }

  private syncAxisButtons(): void {
    const { rows, cols } = this.axisCommands;
    for (const [cmd, allowed] of [['insert-row', rows], ['insert-col', cols]] as const) {
      const btn = this.toolbarCmdButtons.get(cmd);
      if (btn) btn.disabled = this.readOnly || !allowed;
    }
  }

  /** Ribbon commands that have nothing to act on are disabled, as they are in the menus. */
  private syncFeatureButtons(): void {
    const host = this.featureHost();
    for (const id of ['clear-filters', 'ungroup', 'hide-sheet']) {
      const btn = this.toolbarCmdButtons.get(id);
      const feature = featureById(id);
      if (btn && feature) btn.disabled = !this.canRunFeature(feature, host);
    }
  }

  private canRunFeature(feature: Feature, host: FeatureHost): boolean {
    if (this.readOnly && feature.edits) return false;
    return feature.isSupported?.(this.backend) !== false && feature.isEnabled?.(host) !== false;
  }

  private syncReadOnly(): void {
    this.controller.readOnly = this.hasAttribute('readonly') || this.isViewerMode;
    // The page layout view covers the grid: a key there would change a cell the user cannot see.
    const cellsLocked = this.readOnly || this.currentViewMode === 'page-layout';
    this.inputController?.setReadOnly(cellsLocked);
    if (this.formulaInputEl) this.formulaInputEl.readOnly = cellsLocked;
    for (const control of this.editControls) control.disabled = this.readOnly;
    this.syncAxisButtons();
    this.syncFeatureButtons();
    if (this.readOnly) {
      this.closeFloatingMenus(false);
      if (this.activeTabRename) {
        this.activeTabRename = null;
      }
      if (this.findBarEl?.querySelector('[data-replace-only]')) {
        this.backend.setFindHighlights({ matches: [], currentIndex: -1 });
        this.findBarEl.remove();
        this.findBarEl = null;
        this.renderer?.invalidateOverlay();
      }
      this.cellPrompt?.update();
    }
    this.renderSheetTabs();
  }

  get backend(): SheetBackend {
    return this.controller.backend;
  }

  set backend(next: SheetBackend) {
    const prevKind = this.controller.backend.kind;
    this.controller.backend = next;
    this.renderer?.setBackend(next);
    this.inputController?.setBackend(next);
    // The menus offer what the backend supports, so a backend given after the grid is on the page
    // (plain HTML) needs them built again.
    if (prevKind !== next.kind || this.toolbarCmdButtons.size === 0) {
      this.rebuildToolbarDom();
    }
    this.syncToolbarActiveStates();
    this.syncDomChrome();
  }

  /**
   * Captures the current tab's view state (active worksheet, per-sheet scroll positions, zoom,
   * selection, and any uncommitted in-progress cell edit) without mutating or committing edits.
   */
  captureViewState(): SpreadsheetViewState {
    const vp = this.renderer?.viewport;
    const scrollX = vp?.scrollX ?? 0;
    const scrollY = vp?.scrollY ?? 0;
    const zoom = vp?.zoom ?? 1;
    const activeSheetIndex = this.backend.getActiveSheetIndex();
    const sheets = this.backend.listSheets();
    const activeSheetId = sheets[activeSheetIndex]?.id;
    if (typeof activeSheetId === 'number') {
      this.sheetScrollById.set(activeSheetId, { scrollX, scrollY });
    }
    const sheetScrolls: Record<number, { readonly scrollX: number; readonly scrollY: number }> = {};
    for (const [sid, pos] of this.sheetScrollById.entries()) {
      sheetScrolls[sid] = { scrollX: pos.scrollX, scrollY: pos.scrollY };
    }
    return {
      activeSheetIndex,
      scrollX,
      scrollY,
      zoom,
      sheetScrolls,
      sheetPlaces: [...this.sheetPlaces],
      inputState: this.inputController?.captureStateSnapshot() ?? null,
    };
  }

  /**
   * Swaps `<r-spreadsheet>` to another live `SheetBackend` in `< 5 ms` WITHOUT disposing the
   * outgoing backend or leaking listeners, restoring exact scroll, zoom, active sheet, selection,
   * and any uncommitted in-progress cell edit draft, then repainting synchronously.
   */
  attachBackend(next: SheetBackend, viewState?: SpreadsheetViewState | null): void {
    const prevKind = this.controller.backend.kind;
    this.hoveredCell = null;
    this.hoveredLink = null;
    this.fillOptionsEl?.remove();
    this.closeFloatingMenus(false);
    this.hideAutocomplete();
    this.clearFormulaAssist();
    if (this.activeTabRename) {
      this.activeTabRename = null;
    }

    this.controller.backend = next;

    this.sheetScrollById.clear();
    this.sheetPlaces.clear();
    for (const [id, place] of viewState?.sheetPlaces ?? []) this.sheetPlaces.set(id, place);
    if (viewState?.sheetScrolls) {
      for (const [rawId, pos] of Object.entries(viewState.sheetScrolls)) {
        const sid = Number(rawId);
        if (Number.isFinite(sid) && pos) {
          this.sheetScrollById.set(sid, {
            scrollX: Number.isFinite(pos.scrollX) ? Math.max(0, pos.scrollX) : 0,
            scrollY: Number.isFinite(pos.scrollY) ? Math.max(0, pos.scrollY) : 0,
          });
        }
      }
    }

    const sheets = next.listSheets();
    if (
      viewState &&
      Number.isInteger(viewState.activeSheetIndex) &&
      viewState.activeSheetIndex >= 0 &&
      viewState.activeSheetIndex < sheets.length &&
      !sheets[viewState.activeSheetIndex]?.hidden &&
      next.getActiveSheetIndex() !== viewState.activeSheetIndex
    ) {
      next.setActiveSheetIndex(viewState.activeSheetIndex);
    }

    this.scrolledSheet = this.selectedSheet = this.activeSheetId;

    const targetZoom =
      viewState && Number.isFinite(viewState.zoom) && viewState.zoom > 0 ? viewState.zoom : 1;
    const targetScrollX =
      viewState && Number.isFinite(viewState.scrollX) ? Math.max(0, viewState.scrollX) : 0;
    const targetScrollY =
      viewState && Number.isFinite(viewState.scrollY) ? Math.max(0, viewState.scrollY) : 0;

    this.renderer?.setBackend(next);
    this.renderer?.setViewport(
      {
        scrollX: targetScrollX,
        scrollY: targetScrollY,
        zoom: targetZoom,
      },
      false,
    );
    syncZoomSelectValue(this.statusZoomSelectEl, Math.round(targetZoom * 100));

    this.reportedSelection = '';
    this.inputController?.setBackend(next, false);
    this.inputController?.restoreStateSnapshot(viewState?.inputState ?? null);
    if (viewState?.inputState?.editing && this.formulaInputEl) {
      this.formulaInputEl.value = viewState.inputState.editing.draftText;
    }

    this.lastKnownUnshiftedFormulaCount = this.getUnsupportedContent().unshiftedFormulaCount;
    this.cachedPageBreakPlan = null;
    this.cachedPageLayoutPlan = null;
    this.pageLayoutHtmlLru.clear();
    if (prevKind !== next.kind || this.toolbarCmdButtons.size === 0) {
      this.rebuildToolbarDom();
    }
    this.lastRibbonStateKey = '';
    this.syncToolbarActiveStates();
    this.syncDomChrome();
    this.syncNote();
    this.cellPrompt?.update();
    if (this.currentViewMode === 'page-layout') {
      this.syncPageLayoutView();
    }
    this.renderer?.renderNow();
  }

  get plugins(): PluginRegistry {
    return this.controller.plugins;
  }

  get canvasElement(): HTMLCanvasElement | null {
    return this.canvasEl;
  }

  get cellMirrorElement(): HTMLTextAreaElement | null {
    return this.mirrorEl;
  }

  /** Delegates programmatic `el.focus()` directly to the active grid cell mirror inside Shadow DOM. */
  override focus(options?: FocusOptions): void {
    if (
      this.inputController?.isEditing &&
      this.formulaInputEl &&
      this.shadowRoot?.activeElement === this.formulaInputEl
    ) {
      return;
    }
    this.mirrorEl?.focus(options ?? { preventScroll: true });
  }

  /**
   * Returns `true` when an inline cell or Formula Bar edit is open and its draft differs
   * from the initial cell text when editing began.
   */
  hasUncommittedEditChanges(): boolean {
    return this.inputController?.hasUncommittedEditChanges(this.formulaInputEl?.value) ?? false;
  }

  /**
   * Commits any active inline cell or Formula Bar edit before saving/closing.
   * Returns `true` when idle or committed cleanly, `false` when syntax or Data Validation blocked commit.
   */
  commitActiveEdit(options: { readonly keepEditing?: boolean } = {}): boolean {
    if (!this.inputController?.isEditing) return true;
    const focused = this.shadowRoot?.activeElement;
    if (options.keepEditing && focused && (focused === this.mirrorEl || focused === this.formulaInputEl)) {
      return this.commitActiveEditAndResume(focused === this.formulaInputEl);
    }
    if (
      this.formulaInputEl &&
      (this.shadowRoot?.activeElement === this.formulaInputEl ||
        this.inputController.activeEditSource === 'formula-bar')
    ) {
      this.inputController.setDraftFromFormulaBar(this.formulaInputEl.value);
    }
    this.hideAutocomplete();
    this.inputController.commitEdit();
    return !this.inputController.isEditing;
  }

  private commitActiveEditAndResume(inFormulaBar: boolean): boolean {
    const ic = this.inputController!;
    // Text still being composed by an IME belongs to the next save: touching it would drop the word.
    if (ic.isComposing) return true;
    const input = (inFormulaBar ? this.formulaInputEl : this.mirrorEl)!;
    const { value, selectionStart, selectionEnd } = input;
    if (!this.commitActiveEdit()) return false;
    if (inFormulaBar) {
      input.value = value;
      ic.setDraftFromFormulaBar(value, selectionStart ?? value.length);
      input.focus({ preventScroll: true });
    } else {
      ic.startEdit({ initialText: value });
    }
    input.setSelectionRange?.(selectionStart, selectionEnd);
    return true;
  }

  private ensureActiveEditCommittedOrThrow(keepEditing = false): void {
    if (!this.commitActiveEdit({ keepEditing })) {
      throw new Error(this.controller.messages.uncommittedEditBlockSave);
    }
  }

  /** Immediately halts and reverts any active pointer drag, scrollbar drag, or header resize. */
  cancelActivePointerInteraction(): void {
    this.activeCanvasDragCleanup?.();
    this.activeCanvasDragCleanup = null;
    this.inputController?.cancelActivePointerInteraction();
  }

  get ariaLiveElement(): HTMLDivElement | null {
    return this.ariaLiveEl;
  }

  /** Whether `<r-spreadsheet>` is in chromeless viewer-only mode (no toolbar/formula bar, read-only, copy/find/zoom/tabs enabled). */
  get viewer(): boolean {
    return this.isViewerMode;
  }

  set viewer(value: boolean) {
    if (value) {
      this.setAttribute('viewer', '');
    } else {
      this.removeAttribute('viewer');
      if (this.getAttribute('mode') === 'viewer') {
        this.removeAttribute('mode');
      }
    }
  }

  /** Whether Group 7 host-level app actions (Open, Save, Print, Theme) & internal Ctrl+P modal are hidden. */
  get hideAppActions(): boolean {
    return this.hasAttribute('hide-app-actions');
  }

  set hideAppActions(value: boolean) {
    if (value) this.setAttribute('hide-app-actions', '');
    else this.removeAttribute('hide-app-actions');
  }

  /** Whether outer border, rounded corners, and drop shadow are stripped for full-bleed embedded/desktop shells. */
  get flat(): boolean {
    return this.hasAttribute('flat');
  }

  set flat(value: boolean) {
    if (value) this.setAttribute('flat', '');
    else this.removeAttribute('flat');
  }

  /** Whether host-delegated File / Save / Print actions remain visible in Tier 2 and emit `rs-host-action`. */
  get hostActions(): boolean {
    return this.hasAttribute('host-actions');
  }

  set hostActions(value: boolean) {
    if (value) this.setAttribute('host-actions', '');
    else this.removeAttribute('host-actions');
  }

  /** Whether the LAN Share button and its File menu entry are shown. Off by default, independent of `hide-app-actions`. */
  get isShareLan(): boolean {
    return this.hasAttribute('is-share-lan');
  }

  set isShareLan(value: boolean) {
    if (value) this.setAttribute('is-share-lan', '');
    else this.removeAttribute('is-share-lan');
  }

  /** Currently selected Ribbon category tab (`home` | `insert` | `page-layout` | `formulas` | `data` | `view`). */
  get activeRibbonTab(): RibbonTabId {
    return this.ribbonActiveTab;
  }

  set activeRibbonTab(tab: RibbonTabId) {
    if (this.ribbonActiveTab === tab && !this.ribbonCollapsedState) return;
    const wasCollapsed = this.ribbonCollapsedState;
    this.ribbonActiveTab = tab;
    this.ribbonCollapseChosen = true;
    this.ribbonCollapsedState = false;
    if (this.rootEl) {
      this.rootEl.dataset['ribbonCollapsed'] = 'false';
    }
    if (this.toolbarEl) {
      this.rebuildToolbarDom();
    }
    if (wasCollapsed) {
      this.resizeViewport();
    }
  }

  /** Whether Tier 3 (`.rs-ribbon-card`) is collapsed while keeping Tier 2 (`.rs-ribbon-bar`) visible. */
  get ribbonCollapsed(): boolean {
    return this.ribbonCollapsedState;
  }

  set ribbonCollapsed(collapsed: boolean) {
    this.ribbonCollapseChosen = true;
    this.applyRibbonCollapsed(Boolean(collapsed));
  }

  private applyRibbonCollapsed(next: boolean): void {
    if (this.ribbonCollapsedState === next) return;
    this.ribbonCollapsedState = next;
    if (this.rootEl) {
      this.rootEl.dataset['ribbonCollapsed'] = !this.hasAttribute('compact-toolbar') && next ? 'true' : 'false';
    }
    if (this.toolbarEl) {
      this.rebuildToolbarDom();
    }
    this.resizeViewport();
  }

  /** Optional extra host-owned entries appended to the bottom of Tier 2's File menu when `host-actions` is enabled. */
  get hostFileMenuItems(): readonly HostFileMenuItem[] {
    return this.customHostFileMenuItems;
  }

  set hostFileMenuItems(items: readonly HostFileMenuItem[]) {
    this.customHostFileMenuItems = Array.isArray(items) ? [...items] : [];
  }

  /**
   * Order of the tab row, with buttons of the page among the parts of the editor. What comes before `tabs` is on
   * the side where the row starts, and a part that is not listed is not drawn. `null` brings back the usual row.
   */
  get ribbonBar(): readonly RibbonBarItem[] | null {
    return this.ribbonBarItems;
  }

  set ribbonBar(items: readonly RibbonBarItem[] | null) {
    const unknown = items?.find((item) => typeof item === 'string' && !RIBBON_BAR_PARTS.includes(item));
    if (unknown) {
      throw new RangeError(`Unknown ribbonBar item "${String(unknown)}". Use ${RIBBON_BAR_PARTS.join(', ')} or a button.`);
    }
    this.ribbonBarItems = items ? [...items] : null;
    this.rebuildToolbarDom();
  }

  /** Host LAN collaboration state, shown by the LAN entry of the File menu. */
  setHostLanState(state: HostLanState): void {
    this.hostLanState = {
      active: Boolean(state.active),
      peers: typeof state.peers === 'number' && Number.isFinite(state.peers) ? state.peers : 0,
    };
  }

  connectedCallback(): void {
    if (typeof document === 'undefined') return;
    if (!this.shadowRoot) {
      this.buildShadowDom();
    } else if (!this.renderer || !this.inputController) {
      this.rebindRuntimeControllers();
    }
    this.setupMediaAndResizeObservers();
    this.applyAttributesFromHost();
    this.syncDomChrome();
    this.renderer?.renderNow();
  }

  disconnectedCallback(): void {
    this.resizeObserver?.disconnect();
    this.resizeObserver = null;
    this.ribbonOverflowHandle?.dispose();
    this.ribbonOverflowHandle = null;
    this.tabsOverflowHandle?.dispose();
    this.tabsOverflowHandle = null;
    if (this.pendingAggTimer !== null) {
      clearTimeout(this.pendingAggTimer);
      this.pendingAggTimer = null;
    }
    if (this.resizeRafId !== null && typeof cancelAnimationFrame === 'function') {
      cancelAnimationFrame(this.resizeRafId);
      this.resizeRafId = null;
    }
    if (this.noticeTimer !== null) {
      clearTimeout(this.noticeTimer);
      this.noticeTimer = null;
    }
    this.loadBytesIndicatorActive = false;
    this.endLoadingIndicator(true);
    this.noticeEl?.remove();
    this.noticeEl = null;
    for (const fn of this.cleanupFns) {
      fn();
    }
    this.cleanupFns.length = 0;
    this.activeFormulaResizeCleanup?.();
    this.activeFormulaResizeCleanup = null;
    this.activeParamHintDragCleanup?.();
    this.activeParamHintDragCleanup = null;
    this.activeFindDragCleanup?.();
    this.activeFindDragCleanup = null;
    this.activeTabDragCleanup?.();
    this.activeTabDragCleanup = null;
    this.activeCanvasDragCleanup?.();
    this.activeCanvasDragCleanup = null;
    this.lastTabsStructureKey = '';
    this.lastTabsActiveIdx = -1;
    this.lastTabsPeersKey = '';
    this.renderedTabButtons.length = 0;
    this.activeTabRename = null;
    this.cachedStageWidth = 0;
    this.cachedStageHeight = 0;
    this.closeFloatingMenus(false);
    this.controller.detachCollabSession();
    this.inputController?.dispose();
    this.inputController = null;
    this.renderer?.dispose();
    this.renderer = null;
  }

  attributeChangedCallback(name: string, oldValue: string | null, newValue: string | null): void {
    if (oldValue === newValue) return;
    switch (name) {
      case 'theme': {
        const pref =
          newValue === 'dark' || newValue === 'auto' || newValue === 'light'
            ? newValue
            : 'light';
        this.controller.setThemePreference(pref);
        this.applyThemeLive();
        break;
      }
      case 'mode': {
        const mode: GridDisplayMode = newValue === 'table' ? 'table' : 'sheet';
        this.controller.setMode(mode);
        this.syncViewerMode();
        this.inputController?.repositionTextareaMirror();
        this.renderer?.renderNow();
        break;
      }
      case 'locale': {
        const loc: SupportedLocaleId = resolveInitialLocale(newValue);
        this.controller.setLocale(loc);
        this.ensureLocalePackLoaded(loc);
        this.syncLocaleLabels();
        this.rebuildToolbarDom();
        this.syncToolbarActiveStates();
        this.syncDomChrome();
        this.renderer?.renderNow();
        break;
      }
      case 'compact-toolbar': {
        const compact = this.hasAttribute('compact-toolbar');
        if (this.rootEl) {
          this.rootEl.dataset['compact'] = compact ? 'true' : 'false';
        }
        if (this.toolbarEl && compact !== this.lastRenderedCompactToolbar) {
          this.rebuildToolbarDom();
        }
        break;
      }
      case 'readonly': {
        this.syncReadOnly();
        break;
      }
      case 'viewer': {
        this.syncViewerMode();
        this.inputController?.repositionTextareaMirror();
        break;
      }
      case 'hide-app-actions': {
        const hide = this.hasAttribute('hide-app-actions');
        if (this.rootEl) {
          this.rootEl.dataset['hideAppActions'] = hide ? 'true' : 'false';
        }
        if (this.toolbarEl && hide !== this.lastRenderedHideAppActions) {
          this.rebuildToolbarDom();
        }
        break;
      }
      case 'host-actions': {
        const hostAct = this.hasAttribute('host-actions');
        if (this.toolbarEl && hostAct !== this.lastRenderedHostActions) {
          this.rebuildToolbarDom();
        }
        break;
      }
      case 'is-share-lan': {
        if (this.toolbarEl && this.isShareLan !== this.lastRenderedIsShareLan) {
          this.rebuildToolbarDom();
        }
        break;
      }
      case 'flat': {
        if (this.rootEl) {
          this.rootEl.dataset['flat'] = this.hasAttribute('flat') ? 'true' : 'false';
        }
        break;
      }
    }
  }

  /* --------------------------------------------------------------------------
   * Public Web Component Methods
   * -------------------------------------------------------------------------- */

  /** Delay before showing the loading progress card so fast files (<= 300 ms) never flash. */
  static LOADING_OVERLAY_DELAY_MS = 300;
  /** Maximum raw input buffer size (`512 MiB`), matching WASM & Desktop SharedBuffer caps. */
  static readonly MAX_IMPORT_FILE_BYTES = 512 * 1024 * 1024;

  /**
   * Starts a delayed (`> 300 ms`) non-blocking loading indicator (used internally by `loadBytes`
   * and optionally by host shells like Desktop during off-thread disk reads).
   */
  beginLoadingIndicator(fileName?: string): number {
    this.loadingDepth += 1;
    if (fileName && fileName.trim().length > 0) {
      this.loadingCustomLabel = fileName.trim();
    }
    this.updateLoadingOverlayLabels(null);
    if (this.loadingDepth === 1 && this.loadingShowTimer === null) {
      const delay = RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS;
      this.loadingShowTimer = setTimeout(() => {
        this.loadingShowTimer = null;
        if (this.loadingDepth > 0 && this.loadingOverlayEl) {
          this.loadingOverlayEl.hidden = false;
        }
      }, delay);
    }
    return this.loadingDepth;
  }

  /** Updates the loading card progress (`0..1`) and localized phase text. */
  updateLoadingProgress(progress: number, phase?: string): void {
    const pct = Math.max(0, Math.min(100, Math.round(progress * 100)));
    this.updateLoadingOverlayLabels({ pct, phase: phase ?? 'worksheets' });
  }

  /** Decrements active loading depth and hides the progress card once all loads settle. */
  endLoadingIndicator(force = false): void {
    this.loadingDepth = force ? 0 : Math.max(0, this.loadingDepth - 1);
    if (this.loadingDepth === 0) {
      if (this.loadingShowTimer !== null) {
        clearTimeout(this.loadingShowTimer);
        this.loadingShowTimer = null;
      }
      this.loadingCustomLabel = '';
      if (this.loadingOverlayEl) {
        this.loadingOverlayEl.hidden = true;
      }
      if (this.loadingBarEl) {
        this.loadingBarEl.style.width = '0%';
        this.loadingBarEl.dataset.indeterminate = 'true';
      }
      if (this.loadingPctEl) {
        this.loadingPctEl.textContent = '';
      }
    }
  }

  /** Displays a localized error message in the accessible inline alert banner. */
  showErrorMessage(message: string): void {
    if (!this.errorBannerEl || !this.errorBannerTextEl) return;
    this.errorBannerSource = 'element';
    this.errorBannerRecord = null;
    this.errorBannerTextEl.textContent = message;
    this.syncRejectedBannerActions();
    this.errorBannerEl.hidden = false;
  }

  /** Hides any visible inline error banner. */
  clearErrorMessage(): void {
    this.dismissErrorBanner();
  }

  private updateLoadingOverlayLabels(
    progressState: { readonly pct: number; readonly phase: string } | null,
  ): void {
    const msg = this.controller.messages;
    if (this.loadingTitleEl) {
      this.loadingTitleEl.textContent = this.loadingCustomLabel
        ? `${msg.loadingWorkbook} ${this.loadingCustomLabel}`
        : msg.loadingWorkbook;
    }
    if (this.loadingPhaseEl) {
      if (!progressState) {
        this.loadingPhaseEl.textContent = msg.loadingWorkbook;
      } else if (progressState.phase === 'sharedStrings') {
        this.loadingPhaseEl.textContent = msg.loadingSharedStrings;
      } else if (progressState.phase === 'finalizing' || progressState.phase === 'done') {
        this.loadingPhaseEl.textContent = msg.loadingFinalizing;
      } else {
        this.loadingPhaseEl.textContent = msg.loadingWorksheets;
      }
    }
    if (progressState && this.loadingBarEl && this.loadingPctEl) {
      this.loadingBarEl.dataset.indeterminate = 'false';
      this.loadingBarEl.style.width = `${progressState.pct}%`;
      this.loadingPctEl.textContent = `${progressState.pct}%`;
    }
  }

  async loadBytes(bytes: Uint8Array, recalculate = false): Promise<void> {
    const loadGen = ++this.loadBytesGeneration;
    if (this.inputController?.isEditing) {
      this.inputController.cancelEdit();
    }
    if (!this.loadBytesIndicatorActive) {
      this.loadBytesIndicatorActive = true;
      this.beginLoadingIndicator();
    }
    try {
      await this.backend.loadBytes(bytes, recalculate, {
        onProgress: (info) => {
          if (loadGen === this.loadBytesGeneration) {
            this.updateLoadingProgress(info.progress, info.phase);
          }
        },
      });
    } finally {
      if (loadGen === this.loadBytesGeneration && this.loadBytesIndicatorActive) {
        this.loadBytesIndicatorActive = false;
        this.endLoadingIndicator();
      }
    }
    if (loadGen !== this.loadBytesGeneration) {
      return;
    }
    this.resetUiStateAfterLoad();
  }

  /**
   * Streams chunks directly from an OS `SharedBuffer` into the WASM engine and releases the
   * `SharedBuffer` before decoding/finalizing (`0 B` full-file copy on V8 Heap).
   */
  async loadSharedBufferChunks(
    sharedBuffer: ArrayBuffer,
    byteLength: number,
    releaseBuffer: () => void,
    recalculate = false,
  ): Promise<void> {
    if (typeof this.backend.loadSharedBufferChunks !== 'function') {
      let copied: Uint8Array;
      try {
        const len = Math.max(0, Math.min(Math.trunc(byteLength), sharedBuffer.byteLength));
        copied = new Uint8Array(len);
        copied.set(new Uint8Array(sharedBuffer, 0, len));
      } finally {
        releaseBuffer();
      }
      await this.loadBytes(copied, recalculate);
      return;
    }

    const loadGen = ++this.loadBytesGeneration;
    if (this.inputController?.isEditing) {
      this.inputController.cancelEdit();
    }
    if (!this.loadBytesIndicatorActive) {
      this.loadBytesIndicatorActive = true;
      this.beginLoadingIndicator();
    }
    try {
      await this.backend.loadSharedBufferChunks(
        sharedBuffer,
        byteLength,
        releaseBuffer,
        recalculate,
        {
          onProgress: (info) => {
            if (loadGen === this.loadBytesGeneration) {
              this.updateLoadingProgress(info.progress, info.phase);
            }
          },
        },
      );
    } finally {
      if (loadGen === this.loadBytesGeneration && this.loadBytesIndicatorActive) {
        this.loadBytesIndicatorActive = false;
        this.endLoadingIndicator();
      }
    }
    if (loadGen !== this.loadBytesGeneration) {
      return;
    }
    this.resetUiStateAfterLoad();
  }

  private resetUiStateAfterLoad(): void {
    this.sheetScrollById.clear();
    this.sheetPlaces.clear();
    this.scrolledSheet = this.selectedSheet = this.activeSheetId;
    this.cachedPageBreakPlan = null;
    this.cachedPageLayoutPlan = null;
    this.pageLayoutHtmlLru.clear();
    this.lastRibbonStateKey = '';
    this.hoveredCell = null;
    this.hoveredLink = null;
    this.syncNote();
    this.fillOptionsEl?.remove();
    this.closeFloatingMenus(false);
    this.inputController?.selectCell(0, 0);
    this.renderer?.setViewport({ scrollX: 0, scrollY: 0 }, false);
    this.inputController?.repositionTextareaMirror();
    this.cellPrompt?.update();
    this.syncDomChrome();
    if (this.currentViewMode === 'page-layout') {
      this.syncPageLayoutView();
    }
    this.renderer?.renderNow();
  }

  async saveXlsx(): Promise<Uint8Array> {
    this.ensureActiveEditCommittedOrThrow(true);
    return this.backend.saveXlsx();
  }

  /** Exports flat hydrated `RSWB\x01` bytes (falling back to `saveXlsx()` if unsupported by custom backend). */
  async exportRswb(): Promise<Uint8Array> {
    this.ensureActiveEditCommittedOrThrow(true);
    if (typeof this.backend.exportRswb === 'function') {
      return this.backend.exportRswb();
    }
    return this.backend.saveXlsx();
  }

  /** Puts the caret back in the field the cell is being edited in, or on the grid. */
  private focusEditor(): void {
    const inBar =
      this.inputController?.isEditing && this.inputController.activeEditSource === 'formula-bar';
    ((inBar && this.formulaInputEl) || this.mirrorEl)?.focus({ preventScroll: true });
  }

  /** Replays incremental crash-recovery journal ops onto the currently loaded workbook and refreshes UI chrome. */
  replayRecoveryJournal(ops: readonly { readonly m: string; readonly a: readonly unknown[] }[]): void {
    if (!Array.isArray(ops) || ops.length === 0) {
      this.backend.resetRecoveryJournal?.();
      return;
    }
    this.backend.replayRecoveryJournal?.(ops);
    this.syncToolbarActiveStates();
    this.syncDomChrome();
    this.renderer?.renderNow();
  }

  /** Returns unsupported `.xlsx` content detected when this workbook was opened. */
  getUnsupportedContent(): UnsupportedContentReport {
    const raw = this.backend.getUnsupportedContent?.();
    return raw ? normalizeUnsupportedContentReport(raw) : EMPTY_UNSUPPORTED_CONTENT_REPORT;
  }

  /** Clears the recorded unsupported-content warning after an overwrite save completes. */
  clearUnsupportedContent(): void {
    this.backend.clearUnsupportedContent?.();
    this.lastKnownUnshiftedFormulaCount = 0;
  }

  /**
   * Checks for unsupported `.xlsx` features before overwriting/saving:
   * - Returns `'continue'` immediately when the workbook has no unsupported features.
   * - Dispatches cancelable `rs-save-warning` (`bubbles`, `composed`, `cancelable`) so outer
   *   hosts (React, WinForms, Desktop) can intercept and present their own UX.
   * - When not prevented, displays the built-in localized modal offering **Save As**,
   *   **Continue**, or **Cancel**.
   */
  async confirmOverwriteSave(options?: {
    readonly format?: 'xlsx';
    readonly showSaveAs?: boolean;
    readonly skipEvent?: boolean;
  }): Promise<'continue' | 'save-as' | 'cancel'> {
    const report = this.getUnsupportedContent();
    if (!report.hasUnsupported) {
      return 'continue';
    }
    const format = options?.format ?? 'xlsx';
    const showSaveAs = options?.showSaveAs ?? true;
    if (!options?.skipEvent) {
      type SaveWarningResponse = 'continue' | 'save-as' | 'cancel' | 'prompt';
      let prevented = false;
      let asyncResponse: PromiseLike<SaveWarningResponse> | SaveWarningResponse | null = null;
      const respondWith = (
        decision: SaveWarningResponse | PromiseLike<SaveWarningResponse>,
      ): void => {
        asyncResponse = decision;
      };
      try {
        const ev = new CustomEvent('rs-save-warning', {
          detail: { report, format, respondWith },
          bubbles: true,
          composed: true,
          cancelable: true,
        });
        const notCanceled = this.dispatchEvent(ev);
        prevented = !notCanceled || ev.defaultPrevented;
      } catch {
        prevented = false;
      }
      const hostDecision = asyncResponse as
        | PromiseLike<SaveWarningResponse>
        | SaveWarningResponse
        | null;
      if (hostDecision !== null) {
        this.activeSaveWarningCancel?.();
        let cancelPending: (() => void) | null = null;
        const cancelPromise = new Promise<'cancel'>((resolve) => {
          cancelPending = () => resolve('cancel');
        });
        this.activeSaveWarningCancel = cancelPending;
        try {
          const resolved = await Promise.race([Promise.resolve(hostDecision), cancelPromise]);
          if (resolved === 'prompt') {
            return this.showSaveWarningDialog(report, { showSaveAs });
          }
          if (resolved === 'continue' || resolved === 'save-as') {
            return resolved;
          }
          return 'cancel';
        } catch {
          return 'cancel';
        } finally {
          if (this.activeSaveWarningCancel === cancelPending) {
            this.activeSaveWarningCancel = null;
          }
        }
      }
      if (prevented) {
        return 'cancel';
      }
    }
    return this.showSaveWarningDialog(report, { showSaveAs });
  }

  private showSaveWarningDialog(
    report: UnsupportedContentReport,
    options: { readonly showSaveAs?: boolean } = {},
  ): Promise<'continue' | 'save-as' | 'cancel'> {
    if (!this.overlayLayerEl) {
      return Promise.resolve('cancel');
    }
    const showSaveAs = options.showSaveAs ?? true;
    this.closeFloatingMenus();
    const msg = this.controller.messages;
    const items = formatUnsupportedContentItems(report, msg);

    return new Promise((resolve) => {
      let settled = false;
      const cancelSelf = (): void => finish('cancel');
      const finish = (choice: 'continue' | 'save-as' | 'cancel'): void => {
        if (settled) return;
        settled = true;
        if (this.activeSaveWarningCancel === cancelSelf) {
          this.activeSaveWarningCancel = null;
        }
        scrim.remove();
        if (this.isConnected) {
          this.mirrorEl?.focus({ preventScroll: true });
        }
        resolve(choice);
      };
      this.activeSaveWarningCancel = cancelSelf;

      const scrim = document.createElement('div');
      scrim.className = 'rs-modal-scrim';
      scrim.addEventListener('click', (e) => {
        if (e.target === scrim) finish('cancel');
      });

      const dialog = document.createElement('div');
      dialog.className = 'rs-dialog rs-save-warning-dialog';
      dialog.setAttribute('role', 'alertdialog');
      dialog.tabIndex = -1;
      dialog.setAttribute('aria-modal', 'true');
      dialog.setAttribute('aria-label', msg.saveWarningTitle);

      const head = document.createElement('div');
      head.className = 'rs-dialog-head';
      const titleSpan = document.createElement('span');
      titleSpan.textContent = msg.saveWarningTitle;
      const xBtn = document.createElement('button');
      xBtn.type = 'button';
      xBtn.className = 'rs-btn';
      xBtn.title = msg.close;
      xBtn.setAttribute('aria-label', msg.close);
      xBtn.innerHTML = renderIconSvg('x', { size: 15 });
      xBtn.addEventListener('click', () => finish('cancel'));
      head.append(titleSpan, xBtn);

      const body = document.createElement('div');
      body.className = 'rs-dialog-body';
      const lead = document.createElement('p');
      lead.className = 'rs-save-warning-lead';
      lead.textContent = msg.saveWarningLead;
      const list = document.createElement('ul');
      list.className = 'rs-save-warning-list';
      for (const text of items) {
        const li = document.createElement('li');
        li.textContent = text;
        list.appendChild(li);
      }
      const hint = document.createElement('p');
      hint.className = 'rs-save-warning-hint';
      hint.textContent = showSaveAs ? msg.saveWarningHint : msg.saveWarningHintOverwriteOnly;
      body.append(lead, list, hint);

      const foot = document.createElement('div');
      foot.className = 'rs-dialog-foot';

      const cancelBtn = document.createElement('button');
      cancelBtn.type = 'button';
      cancelBtn.className = 'rs-btn rs-btn-secondary';
      cancelBtn.dataset.saveWarningChoice = 'cancel';
      cancelBtn.textContent = msg.cancel;
      cancelBtn.addEventListener('click', () => finish('cancel'));

      const continueBtn = document.createElement('button');
      continueBtn.type = 'button';
      continueBtn.className = showSaveAs ? 'rs-btn rs-btn-secondary' : 'rs-btn rs-btn-primary';
      continueBtn.dataset.saveWarningChoice = 'continue';
      continueBtn.textContent = msg.saveWarningContinue;
      continueBtn.addEventListener('click', () => finish('continue'));

      if (showSaveAs) {
        const saveAsBtn = document.createElement('button');
        saveAsBtn.type = 'button';
        saveAsBtn.className = 'rs-btn rs-btn-primary';
        saveAsBtn.dataset.saveWarningChoice = 'save-as';
        saveAsBtn.textContent = msg.saveWarningSaveAs;
        saveAsBtn.addEventListener('click', () => finish('save-as'));

        foot.append(cancelBtn, continueBtn, saveAsBtn);
        dialog.append(head, body, foot);
        dialog.addEventListener('keydown', (e) => {
          e.stopPropagation();
          if (e.key === 'Escape') {
            e.preventDefault();
            finish('cancel');
          } else if (e.key === 'Tab') {
            this.trapFocusOnTab(dialog, e);
          }
        });

        scrim.appendChild(dialog);
        this.overlayLayerEl!.appendChild(scrim);
        saveAsBtn.focus();
      } else {
        foot.append(cancelBtn, continueBtn);
        dialog.append(head, body, foot);
        dialog.addEventListener('keydown', (e) => {
          e.stopPropagation();
          if (e.key === 'Escape') {
            e.preventDefault();
            finish('cancel');
          } else if (e.key === 'Tab') {
            this.trapFocusOnTab(dialog, e);
          }
        });

        scrim.appendChild(dialog);
        this.overlayLayerEl!.appendChild(scrim);
        cancelBtn.focus();
      }
    });
  }

  async saveCsv(sheetIdx?: number, delimiter = 0x2c, utf8Bom = true): Promise<Uint8Array> {
    this.ensureActiveEditCommittedOrThrow(true);
    return this.backend.saveCsv(
      sheetIdx ?? this.backend.getActiveSheetIndex(),
      delimiter,
      utf8Bom,
    );
  }

  attachCollabSession(session: SyncAdapterSession, displayName = 'User'): () => void {
    return this.controller.attachCollabSession(session, {
      displayName,
      onRemoteMutation: () => {
        this.inputController?.notifyRemoteDeltaApplied();
      },
    });
  }

  generatePrintHtml(setupOverride?: PrintRenderOverride): string {
    return this.controller.generatePrintHtml(
      this.getAttribute('title') || 'RSpreadsheet',
      setupOverride,
    );
  }

  // hygiene-ignore: HYG-DUP-FUNC -- phương thức ủy quyền sang SheetBackend.computePrintPlan
  computePrintPlan(override?: PrintRenderOverride): PrintPlanSummary {
    return this.controller.computePrintPlan(override);
  }

  renderPrintPagesHtml(
    startPage = 1,
    endPage = 0,
    workbookTitle?: string,
    override?: PrintRenderOverride,
  ): string {
    return this.controller.renderPrintPagesHtml(
      startPage,
      endPage,
      workbookTitle || this.getAttribute('title') || 'RSpreadsheet',
      override,
    );
  }

  /** Active worksheet view mode (`normal` | `page-break` | `page-layout`), matching Excel's status bar switcher. */
  get viewMode(): SpreadsheetViewMode {
    return this.currentViewMode;
  }

  set viewMode(mode: SpreadsheetViewMode) {
    this.setViewMode(mode);
  }

  setViewMode(mode: SpreadsheetViewMode): void {
    const normalized: SpreadsheetViewMode =
      mode === 'page-break' || mode === 'page-layout' ? mode : 'normal';
    if (this.currentViewMode === normalized) return;
    if (normalized === 'page-layout' && !this.commitActiveEdit()) {
      return;
    }
    this.currentViewMode = normalized;
    this.syncReadOnly();
    this.lastPageBreakOverlayKey = '';
    this.lastRibbonStateKey = '';
    this.syncViewModeButtonsDom();
    this.syncPageBreakOverlay();
    this.syncPageLayoutView();
    this.syncToolbarActiveStates();
    this.renderer?.renderNow();
  }

  /** Whether dashed page-break boundaries and the Print Area frame are currently visible on the active worksheet. */
  get showPageBreaks(): boolean {
    return this.isActiveSheetShowingPageBreaks();
  }

  set showPageBreaks(enabled: boolean) {
    this.setActiveSheetShowPageBreaks(Boolean(enabled));
  }

  openPrintPreview(): void {
    this.ensureActiveEditCommittedOrThrow();
    whenChartsCanPrint(this.backend, () => this.showPrintPreviewDialog());
  }

  setTheme(pref: ThemePreference): void {
    this.setAttribute('theme', pref);
  }

  /** Pauses or resumes grid animations (e.g. Marching Ants) while native OS modal dialogs or focus loss are active. */
  setAnimationsPaused(paused: boolean): void {
    const next = Boolean(paused);
    this.animationsPaused = next;
    this.renderer?.setExternalPaused(next);
  }

  /** Whether the soft row + column Focus Crosshair highlight around the active cell is enabled. */
  get focusCrosshair(): boolean {
    return this.focusCrosshairEnabled;
  }

  set focusCrosshair(enabled: boolean) {
    const next = Boolean(enabled);
    this.focusCrosshairEnabled = next;
    this.renderer?.setFocusCrosshair(next);
  }

  private requestPrintFromUi(triggerBtn?: HTMLElement): boolean {
    if (!this.commitActiveEdit()) return false;
    return this.requestPrint(triggerBtn);
  }

  /**
   * Emits a cancelable `rs-print-request` event for outer hosts (e.g. Desktop shell).
   * Returns `true` when handled (either by a listener calling `preventDefault()` or by opening core's Print Preview),
   * or `false` when `Ctrl+P` (`!triggerBtn`) is suppressed by `hide-app-actions` without a listener intercepting.
   */
  requestPrint(triggerBtn?: HTMLElement): boolean {
    this.ensureActiveEditCommittedOrThrow();
    let prevented = false;
    if (typeof CustomEvent !== 'undefined') {
      const sheetIndex = this.backend.getActiveSheetIndex();
      const sheetName = this.backend.listSheets()[sheetIndex]?.name ?? '';
      const ev = new CustomEvent('rs-print-request', {
        detail: { sheetIndex, sheetName },
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      const notCanceled = this.dispatchEvent(ev);
      prevented = !notCanceled || Boolean(ev.defaultPrevented);
    }
    if (prevented) {
      return true;
    }
    if (this.hideAppActions && !triggerBtn) {
      return false;
    }
    whenChartsCanPrint(this.backend, () => this.showPrintPreviewDialog(triggerBtn));
    return true;
  }

  /* --------------------------------------------------------------------------
   * Shadow DOM Construction
   * -------------------------------------------------------------------------- */

  private buildShadowDom(): void {
    const shadow = this.attachShadow({ mode: 'open' });

    applyShadowCss(shadow, buildSpreadsheetShadowCss());

    const root = document.createElement('div');
    root.className = 'rs-root';
    root.dataset['rsRoot'] = 'true';
    root.dataset['rsTheme'] = this.controller.effectiveThemeMode;
    root.dataset['compact'] = this.hasAttribute('compact-toolbar') ? 'true' : 'false';
    root.dataset['viewer'] = this.isViewerMode ? 'true' : 'false';
    root.dataset['hideAppActions'] = this.hideAppActions ? 'true' : 'false';
    root.dataset['flat'] = this.flat ? 'true' : 'false';
    this.rootEl = root;

    // 1. Toolbar
    const toolbar = document.createElement('div');
    toolbar.className = 'rs-toolbar';
    toolbar.setAttribute('role', 'toolbar');
    toolbar.hidden = this.isViewerMode;
    this.toolbarEl = toolbar;
    root.appendChild(toolbar);

    // 2. Formula Bar (Name Box + fx + resizable Formula Input + Autocomplete)
    const formulaBar = document.createElement('div');
    formulaBar.className = 'rs-formula-bar';
    formulaBar.hidden = this.isViewerMode;
    this.formulaBarEl = formulaBar;

    const nameBox = document.createElement('input');
    nameBox.type = 'text';
    nameBox.className = 'rs-name-box';
    nameBox.value = 'A1';
    nameBox.setAttribute('aria-label', this.controller.messages.nameBoxLabel);
    nameBox.addEventListener('focus', () => {
      nameBox.select?.();
    });
    nameBox.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        const rawText = nameBox.value.trim();
        const place = findPlace(this.backend, rawText);
        if (place) {
          this.goTo(place);
          this.mirrorEl?.focus({ preventScroll: true });
        } else {
          nameBox.value = this.lastAddressLabel;
          if (rawText.length > 0) {
            this.showNotice(
              this.sayLocalized({
                vi: 'Tham chiếu "{0}" không hợp lệ.',
                en: 'Reference "{0}" is not valid.',
                zh: '引用“{0}”无效。',
                values: [rawText],
              }),
            );
          }
          this.mirrorEl?.focus({ preventScroll: true });
        }
      } else if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        nameBox.value = this.lastAddressLabel;
        this.mirrorEl?.focus({ preventScroll: true });
      }
    });
    nameBox.addEventListener('blur', () => {
      if (nameBox.value !== this.lastAddressLabel) {
        nameBox.value = this.lastAddressLabel;
      }
    });
    this.nameBoxEl = nameBox;

    const fxBadge = document.createElement('span');
    fxBadge.className = 'rs-fx-badge';
    fxBadge.textContent = 'fx';
    fxBadge.setAttribute('aria-hidden', 'true');

    const formulaWrap = document.createElement('div');
    formulaWrap.className = 'rs-formula-input-wrap';

    const formulaInput = document.createElement('textarea');
    formulaInput.className = 'rs-formula-input';
    formulaInput.rows = 1;
    const syncFormulaAssist = (): void => {
      const caret = formulaInput.selectionStart ?? formulaInput.value.length;
      this.refreshAutocomplete(formulaInput.value, caret);
      this.refreshFormulaAssist(formulaInput.value, caret, true);
    };
    formulaInput.addEventListener('input', () => {
      const caret = formulaInput.selectionStart ?? formulaInput.value.length;
      this.inputController?.setDraftFromFormulaBar(formulaInput.value, caret);
      syncFormulaAssist();
    });
    formulaInput.addEventListener('keyup', (e) => {
      if (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'Home' || e.key === 'End') {
        syncFormulaAssist();
      }
    });
    formulaInput.addEventListener('focus', () => {
      if (this.inputController?.isEditing) {
        this.inputController.notifyEditSource('formula-bar');
      }
    });
    formulaInput.addEventListener('click', () => {
      if (this.inputController?.isEditing) {
        this.inputController.notifyEditSource('formula-bar');
      }
      if (this.inputController?.isEditing || formulaInput.value.trimStart().startsWith('=')) {
        syncFormulaAssist();
      }
    });
    formulaInput.addEventListener('blur', (e) => {
      if (this.committingFromFormulaBlur) return;
      const ic = this.inputController;
      if (!ic?.isEditing) {
        this.clearFormulaAssist();
        this.hideAutocomplete();
        return;
      }
      const next = (e as FocusEvent).relatedTarget as Node | null;
      if (
        next === this.mirrorEl ||
        (next !== null &&
          (this.formulaBarEl?.contains(next) ||
            this.overlayLayerEl?.contains(next) ||
            this.errorBannerEl?.contains(next) ||
            this.tabsStripEl?.contains(next)))
      ) {
        return;
      }
      if (
        typeof document !== 'undefined' &&
        typeof document.hasFocus === 'function' &&
        !document.hasFocus() &&
        this.shadowRoot?.activeElement === formulaInput
      ) {
        return;
      }
      this.committingFromFormulaBlur = true;
      try {
        const caret = formulaInput.selectionStart ?? formulaInput.value.length;
        ic.setDraftFromFormulaBar(formulaInput.value, caret);
        this.hideAutocomplete();
        ic.commitEdit();
      } finally {
        this.committingFromFormulaBlur = false;
      }
      if (!ic.isEditing) {
        this.clearFormulaAssist();
      }
    });
    formulaInput.addEventListener('keydown', (e) => this.handleFormulaBarKeyDown(e));
    this.formulaInputEl = formulaInput;
    this.labelFormulaBar();

    const acBox = document.createElement('div');
    acBox.className = 'rs-autocomplete';
    acBox.setAttribute('role', 'listbox');
    acBox.hidden = true;
    this.autocompleteEl = acBox;

    const paramHint = document.createElement('div');
    paramHint.className = 'rs-param-hint';
    paramHint.setAttribute('role', 'status');
    paramHint.hidden = true;
    paramHint.addEventListener('pointerdown', (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      this.activeParamHintDragCleanup?.();
      const startX = e.clientX;
      const startY = e.clientY;
      const baseDx = this.paramHintDragOffset?.dx ?? 0;
      const baseDy = this.paramHintDragOffset?.dy ?? 0;
      const onMove = (me: PointerEvent): void => {
        this.paramHintDragOffset = {
          dx: baseDx + (me.clientX - startX),
          dy: baseDy + (me.clientY - startY),
        };
        this.positionFormulaPopups();
      };
      const cleanup = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', cleanup);
        window.removeEventListener('pointercancel', cleanup);
        if (this.activeParamHintDragCleanup === cleanup) {
          this.activeParamHintDragCleanup = null;
        }
      };
      this.activeParamHintDragCleanup = cleanup;
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', cleanup);
      window.addEventListener('pointercancel', cleanup);
    });
    this.paramHintEl = paramHint;

    formulaWrap.append(formulaInput, acBox, paramHint);

    // 1–3 line drag resizer on bottom edge of formula bar (docs/DESIGN.md §4.2)
    const formulaResizer = document.createElement('div');
    formulaResizer.className = 'rs-formula-resizer';
    formulaResizer.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      this.activeFormulaResizeCleanup?.();
      const startY = e.clientY;
      const startH = formulaInput.offsetHeight || 32;
      const onMove = (me: PointerEvent): void => {
        const nextH = Math.min(76, Math.max(32, startH + (me.clientY - startY)));
        formulaInput.style.height = `${nextH}px`;
        this.positionFormulaPopups();
      };
      const cleanup = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', cleanup);
        window.removeEventListener('pointercancel', cleanup);
        if (this.activeFormulaResizeCleanup === cleanup) {
          this.activeFormulaResizeCleanup = null;
        }
      };
      this.activeFormulaResizeCleanup = cleanup;
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', cleanup);
      window.addEventListener('pointercancel', cleanup);
    });

    // 2a. Colored Reference Chips Floating Overlay (anchored below formula bar — zero layout shift & zero cache bust!)
    const formulaRefsBar = document.createElement('div');
    formulaRefsBar.className = 'rs-formula-refs-bar';
    formulaRefsBar.hidden = true;
    this.formulaRefsBarEl = formulaRefsBar;

    const formulaStatusBadge = document.createElement('span');
    formulaStatusBadge.className = 'rs-formula-status-badge';
    formulaStatusBadge.setAttribute('role', 'status');
    formulaStatusBadge.hidden = true;
    this.formulaStatusBadgeEl = formulaStatusBadge;

    const formulaCapsule = document.createElement('div');
    formulaCapsule.className = 'rs-formula-capsule';
    formulaCapsule.append(fxBadge, formulaWrap, formulaStatusBadge);

    formulaBar.append(nameBox, formulaCapsule, formulaResizer, formulaRefsBar);
    root.appendChild(formulaBar);

    // 2b. Subtle Local Filter View Active Indicator Bar
    const filterViewBar = document.createElement('div');
    filterViewBar.className = 'rs-filter-view-bar';
    filterViewBar.setAttribute('role', 'status');
    filterViewBar.hidden = true;

    const filterViewInfo = document.createElement('span');
    filterViewInfo.className = 'rs-filter-view-info';
    this.filterViewInfoEl = filterViewInfo;

    const filterViewExitBtn = document.createElement('button');
    filterViewExitBtn.type = 'button';
    filterViewExitBtn.className = 'rs-btn rs-btn-secondary rs-filter-view-exit';
    filterViewExitBtn.textContent = this.controller.messages.exitFilterView;
    filterViewExitBtn.addEventListener('click', () => {
      this.backend.exitLocalFilterView?.(this.backend.getActiveSheetIndex());
      this.syncFilterViewBar();
      this.renderer?.invalidate();
      this.mirrorEl?.focus({ preventScroll: true });
    });
    this.filterViewExitBtnEl = filterViewExitBtn;

    filterViewBar.append(filterViewInfo, filterViewExitBtn);
    this.filterViewBarEl = filterViewBar;
    root.appendChild(filterViewBar);

    // 2c. Accessible Inline Alert Banner for File I/O, Plugin, and LAN Sync Errors
    const errorBanner = document.createElement('div');
    errorBanner.className = 'rs-error-banner';
    errorBanner.setAttribute('part', 'error-banner');
    errorBanner.setAttribute('role', 'alert');
    errorBanner.hidden = true;

    const errorBannerText = document.createElement('span');
    errorBannerText.className = 'rs-error-banner-text';

    const errorBannerActions = document.createElement('span');
    errorBannerActions.className = 'rs-error-banner-actions';
    errorBannerActions.hidden = true;

    let rejectedActionBusy = false;
    const setRejectedActionsBusy = (busy: boolean): void => {
      rejectedActionBusy = busy;
      errorBannerRetryBtn.disabled = busy;
      errorBannerDiscardBtn.disabled = busy;
    };

    const createRejectedActionBtn = (label: string, act: () => Promise<unknown>) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-btn';
      btn.textContent = label;
      btn.addEventListener('click', () => {
        if (rejectedActionBusy) return;
        setRejectedActionsBusy(true);
        void act()
          .then(() => {
            if (this.controller.unsyncedRejectedCount === 0) {
              this.dismissErrorBanner();
            } else {
              this.syncRejectedBannerActions();
            }
          })
          .catch((err) => {
            this.reportUiError('collab', err, 'syncFailed');
          })
          .finally(() => {
            setRejectedActionsBusy(false);
          });
      });
      return btn;
    };
    const errorBannerRetryBtn = createRejectedActionBtn(
      this.controller.messages.syncRetryRejected,
      () => this.controller.requeueRejectedCollabChanges(),
    );
    const errorBannerDiscardBtn = createRejectedActionBtn(
      this.controller.messages.syncDiscardRejected,
      () => this.controller.discardRejectedCollabChanges(),
    );

    errorBannerActions.append(errorBannerRetryBtn, errorBannerDiscardBtn);

    const errorBannerClose = document.createElement('button');
    errorBannerClose.type = 'button';
    errorBannerClose.className = 'rs-btn rs-error-banner-close';
    errorBannerClose.title = this.controller.messages.close;
    errorBannerClose.setAttribute('aria-label', this.controller.messages.close);
    errorBannerClose.innerHTML = renderIconSvg('x', { size: 15 });
    errorBannerClose.addEventListener('click', () => {
      this.dismissErrorBanner();
      this.focusEditor();
    });

    errorBanner.append(errorBannerText, errorBannerClose);
    this.errorBannerEl = errorBanner;
    this.errorBannerTextEl = errorBannerText;
    this.errorBannerActionsEl = errorBannerActions;
    this.errorBannerRetryBtn = errorBannerRetryBtn;
    this.errorBannerDiscardBtn = errorBannerDiscardBtn;
    this.errorBannerCloseBtn = errorBannerClose;
    root.appendChild(errorBanner);

    // 3. Main Workspace (Canvas 4-Viewport + Inline Textarea Mirror + ARIA Live Region)
    const workspace = document.createElement('div');
    workspace.className = 'rs-workspace';
    this.workspaceEl = workspace;

    const stage = document.createElement('div');
    stage.className = 'rs-canvas-stage';
    stage.setAttribute('role', 'grid');
    stage.setAttribute('aria-multiselectable', 'true');
    this.canvasStageEl = stage;

    const canvas = document.createElement('canvas');
    canvas.className = 'rs-canvas';
    this.canvasEl = canvas;

    const mirror = document.createElement('textarea');
    mirror.className = 'rs-cell-mirror';
    mirror.rows = 1;
    mirror.setAttribute('autocomplete', 'off');
    mirror.setAttribute('autocorrect', 'off');
    mirror.setAttribute('autocapitalize', 'off');
    mirror.setAttribute('spellcheck', 'false');
    mirror.setAttribute('aria-label', this.controller.messages.cellEditorLabel);
    const syncInlineAssist = (): void => {
      if (!this.inputController?.isEditing) return;
      const caret = mirror.selectionStart ?? mirror.value.length;
      this.refreshAutocomplete(mirror.value, caret);
      this.refreshFormulaAssist(mirror.value, caret, true);
    };
    mirror.addEventListener('keyup', (e) => {
      if (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'Home' || e.key === 'End') {
        syncInlineAssist();
      }
    });
    mirror.addEventListener('focus', () => {
      if (this.inputController?.isEditing) {
        this.inputController.notifyEditSource('mirror');
      }
    });
    mirror.addEventListener('click', () => {
      if (this.inputController?.isEditing) {
        this.inputController.notifyEditSource('mirror');
      }
      syncInlineAssist();
    });
    this.mirrorEl = mirror;
    mirror.addEventListener('keydown', (e) => this.handlePageLayoutKey(e), { capture: true });

    const ariaCell = document.createElement('div');
    ariaCell.className = 'rs-sr-only';
    ariaCell.setAttribute('role', 'gridcell');
    ariaCell.setAttribute('aria-selected', 'true');
    this.ariaCellEl = ariaCell;

    const ariaLive = document.createElement('div');
    ariaLive.className = 'rs-sr-only';
    ariaLive.setAttribute('role', 'status');
    ariaLive.setAttribute('aria-live', 'polite');
    ariaLive.setAttribute('aria-atomic', 'true');
    this.ariaLiveEl = ariaLive;

    stage.append(canvas, mirror, ariaCell, ariaLive);
    workspace.appendChild(stage);
    root.appendChild(workspace);

    // 4. Footer (Sheet Tabs + LAN Sync + Peer Badges + Aggregates + Zoom)
    const footer = document.createElement('div');
    footer.className = 'rs-footer';

    const tabsStrip = document.createElement('div');
    tabsStrip.className = 'rs-tabs-strip';
    tabsStrip.setAttribute('role', 'tablist');
    this.tabsStripEl = tabsStrip;

    const statusRight = document.createElement('div');
    statusRight.className = 'rs-status-right';
    this.statusRightEl = statusRight;

    footer.append(tabsStrip, statusRight);
    root.appendChild(footer);

    // 5. Floating Popups & Modals Layer
    const overlayLayer = document.createElement('div');
    overlayLayer.addEventListener('focusin', (e) => {
      const target = e.target as HTMLElement | null;
      if (target && target.tagName === 'INPUT' && target.dataset?.['rsRefEdit']) {
        this.lastFocusedRefEditInput = target as HTMLInputElement;
      }
    });
    this.overlayLayerEl = overlayLayer;
    root.appendChild(overlayLayer);

    // 5b. Delayed (> 300 ms) Non-Blocking Loading Progress Overlay
    const loadingOverlay = document.createElement('div');
    loadingOverlay.className = 'rs-loading-overlay';
    loadingOverlay.setAttribute('role', 'status');
    loadingOverlay.setAttribute('aria-live', 'polite');
    loadingOverlay.hidden = true;

    const loadingCard = document.createElement('div');
    loadingCard.className = 'rs-loading-card';

    const loadingHead = document.createElement('div');
    loadingHead.className = 'rs-loading-head';

    const loadingTitle = document.createElement('div');
    loadingTitle.className = 'rs-loading-title';
    loadingTitle.textContent = this.controller.messages.loadingWorkbook;

    const loadingPct = document.createElement('span');
    loadingPct.className = 'rs-loading-pct';

    loadingHead.append(loadingTitle, loadingPct);

    const loadingTrack = document.createElement('div');
    loadingTrack.className = 'rs-loading-track';
    const loadingBar = document.createElement('div');
    loadingBar.className = 'rs-loading-bar';
    loadingBar.dataset.indeterminate = 'true';
    loadingTrack.appendChild(loadingBar);

    const loadingPhase = document.createElement('div');
    loadingPhase.className = 'rs-loading-phase';
    loadingPhase.textContent = this.controller.messages.loadingWorkbook;

    loadingCard.append(loadingHead, loadingTrack, loadingPhase);
    loadingOverlay.appendChild(loadingCard);
    this.loadingOverlayEl = loadingOverlay;
    this.loadingTitleEl = loadingTitle;
    this.loadingPhaseEl = loadingPhase;
    this.loadingBarEl = loadingBar;
    this.loadingPctEl = loadingPct;
    root.appendChild(loadingOverlay);

    // Hidden file input for CSV / XLS / XLSX import
    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.accept = '.csv,.tsv,.xls,.xlsx';
    fileInput.hidden = true;
    fileInput.addEventListener('change', async () => {
      const file = fileInput.files?.[0];
      fileInput.value = '';
      if (!file) return;
      if (file.size > RSpreadsheetElement.MAX_IMPORT_FILE_BYTES) {
        const err = Object.assign(new Error('FILE_TOO_LARGE'), {
          code: 'WASM_INPUT_TOO_LARGE',
          actualBytes: file.size,
          maxBytes: RSpreadsheetElement.MAX_IMPORT_FILE_BYTES,
        });
        this.reportUiError('data', err, 'importError');
        return;
      }
      try {
        this.beginLoadingIndicator(file.name);
        try {
          const buf = new Uint8Array(await file.arrayBuffer());
          await this.loadBytes(buf, false);
        } finally {
          this.endLoadingIndicator();
        }
        this.dismissErrorBanner();
      } catch (err) {
        this.reportUiError('data', err, 'importError');
      }
    });
    this.fileInputEl = fileInput;
    root.appendChild(fileInput);

    shadow.appendChild(root);

    this.cellPrompt = this.createCellPrompt(stage);
    this.rebindRuntimeControllers();
    this.bindCanvasPointerAndWheel(canvas, stage);
    this.rebuildToolbarDom();
  }

  /** Brackets and buttons of row and column groups; loaded with the first sheet that has any. */
  private syncOutlineGutter(): void {
    if (this.outlineGutter) return this.outlineGutter.update();
    const outline = this.backend.getOutline?.(this.backend.getActiveSheetIndex());
    const stage = this.canvasStageEl;
    if (!stage || !outline?.some((axis) => axis.depth) || outline === this.outlineAskedFor) return;
    this.outlineAskedFor = outline;
    const element = this;
    withExtras(this.featureHost(), (extras) => {
      this.outlineGutter ??= new extras.OutlineGutter(stage, {
        get backend() {
          return element.backend;
        },
        get readOnly() {
          return element.readOnly;
        },
        get viewport() {
          return element.currentViewMode === 'page-layout' ? null : (element.renderer?.viewport ?? null);
        },
        say: (text) => this.featureHost().say(text),
        act: (axis, action, level, first) => {
          if (this.inputController?.isEditing) this.inputController.commitEdit();
          const host = this.featureHost();
          const spans = [[first, first]] as const;
          host.edit((b) =>
            b.editOutline!(host.sheet, axis === 'row' ? spans : [], axis === 'col' ? spans : [], action, level),
          );
        },
        addStyles: (css) => applyShadowCss(this.shadowRoot!, css),
        resized: () => {
          this.resizeViewport();
          this.inputController?.repositionTextareaMirror();
        },
        focusGrid: () => this.mirrorEl?.focus({ preventScroll: true }),
      });
      this.outlineGutter.update();
    }, true);
  }

  private rebindRuntimeControllers(): void {
    const canvas = this.canvasEl;
    const mirror = this.mirrorEl;
    if (!canvas || !mirror) return;

    const reducedMotion =
      typeof window !== 'undefined' && typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-reduced-motion: reduce)').matches
        : false;

    this.renderer?.dispose();
    this.renderer = new CanvasViewportRenderer({
      canvas,
      backend: this.backend,
      themeMode: this.controller.effectiveThemeMode,
      pluginRegistry: this.plugins,
      reducedMotion,
    });
    this.renderer.onFrame = () => this.syncOutlineGutter();
    this.lastPageBreakOverlayKey = '';
    if (this.animationsPaused) {
      this.renderer.setExternalPaused(true);
    }
    if (this.focusCrosshairEnabled) {
      this.renderer.setFocusCrosshair(true);
    }

    this.inputController?.dispose();
    this.inputController = new SpreadsheetInputController({
      backend: this.backend,
      renderer: this.renderer,
      textarea: mirror,
      ariaLiveRegion: this.ariaLiveEl,
      ariaActiveCellNode: this.ariaCellEl,
      readOnly: this.hasAttribute('readonly') || this.isViewerMode,
      callbacks: {
        onSelectionChange: (info) => {
          if (!this.inputController?.isEditing) this.scrolledSheet = this.selectedSheet = this.activeSheetId;
          this.lastAddressLabel = info.addressLabel;
          if (this.nameBoxEl) {
            this.nameBoxEl.value = info.addressLabel;
          }
          this.refreshFormulaBar(info.activeCell);
          this.controller.broadcastLocalPresence(info.activeCell, info.primaryRange);
          this.updateStatusBar();
          this.syncToolbarActiveStates();
          this.fillOptionsEl?.remove();
          this.syncNote();
          this.reportSelection(info);
          this.notifySelectionListeners();
        },
        onEditDraftChange: (draftText, isEditing, caretPos) => {
          this.renderer?.setHandleHidden(isEditing);
          if (!this.formulaInputEl) return;
          if (isEditing) {
            const effectiveCaret = caretPos ?? draftText.length;
            if (this.shadowRoot?.activeElement !== this.formulaInputEl) {
              this.formulaInputEl.value = draftText;
              this.refreshAutocomplete(draftText, effectiveCaret);
            }
            this.refreshFormulaAssist(draftText, effectiveCaret, true);
          } else {
            this.hideAutocomplete();
            this.clearFormulaAssist();
            this.refreshFormulaBar();
          }
        },
        onEditKeyDown: (ev) => this.handleInlineEditKeyDown(ev),
        getFormulaBarState: () => {
          if (!this.formulaInputEl) return null;
          return {
            focused: this.shadowRoot?.activeElement === this.formulaInputEl,
            value: this.formulaInputEl.value,
            selectionStart: this.formulaInputEl.selectionStart ?? this.formulaInputEl.value.length,
            selectionEnd: this.formulaInputEl.selectionEnd ?? this.formulaInputEl.value.length,
          };
        },
        onPointModeDraftUpdate: (nextText, caretPos, source) => {
          if (this.formulaInputEl) {
            this.formulaInputEl.value = nextText;
            if (source === 'formula-bar') {
              this.formulaInputEl.focus({ preventScroll: true });
              this.formulaInputEl.setSelectionRange(caretPos, caretPos);
            }
          }
          this.refreshAutocomplete(nextText, caretPos);
          this.refreshFormulaAssist(nextText, caretPos, true);
        },
        onDataMutated: () => this.updateStatusBar(),
        onEditError: (err) => {
          this.reportUiError('data', err, 'editError');
        },
        onEditCommitRejected: (source, draftText, selStart, selEnd) => {
          if (this.formulaInputEl) {
            this.formulaInputEl.value = draftText;
          }
          if (source === 'formula-bar' && this.formulaInputEl) {
            this.formulaInputEl.focus({ preventScroll: true });
            this.formulaInputEl.setSelectionRange?.(selStart, selEnd);
          } else if (this.mirrorEl) {
            this.mirrorEl.focus({ preventScroll: true });
            this.mirrorEl.setSelectionRange?.(selStart, selEnd);
          }
          this.refreshFormulaAssist(draftText, selEnd, true);
        },
        onEditCanceled: () => {
          if (this.errorBannerSource === 'data') {
            this.dismissErrorBanner();
          }
        },
        onClipboardWrite: (payload) => {
          this.writeClipboardPayload(payload);
        },
        onPasteNotice: (notice) => {
          if (notice.code === 'EXTERNAL_FORMULA_PASTED_AS_VALUES' && notice.count > 0) {
            const text = this.controller.messages.externalFormulaPastedAsValuesNotice.replace(
              '{0}',
              String(notice.count),
            );
            this.showErrorMessage(text);
          }
          if (typeof CustomEvent !== 'undefined') {
            this.dispatchEvent(
              new CustomEvent('rs-paste-notice', {
                detail: notice,
                bubbles: true,
                composed: true,
              }),
            );
          }
        },
        onRequestFind: (replaceMode) => this.showFindReplaceBar(replaceMode),
        onRequestPrint: () => this.requestPrintFromUi(),
        onConfirmMoveOverwrite: (_target, onConfirmed) => {
          const msg = this.controller.messages;
          this.openDialog({
            title: msg.confirmOverwriteTitle,
            okLabel: msg.applyOk,
            widthPx: 380,
            build: (form) => {
              form.note(msg.confirmMoveOverwriteBody).style.color = 'inherit';
            },
            submit: () => {
              onConfirmed();
            },
          });
        },
        onPageBreakDrop: (drop) => this.applyPageBreakDrop(drop),
        onRefEditPointerRange: (range, phase) => this.applyRefEditPointerRange(range, phase),
        onRequestFilterPopup: (col, rect) => {
          if (this.readOnly) return;
          const pos = this.stageToRootCoords(rect.x, rect.y + 4);
          this.showFilterPopup(col, pos.x, pos.y);
        },
        onRequestContextMenu: (info) => {
          const pos = this.stageToRootCoords(info.clientX, info.clientY);
          this.showContextMenu(info.target, pos.x, pos.y, info.row, info.col);
        },
        onRequestChartEdit: (id) => editChart(this.featureHost(), id),
        onRequestDrawingMenu: ({ clientX, clientY }, item) => {
          const host = this.featureHost();
          const change: MenuItem = { icon: 'chart', label: host.say(EDIT_CHART), run: () => editChart(host, item.id) };
          const remove: MenuItem = {
            icon: 'delete',
            label: item.chart ? host.say(DELETE_CHART) : this.controller.messages.deleteDrawing,
            shortcut: 'Delete',
            danger: true,
            run: () => this.inputController?.deleteSelectedDrawing(),
          };
          this.openMenu(item.chart ? [change, remove] : [remove], this.stageToRootCoords(clientX, clientY));
        },
        onRequestCommand: (id) => {
          if (id === 'quick-sum') {
            if (!this.readOnly) this.insertQuickSum();
            return;
          }
          if (id === 'toggle-filter') {
            if (!this.readOnly) this.toggleAutoFilter();
            return;
          }
          if (id === 'insert-sheet') {
            if (!this.readOnly) {
              this.edit((b) => b.addSheet());
              this.syncDomChrome();
              this.renderer?.renderNow();
            }
            return;
          }
          if (id === 'delete-struct' || id === 'insert-struct') {
            if (!this.readOnly) this.runStructuralInsertOrDelete(id === 'insert-struct');
            return;
          }
          if (id === 'format-cells') {
            if (!this.readOnly) this.openFormatCellsDialog();
            return;
          }
          const feature = featureById(id);
          const host = this.featureHost();
          if (feature && this.canRunFeature(feature, host)) feature.run(host);
        },
        onFilled: (fill) => this.showFillOptions(fill),
        onFormatPainterChange: () => this.syncToolbarActiveStates(),
        onRequestHistoryStep: (redo) => this.stepHistory(redo),
        onSheetSwitched: () => {
          this.placeActiveSheet();
          this.syncDomChrome();
          if (this.inputController?.isEditing) {
            const fbFocused = this.shadowRoot?.activeElement === this.formulaInputEl;
            const draft = fbFocused
              ? (this.formulaInputEl?.value ?? '')
              : (this.mirrorEl?.value ?? this.formulaInputEl?.value ?? '');
            const caret = fbFocused
              ? (this.formulaInputEl?.selectionStart ?? draft.length)
              : (this.mirrorEl?.selectionStart ?? draft.length);
            this.refreshFormulaAssist(draft, caret, true);
          }
        },
        onInvalidInput: (alert, answers) => {
          this.openDialog(
            validationAlertDialog(this.featureHost(), alert, {
              ...answers,
              retry: () => {
                if (answers.retry) answers.retry();
                else mirror.select();
              },
            }),
          );
        },
        onActiveCellPlaced: () => this.cellPrompt?.update(),
        onRequestCellList: () => this.cellPrompt?.openList() ?? false,
      },
    });
  }

  /** Commits an open edit, then continues, unless its entry breaks a rule and the user takes it back. */
  private afterEdit(then: () => void): void {
    if (this.inputController?.leaveEdit(then) ?? true) then();
  }

  private get activeSheetId(): number {
    return this.backend.listSheets()[this.backend.getActiveSheetIndex()]?.id ?? -1;
  }

  private showSheet(index: number): void {
    this.backend.setActiveSheetIndex(index);
    this.placeActiveSheet();
  }

  /** Once another sheet is active: puts away the scroll position and selection of the last one, brings back its own. */
  private placeActiveSheet(): void {
    const id = this.activeSheetId;
    const input = this.inputController;
    if (id !== this.scrolledSheet) {
      const { scrollX = 0, scrollY = 0 } = this.renderer?.viewport ?? {};
      this.sheetScrollById.set(this.scrolledSheet, { scrollX, scrollY });
      this.scrolledSheet = id;
      this.renderer?.setViewport(this.sheetScrollById.get(id) ?? { scrollX: 0, scrollY: 0 }, false);
    }
    // An open formula edit picks cells on other sheets; the selection stays on its own.
    if (!input || input.isEditing || id === this.selectedSheet) return;
    this.sheetPlaces.set(this.selectedSheet, input.captureStateSnapshot());
    this.selectedSheet = id;
    input.placeSelection(this.sheetPlaces.get(id) ?? null);
  }

  /** Undoes or redoes one step, then goes to where it was made: a change off screen looks like none. */
  private stepHistory(redo: boolean): boolean {
    const before = new Set(this.backend.listSheets().map((s) => s.id));
    if (!this.edit((b) => (redo ? b.redo(Date.now()) : b.undo(Date.now())))) return false;
    const history = this.undoPlaces.get(this.backend);
    const step = history?.steps[history.depth - (redo ? 1 : 0)];
    const sheets = this.backend.listSheets();
    const broughtBack = sheets.findIndex((s) => !before.has(s.id) && !s.hidden);
    if (broughtBack >= 0 && !this.inputController?.isEditing) {
      if (broughtBack !== this.backend.getActiveSheetIndex()) this.showSheet(broughtBack);
      this.syncDomChrome();
      return true;
    }
    const sheet = sheets.findIndex((s) => s.id === step?.sheet && !s.hidden);
    if (step && sheet >= 0 && !this.inputController?.isEditing) {
      if (sheet !== this.backend.getActiveSheetIndex()) {
        this.showSheet(sheet);
        this.syncDomChrome();
      }
      this.inputController?.placeSelection(step.place, true);
    }
    return true;
  }

  private notePlaceOfEdit(kind: SheetEdit['kind']): void {
    const depth = this.backend.undoDepth?.();
    const place = this.inputController?.captureStateSnapshot();
    if (depth === undefined || !place) return;
    const history = this.undoPlaces.get(this.backend) ?? { depth: 0, steps: [] };
    if (kind !== 'undo' && kind !== 'redo' && depth > 0 && depth !== history.depth) {
      history.steps[depth - 1] = { sheet: this.selectedSheet, place };
      delete history.steps[depth - 200];
    }
    history.depth = depth;
    this.undoPlaces.set(this.backend, history);
  }

  /** Switches sheets directly without committing while cross-sheet Point Mode or origin edit sheet is targeted. */
  private switchSheetOrPointMode(targetSheetIdx: number): void {
    const curSheetIdx = this.backend.getActiveSheetIndex();
    if (targetSheetIdx === curSheetIdx) return;
    const isReturningToOriginEditSheet =
      Boolean(this.inputController?.isEditing) &&
      targetSheetIdx === this.inputController?.currentEditSheetIndex;
    if (isReturningToOriginEditSheet || this.inputController?.canPointModeAcceptReference()) {
      this.showSheet(targetSheetIdx);
      this.syncDomChrome();
      this.inputController?.repositionTextareaMirror();
      this.syncNote();
      const fbFocused =
        this.shadowRoot?.activeElement === this.formulaInputEl ||
        this.inputController?.activeEditSource === 'formula-bar';
      const draft = fbFocused
        ? (this.formulaInputEl?.value ?? '')
        : (this.mirrorEl?.value ?? this.formulaInputEl?.value ?? '');
      const caret = fbFocused
        ? (this.formulaInputEl?.selectionStart ?? draft.length)
        : (this.mirrorEl?.selectionStart ?? draft.length);
      this.refreshFormulaAssist(draft, caret, true);
      this.positionFormulaPopups();
      if (this.currentViewMode === 'page-layout') {
        this.syncPageLayoutView();
      }
      this.renderer?.renderNow();
      return;
    }
    this.afterEdit(() => {
      this.showSheet(targetSheetIdx);
      this.syncDomChrome();
      this.inputController?.repositionTextareaMirror();
      this.syncNote();
      if (this.currentViewMode === 'page-layout') {
        this.syncPageLayoutView();
      }
      this.renderer?.renderNow();
    });
  }

  private applyRefEditPointerRange(
    range: CellRange,
    phase: 'start' | 'move' | 'end',
  ): boolean {
    if (!this.overlayLayerEl) return false;
    const scrim = this.overlayLayerEl.querySelector<HTMLElement>('.rs-modal-scrim');
    if (!scrim || scrim.dataset['refPicking'] !== 'true') return false;
    const active = this.shadowRoot?.activeElement as HTMLElement | null;
    const input =
      active && active.tagName === 'INPUT' && active.dataset?.['rsRefEdit']
        ? (active as HTMLInputElement)
        : this.lastFocusedRefEditInput && scrim.contains(this.lastFocusedRefEditInput)
          ? this.lastFocusedRefEditInput
          : null;
    if (!input) return false;
    const mode = input.dataset['rsRefEdit'] ?? 'range';
    const norm = normalizeRange(range);
    const lock = (r: number, c: number): string => `$${colIndexToLetters(c)}$${r + 1}`;
    const plain = (r: number, c: number): string => `${colIndexToLetters(c)}${r + 1}`;
    const isSingle = norm.startRow === norm.endRow && norm.startCol === norm.endCol;
    const sheetIdx = this.backend.getActiveSheetIndex();
    let formatted: string;
    if (mode === 'cell') {
      formatted = plain(norm.startRow, norm.startCol);
    } else if (mode === 'formula-range') {
      const sheetName = this.backend.listSheets()[sheetIdx]?.name ?? '';
      const escapedSheet = formatSheetPrefixForFormula(sheetName);
      const body = isSingle
        ? lock(norm.startRow, norm.startCol)
        : `${lock(norm.startRow, norm.startCol)}:${lock(norm.endRow, norm.endCol)}`;
      formatted = `=${escapedSheet}${body}`;
    } else {
      formatted = isSingle
        ? plain(norm.startRow, norm.startCol)
        : `${plain(norm.startRow, norm.startCol)}:${plain(norm.endRow, norm.endCol)}`;
    }
    input.value = formatted;
    if (typeof CustomEvent !== 'undefined') {
      input.dispatchEvent(new CustomEvent('input', { bubbles: true }));
    }
    this.renderer?.setFormulaRefHighlights([
      {
        sheetIdx,
        range: norm,
        colorIndex: 0,
        active: true,
      },
    ]);
    if (phase === 'end') {
      input.focus({ preventScroll: true });
    }
    return true;
  }

  private createCellPrompt(stage: HTMLElement): CellPrompt {
    const element = this;
    return new CellPrompt(stage, {
      get backend() {
        return element.backend;
      },
      get viewport() {
        return element.renderer!.viewport;
      },
      get stageSize() {
        return element.cachedStageWidth > 0 && element.cachedStageHeight > 0
          ? { width: element.cachedStageWidth, height: element.cachedStageHeight }
          : undefined;
      },
      get activeCell() {
        return element.readOnly ? null : (element.inputController?.currentActiveCell ?? null);
      },
      get isEditing() {
        return Boolean(element.inputController?.isEditing);
      },
      get themeMode() {
        return element.controller.effectiveThemeMode;
      },
      get texts() {
        const {
          openCellList,
          emptyCellList,
          searchCellList,
          noCellListMatch,
          clearFilterSearch,
        } = element.controller.messages;
        return {
          openList: openCellList,
          emptyList: emptyCellList,
          searchList: searchCellList,
          noListMatch: noCellListMatch,
          clearSearch: clearFilterSearch,
        };
      },
      openPopup: (popup) => {
        element.closeFloatingMenus();
        element.overlayLayerEl?.append(popup);
      },
      closePopup: () => element.closeFloatingMenus(true),
      enter: ({ row, col }, input) => {
        element.inputController?.cancelEdit();
        element.inputController?.writeValidatedCell(
          element.backend.getActiveSheetIndex(),
          { row, col },
          input,
        );
      },
    });
  }

  /** Where cells are drawn, in pixels of the canvas. */
  private stageRect(range: CellRange): { left: number; top: number; right: number; bottom: number } {
    const b = this.backend;
    const sheet = b.getActiveSheetIndex();
    const m = b.getSheetMetrics(sheet);
    const { scrollX, scrollY, zoom = 1 } = this.renderer!.viewport;
    const x = (col: number): number =>
      zoom * (m.rowHeaderWidthPx + b.getColOffsetPx(sheet, col) - (col < m.frozenCols ? 0 : scrollX));
    const y = (row: number): number =>
      zoom * (m.colHeaderHeightPx + b.getRowOffsetPx(sheet, row) - (row < m.frozenRows ? 0 : scrollY));
    return {
      left: x(range.startCol),
      top: y(range.startRow),
      right: x(range.endCol) + zoom * b.getColWidthPx(sheet, range.endCol),
      bottom: y(range.endRow) + zoom * b.getRowHeightPx(sheet, range.endRow),
    };
  }

  /** Offers other ways to do the fill just made. Any later edit or selection takes the offer away. */
  private showFillOptions(fill: FillAction): void {
    if (!this.canvasStageEl) return;
    const label = this.sayLocalized({ vi: 'Tùy chọn điền', en: 'Fill options', zh: '填充选项' });
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'rs-btn rs-fill-options';
    button.title = label;
    button.setAttribute('aria-label', label);
    button.setAttribute('aria-haspopup', 'menu');
    button.innerHTML = renderIconSvg('settings', { size: 16 });
    button.addEventListener('click', () =>
      this.openMenu(
        FILL_OPTIONS.map(([mode, text]) => ({
          label: this.sayLocalized(text),
          run: () => {
            this.edit((b) => b.undo(Date.now()));
            this.edit((b) => b.fillRange(fill.sheet, fill.source, fill.target, Date.now(), mode));
            this.showFillOptions(fill);
          },
        })),
        button,
      ),
    );
    const filled = this.stageRect(fill.target);
    const { right, bottom } = filled;
    const clientWidth = this.cachedStageWidth || this.canvasStageEl.clientWidth;
    const clientHeight = this.cachedStageHeight || this.canvasStageEl.clientHeight;
    button.style.left = `${Math.min(clientWidth - 36, right + 6)}px`;
    button.style.top = `${Math.min(clientHeight - 36, bottom + 6)}px`;
    this.fillOptionsEl?.remove();
    this.fillOptionsEl = button;
    this.canvasStageEl.append(button);
    flashBlock(this.canvasStageEl, filled);
  }

  /** Shows the note of the cell under the pointer, otherwise that of the active cell. */
  private syncNote(): void {
    this.noteEl?.remove();
    if (!this.canvasStageEl || !this.renderer || this.inputController?.isEditing) return;
    const sheet = this.backend.getActiveSheetIndex();
    for (const cell of [this.hoveredCell, this.inputController?.currentActiveCell]) {
      if (!cell) continue;
      const at = this.backend.getMergedRegionAt(sheet, cell.row, cell.col) ?? {
        startRow: cell.row,
        startCol: cell.col,
        endRow: cell.row,
        endCol: cell.col,
      };
      const { comment, commentAuthor } = this.backend.getCellSnapshot(sheet, at.startRow, at.startCol);
      const link = cell === this.hoveredCell ? this.hoveredLink : null;
      if (!comment && !link) continue;
      const note = document.createElement('div');
      note.className = 'rs-note';
      note.setAttribute('role', 'note');
      if (commentAuthor) {
        const author = document.createElement('strong');
        author.textContent = commentAuthor;
        note.append(author);
      }
      if (comment) note.append(comment);
      if (link) {
        const address = document.createElement('div');
        address.className = 'rs-note-link';
        address.textContent = link.tooltip || link.target || link.location || '';
        const hint = document.createElement('div');
        hint.className = 'rs-note-hint';
        hint.textContent = this.linkHint();
        note.append(address, hint);
      }
      this.canvasStageEl.append(note);
      this.noteEl = note;
      const { left, top, right, bottom } = this.stageRect(at);
      const clientWidth = this.cachedStageWidth || this.canvasStageEl.clientWidth;
      const clientHeight = this.cachedStageHeight || this.canvasStageEl.clientHeight;
      const fitsRight = right + 8 + note.offsetWidth <= clientWidth;
      note.style.left = `${fitsRight ? right + 8 : Math.max(8, left - 8 - note.offsetWidth)}px`;
      note.style.top = `${Math.max(8, Math.min(clientHeight - note.offsetHeight - 8, top))}px`;
      // Scrolled out of sight.
      note.hidden = bottom <= 0 || top >= clientHeight || right <= 0 || left >= clientWidth;
      return;
    }
  }

  private linkHint(): string {
    return shortcutText(
      this.sayLocalized(
        this.readOnly
          ? { vi: 'Bấm để mở liên kết', en: 'Click to open the link', zh: '点击打开链接' }
          : { vi: 'Ctrl+bấm để mở liên kết', en: 'Ctrl+click to open the link', zh: '按住 Ctrl+点击打开链接' },
      ),
    );
  }

  private stageToRootCoords(
    stageX: number,
    stageY: number,
  ): { readonly x: number; readonly y: number } {
    if (!this.rootEl || !this.canvasStageEl) {
      return { x: stageX, y: stageY };
    }
    const rootRect = this.rootEl.getBoundingClientRect();
    const stageRect = this.canvasStageEl.getBoundingClientRect();
    return {
      x: Math.round(stageX + (stageRect.left - rootRect.left)),
      y: Math.round(stageY + (stageRect.top - rootRect.top)),
    };
  }

  private dismissErrorBanner(): void {
    this.errorBannerSource = null;
    this.errorBannerRecord = null;
    this.syncRejectedBannerActions();
    if (this.errorBannerEl) {
      this.errorBannerEl.hidden = true;
    }
    if (this.errorBannerTextEl) {
      this.errorBannerTextEl.textContent = '';
    }
  }

  private formatUiErrorMessage(err: unknown, fallbackGuidance: string): string {
    const obj = err && typeof err === 'object' ? (err as Record<string, unknown>) : null;
    if (obj?.code === 'UNSYNCED_REJECTED_DELTAS') {
      const count =
        typeof obj.rejectedCount === 'number'
          ? obj.rejectedCount
          : this.controller.unsyncedRejectedCount;
      return this.controller.messages.syncUnsyncedStoredNotice.replace('{0}', String(count));
    }
    const protocolMismatch = formatCollabProtocolMismatchError(err, this.controller.messages);
    if (protocolMismatch) {
      return protocolMismatch;
    }
    const rejectedOpMsg = formatCollabRejectedOpError(err, this.controller.messages);
    if (rejectedOpMsg) {
      return rejectedOpMsg;
    }

    if (obj?.code === ATTACHMENTS_OMITTED) {
      return this.controller.messages.syncAttachmentsOmitted;
    }
    const rawText = typeof obj?.message === 'string' ? obj.message.trim() : typeof err === 'string' ? err.trim() : '';
    const codeStr =
      typeof obj?.code === 'string'
        ? obj.code
        : /^\[([A-Z0-9_]+)\]/.exec(rawText)?.[1] ?? '';

    if (codeStr === 'WASM_INPUT_TOO_LARGE' || codeStr === 'FILE_TOO_LARGE') {
      const details = obj?.details && typeof obj.details === 'object' ? (obj.details as Record<string, unknown>) : null;
      const actualBytes =
        typeof obj?.actualBytes === 'number'
          ? obj.actualBytes
          : typeof details?.actualBytes === 'number'
            ? details.actualBytes
            : (() => {
                const m = /\((\d+)\s+byte/i.exec(rawText);
                return m ? Number(m[1]) : NaN;
              })();
      const maxBytes =
        typeof obj?.maxBytes === 'number'
          ? obj.maxBytes
          : typeof details?.maxBytes === 'number'
            ? details.maxBytes
            : RSpreadsheetElement.MAX_IMPORT_FILE_BYTES;
      const maxMib = Math.round(maxBytes / (1024 * 1024)).toString();
      const actualMib = Number.isFinite(actualBytes)
        ? (actualBytes / (1024 * 1024)).toFixed(1)
        : `>${maxMib}`;
      return this.controller.messages.fileTooLargeError
        .replace('{0}', actualMib)
        .replace('{1}', maxMib);
    }

    if (
      codeStr === 'WASM_DECOMPRESSION_LIMIT' ||
      codeStr === 'DECOMPRESSION_LIMIT_EXCEEDED' ||
      codeStr === 'BUDGET_EXCEEDED' ||
      /ZIP decompression limit/i.test(rawText)
    ) {
      const details = obj?.details && typeof obj.details === 'object' ? (obj.details as Record<string, unknown>) : null;
      const maxBytes =
        typeof obj?.maxBytes === 'number'
          ? obj.maxBytes
          : typeof details?.maxBytes === 'number'
            ? details.maxBytes
            : (() => {
                const m = /\((\d+)\s*(?:bytes?|MiB)\)/i.exec(rawText);
                if (!m) return 8192 * 1024 * 1024;
                const val = Number(m[1]);
                return /MiB/i.test(m[0]) ? val * 1024 * 1024 : val;
              })();
      const maxMib = Math.max(1, Math.round(maxBytes / (1024 * 1024))).toString();
      return this.controller.messages.decompressionLimitError.replace('{0}', maxMib);
    }

    if (codeStr === 'WASM_INVALID_EXTERNAL_LINK') {
      const idxMatch = /\[(\d+)\]/.exec(rawText);
      const linkIdx = idxMatch?.[1] ?? '?';
      const avail = String(this.backend.getExternalLinkCount?.() ?? 0);
      return this.controller.messages.invalidExternalLinkError
        .replace('{0}', linkIdx)
        .replace('{1}', avail);
    }

    const detail = rawText ? this.localizeEngineMessage(rawText) : '';
    if (!detail) {
      return fallbackGuidance;
    }
    if (codeStr === 'WASM_FORMULA_ERROR') {
      return detail;
    }
    return codeStr === 'WASM_WORKBOOK_ERROR' || detail === fallbackGuidance
      ? detail
      : `${fallbackGuidance} (${detail})`;
  }

  /** Translates structured `[WASM_*]` engine diagnostics into `vi-VN`, `en-US`, or `zh-CN`. */
  private localizeEngineMessage(message: string): string {
    return localizeWasmEngineErrorMessage(message, this.controller.locale);
  }

  private get isVietnamese(): boolean {
    return normalizeSupportedLocale(this.controller.locale) === 'vi-VN';
  }

  private get isChinese(): boolean {
    return normalizeSupportedLocale(this.controller.locale) === 'zh-CN';
  }

  private sayLocalized(text: Localized): string {
    return localize(text, this.controller.locale);
  }

  private ensureLocalePackLoaded(locale: SupportedLocaleId): void {
    const code = normalizeSupportedLocale(locale);
    if (isLocalePackLoaded(code)) return;
    void loadLocalePack(code).then((pack) => {
      if (!pack) return;
      if (normalizeSupportedLocale(this.controller.locale) !== pack.code) return;
      this.syncLocaleLabels();
      this.rebuildToolbarDom();
      this.syncToolbarActiveStates();
      this.syncDomChrome();
      this.renderer?.renderNow();
    });
  }

  private showCollabUnsyncedBanner(count: number): void {
    if (!this.errorBannerEl || !this.errorBannerTextEl) return;
    const recordErr = { code: 'UNSYNCED_REJECTED_DELTAS', rejectedCount: count };
    this.errorBannerSource = 'collab';
    this.errorBannerRecord = { err: recordErr, fallbackKey: 'syncUnsyncedStoredNotice' };
    this.errorBannerTextEl.textContent = this.formatUiErrorMessage(
      recordErr,
      this.controller.messages.syncUnsyncedStoredNotice,
    );
    this.syncRejectedBannerActions();
    this.errorBannerEl.hidden = false;
  }

  private syncRejectedBannerActions(): void {
    if (!this.errorBannerActionsEl) return;
    const show =
      this.errorBannerSource === 'collab' &&
      this.controller.unsyncedRejectedCount > 0 &&
      this.controller.hasCollabRejectedActions;
    this.errorBannerActionsEl.hidden = !show;
    if (show) {
      if (
        this.errorBannerEl &&
        this.errorBannerActionsEl.parentElement !== this.errorBannerEl
      ) {
        if (this.errorBannerCloseBtn && this.errorBannerCloseBtn.parentElement === this.errorBannerEl) {
          this.errorBannerEl.insertBefore(this.errorBannerActionsEl, this.errorBannerCloseBtn);
        } else {
          this.errorBannerEl.appendChild(this.errorBannerActionsEl);
        }
      }
    } else if (this.errorBannerActionsEl.parentElement) {
      this.errorBannerActionsEl.remove();
    }
    if (this.errorBannerRetryBtn) {
      this.errorBannerRetryBtn.textContent = this.controller.messages.syncRetryRejected;
    }
    if (this.errorBannerDiscardBtn) {
      this.errorBannerDiscardBtn.textContent = this.controller.messages.syncDiscardRejected;
    }
  }

  private reportUiError(
    source: 'data' | 'plugin' | 'collab' | 'element',
    err: unknown,
    fallbackKey: keyof ChromeMessages,
    showBanner = true,
  ): string {
    const fallbackGuidance = this.controller.messages[fallbackKey];
    const message = this.formatUiErrorMessage(err, fallbackGuidance);
    const code =
      err && typeof err === 'object' && 'code' in err
        ? (err as { code?: string | number }).code
        : undefined;

    if (showBanner && this.errorBannerEl && this.errorBannerTextEl) {
      if (this.errorBannerCloseLabelNeedsSync() && this.errorBannerCloseBtn) {
        this.errorBannerCloseBtn.title = this.controller.messages.close;
        this.errorBannerCloseBtn.setAttribute('aria-label', this.controller.messages.close);
      }
      this.errorBannerSource = source;
      this.errorBannerRecord = { err, fallbackKey };
      this.errorBannerTextEl.textContent = message;
      this.syncRejectedBannerActions();
      this.errorBannerEl.hidden = false;
    }

    if (typeof CustomEvent !== 'undefined') {
      const errRec = err && typeof err === 'object' ? (err as Record<string, unknown>) : null;
      const rejectedSeq =
        typeof errRec?.rejectedSeq === 'number' ? errRec.rejectedSeq : undefined;
      const rejectedCount =
        typeof errRec?.rejectedCount === 'number' ? errRec.rejectedCount : undefined;
      const localChangeUnsynced =
        typeof errRec?.localChangeUnsynced === 'boolean' ? errRec.localChangeUnsynced : undefined;
      this.dispatchEvent(
        new CustomEvent('rs-error', {
          detail: {
            source,
            ...(code !== undefined ? { code } : {}),
            ...(rejectedSeq !== undefined ? { rejectedSeq } : {}),
            ...(rejectedCount !== undefined ? { rejectedCount } : {}),
            ...(localChangeUnsynced !== undefined ? { localChangeUnsynced } : {}),
            message,
            cause: err,
          },
          bubbles: true,
        }),
      );
    }

    return message;
  }

  private errorBannerCloseLabelNeedsSync(): boolean {
    const btn = this.errorBannerCloseBtn;
    return Boolean(btn && btn.title !== this.controller.messages.close);
  }

  private currentZoomPercent(): number {
    return Math.round((this.renderer?.viewport.zoom ?? 1) * 100);
  }

  /** Shows or hides the keyboard of a phone; a hardware keyboard types either way. */
  private setSoftKeyboard(shown: boolean): void {
    const mirror = this.mirrorEl;
    const mode = shown ? 'text' : 'none';
    if (!mirror || mirror.inputMode === mode) return;
    const hadFocus = this.shadowRoot?.activeElement === mirror;
    // A phone reads the mode when the field gets the focus.
    if (hadFocus) mirror.blur();
    mirror.inputMode = mode;
    if (hadFocus) mirror.focus({ preventScroll: true });
  }

  /** Moves the sheet by CSS pixels, adding rows and columns past the last one; `false` at its edge. */
  private scrollGridBy(dxCss: number, dyCss: number): boolean {
    if (!this.renderer) return false;
    const vp = this.renderer.viewport;
    const zoom = vp.zoom ?? 1;
    const sheetIdx = this.backend.getActiveSheetIndex();
    let metrics = this.backend.getSheetMetrics(sheetIdx);
    const [dx, dy] = [dxCss / zoom, dyCss / zoom];
    let boundary = this.renderer.getSheetBoundaryMaxScroll(metrics);
    let maxScrollX = boundary.maxScrollX;
    let maxScrollY = boundary.maxScrollY;

    // Google Sheets elastic virtual scroll-space expansion when wheeling past bottom/right boundary
    // (only expands once the viewport has already reached the current sheet boundary).
    const pushRight =
      dx > 0 &&
      vp.scrollX >= maxScrollX - 2 &&
      vp.scrollX + dx > maxScrollX &&
      metrics.colCount < EXCEL_MAX_COLS;
    const pushBottom =
      dy > 0 &&
      vp.scrollY >= maxScrollY - 2 &&
      vp.scrollY + dy > maxScrollY &&
      metrics.rowCount < EXCEL_MAX_ROWS;
    if ((pushRight || pushBottom) && typeof this.backend.ensureGridSize === 'function') {
      const extraRows = pushBottom
        ? Math.max(
            40,
            Math.ceil((vp.scrollY + dy - maxScrollY) / Math.max(1, metrics.defaultRowHeightPx)) + 20,
          )
        : 0;
      const extraCols = pushRight
        ? Math.max(
            6,
            Math.ceil((vp.scrollX + dx - maxScrollX) / Math.max(1, metrics.defaultColWidthPx)) + 4,
          )
        : 0;
      if (
        this.backend.ensureGridSize(
          sheetIdx,
          Math.min(EXCEL_MAX_ROWS, metrics.rowCount + extraRows),
          Math.min(EXCEL_MAX_COLS, metrics.colCount + extraCols),
        )
      ) {
        metrics = this.backend.getSheetMetrics(sheetIdx);
        boundary = this.renderer.getSheetBoundaryMaxScroll(metrics);
        maxScrollX = boundary.maxScrollX;
        maxScrollY = boundary.maxScrollY;
      }
    }

    const scrollX = Math.min(maxScrollX, Math.max(0, vp.scrollX + dx));
    const scrollY = Math.min(maxScrollY, Math.max(0, vp.scrollY + dy));
    if (scrollX === vp.scrollX && scrollY === vp.scrollY) return false;
    this.renderer.setViewport({ scrollX, scrollY });
    this.inputController?.repositionTextareaMirror();
    this.positionFormulaPopups();
    this.fillOptionsEl?.remove();
    this.hoveredCell = null;
    this.syncNote();
    return true;
  }

  private bindCanvasPointerAndWheel(canvas: HTMLCanvasElement, stage: HTMLDivElement): void {
    canvas.addEventListener('contextmenu', (e) => e.preventDefault());
    canvas.addEventListener('mousedown', (e) => {
      if (e.button === 0) {
        e.preventDefault();
      }
    });
    const sameCell = (a: CellCoord | null, b: CellCoord | null): boolean => a?.row === b?.row && a?.col === b?.col;
    const linkAt = (cell: CellCoord | null): HyperlinkTarget | null => {
      if (!cell) return null;
      const sheet = this.backend.getActiveSheetIndex();
      const merged = this.backend.getMergedRegionAt(sheet, cell.row, cell.col);
      return this.backend.getHyperlink?.(sheet, merged?.startRow ?? cell.row, merged?.startCol ?? cell.col) ?? null;
    };
    // While editing, a plain click has to be free to select the cell.
    const opensLink = (e: MouseEvent): boolean => this.readOnly || e.ctrlKey || e.metaKey;
    const tryPointerCaptureOp = (op: () => void): boolean => {
      try {
        op();
        return true;
      } catch {
        return false;
      }
    };
    const toCanvasPointerEvent = (e: MouseEvent | PointerEvent): {
      readonly offsetX: number;
      readonly offsetY: number;
      readonly button: number;
      readonly buttons: number | undefined;
      readonly ctrlKey: boolean;
      readonly metaKey: boolean;
      readonly shiftKey: boolean;
      readonly detail: number;
      preventDefault(): void;
    } => {
      const rect = canvas.getBoundingClientRect?.();
      const useClient =
        Boolean(rect && rect.width > 0 && rect.height > 0) &&
        typeof e.clientX === 'number' &&
        typeof e.clientY === 'number' &&
        (e.clientX !== 0 || e.clientY !== 0 || e.target !== canvas);
      return {
        offsetX: useClient && rect ? e.clientX - rect.left : e.offsetX,
        offsetY: useClient && rect ? e.clientY - rect.top : e.offsetY,
        button: e.button,
        buttons: typeof e.buttons === 'number' ? e.buttons : undefined,
        ctrlKey: e.ctrlKey,
        metaKey: e.metaKey,
        shiftKey: e.shiftKey,
        detail: e.detail,
        preventDefault: () => e.preventDefault(),
      };
    };

    let pressed: CellCoord | null = null;
    let primaryDragging = false;
    const detachWindowDragListeners = (): void => {
      this.activeCanvasDragCleanup?.();
      this.activeCanvasDragCleanup = null;
    };

    const onPointerEnd = (e: PointerEvent | MouseEvent): void => {
      primaryDragging = false;
      detachWindowDragListeners();
      if ('pointerId' in e && typeof e.pointerId === 'number') {
        const pid = e.pointerId;
        tryPointerCaptureOp(() => {
          if (canvas.hasPointerCapture(pid)) {
            canvas.releasePointerCapture(pid);
          }
        });
      }
      this.inputController?.handlePointerUp(toCanvasPointerEvent(e));
    };
    // The system took the pointer away: nothing was dropped, so the drag must not take effect.
    const onPointerCancel = (): void => {
      primaryDragging = false;
      this.cancelActivePointerInteraction();
    };

    canvas.addEventListener('pointerdown', (e) => {
      if (!this.openDialogUsesGrid()) this.closeFloatingMenus();
      this.renderer?.setTouchHandle(e.pointerType === 'touch');
      if (e.pointerType === 'touch') return;
      const pev = toCanvasPointerEvent(e);
      if (e.button === 0) {
        e.preventDefault();
        primaryDragging = true;
        tryPointerCaptureOp(() => canvas.setPointerCapture(e.pointerId));
        detachWindowDragListeners();
        if (typeof window !== 'undefined' && typeof window.addEventListener === 'function') {
          const isFromCanvas = (we: Event): boolean => {
            if (we.target === canvas) return true;
            const path = typeof we.composedPath === 'function' ? we.composedPath() : null;
            return Boolean(path && path.length > 0 && path[0] === canvas);
          };
          const onWinMove = (we: PointerEvent | MouseEvent): void => {
            if (!primaryDragging || isFromCanvas(we)) return;
            this.inputController?.handlePointerMove(toCanvasPointerEvent(we));
          };
          const onWinEnd = (we: PointerEvent | MouseEvent): void => {
            if (!primaryDragging) return;
            onPointerEnd(we);
          };
          const onWinCancel = (): void => onPointerCancel();
          const supportsPointer = typeof PointerEvent !== 'undefined';
          if (supportsPointer) {
            window.addEventListener('pointermove', onWinMove);
            window.addEventListener('pointerup', onWinEnd);
            window.addEventListener('pointercancel', onWinCancel);
          } else {
            window.addEventListener('mousemove', onWinMove);
            window.addEventListener('mouseup', onWinEnd);
          }
          this.activeCanvasDragCleanup = () => {
            if (supportsPointer) {
              window.removeEventListener('pointermove', onWinMove);
              window.removeEventListener('pointerup', onWinEnd);
              window.removeEventListener('pointercancel', onWinCancel);
            } else {
              window.removeEventListener('mousemove', onWinMove);
              window.removeEventListener('mouseup', onWinEnd);
            }
          };
        }
      }
      pressed = this.inputController?.cellAt(pev) ?? null;
      // Ctrl on a link opens it instead of adding the cell to the selection.
      if (e.button === 0 && (e.ctrlKey || e.metaKey) && linkAt(pressed)) return;
      this.inputController?.handlePointerDown(pev);
    });
    canvas.addEventListener('click', (e) => {
      const cell = this.inputController?.cellAt(toCanvasPointerEvent(e)) ?? null;
      const link = opensLink(e) && sameCell(cell, pressed) ? linkAt(cell) : null;
      if (cell && link) this.openLink(link, cell);
    });
    canvas.addEventListener('pointermove', (e) => {
      if (e.pointerType === 'touch') return;
      const pev = toCanvasPointerEvent(e);
      this.inputController?.handlePointerMove(pev);
      const cell = this.inputController?.cellAt(pev) ?? null;
      if (!sameCell(cell, this.hoveredCell)) {
        this.hoveredCell = cell;
        this.hoveredLink = linkAt(cell);
        this.syncNote();
      }
      const cursor = this.inputController?.cursorAt(pev) ?? '';
      canvas.style.cursor = cursor || (this.hoveredLink && opensLink(e) ? 'pointer' : '');
    });
    canvas.addEventListener('pointerleave', () => {
      this.hoveredCell = null;
      this.inputController?.handlePointerLeave();
      canvas.style.cursor = '';
      this.syncNote();
    });
    canvas.addEventListener('pointerup', (e) => {
      if (e.pointerType !== 'touch') onPointerEnd(e);
    });
    canvas.addEventListener('pointercancel', (e) => {
      if (e.pointerType !== 'touch') onPointerCancel();
    });
    canvas.addEventListener('lostpointercapture', (e) => {
      if (e.pointerType === 'touch') return;
      if (!primaryDragging) {
        this.inputController?.handlePointerUp();
        return;
      }
      onPointerCancel();
    });

    this.cleanupFns.push(
      bindTouchGestures(canvas, {
        scrollBy: (dx, dy) => this.scrollGridBy(dx, dy),
        zoomPercent: () => this.currentZoomPercent(),
        zoomTo: (percent, at) => {
          const ratio = percent / this.currentZoomPercent();
          if (ratio === 1) return;
          this.setZoomPercent(percent);
          this.scrollGridBy(at.x * (ratio - 1), at.y * (ratio - 1));
        },
        tap: (at, isDouble) => {
          const input = this.inputController;
          if (!input) return;
          const ev = { offsetX: at.x, offsetY: at.y, button: 0, detail: isDouble ? 2 : 1 };
          pressed = input.cellAt(ev);
          // The keyboard of the phone covers half the sheet: it comes for typing, not for selecting.
          if (isDouble) this.setSoftKeyboard(true);
          input.handlePointerDown(ev);
          input.handlePointerUp();
          if (!input.isEditing) this.setSoftKeyboard(false);
        },
        hold: (at) => this.inputController?.handlePointerDown({ offsetX: at.x, offsetY: at.y, button: 2 }),
        grab: (at) => {
          const input = this.inputController;
          const grip = input?.touchGripAt(at.x, at.y, this.openDialogUsesGrid());
          if (!input || !grip) return null;
          const eventAt = (p: TouchPoint): GridPointerEventLike => ({
            offsetX: p.x + grip.dx,
            offsetY: p.y + grip.dy,
            button: 0,
            shiftKey: grip.extends,
          });
          input.handlePointerDown(eventAt(at));
          return {
            move: (p) => input.handlePointerMove(eventAt(p)),
            end: (p) => {
              input.handlePointerUp(eventAt(p));
              if (!input.isEditing) this.setSoftKeyboard(false);
            },
            cancel: () => this.cancelActivePointerInteraction(),
          };
        },
      }),
    );

    stage.addEventListener(
      'wheel',
      (e) => {
        if (!this.renderer) return;
        if (e.ctrlKey || e.metaKey) {
          e.preventDefault();
          if (e.deltaY !== 0) {
            const deltaPct = e.deltaY < 0 ? 10 : -10;
            this.setZoomPercent(Math.round((this.currentZoomPercent() + deltaPct) / 10) * 10);
          }
          return;
        }
        // Firefox reports lines for a mouse wheel, everyone else pixels.
        const unit = e.deltaMode === 1 ? 24 : e.deltaMode === 2 ? this.renderer.viewport.viewportHeight : 1;
        const sideways = e.shiftKey && e.deltaX === 0;
        // At the edge of the sheet the wheel scrolls the page around the grid.
        if (this.scrollGridBy((sideways ? e.deltaY : e.deltaX) * unit, (sideways ? 0 : e.deltaY) * unit)) {
          e.preventDefault();
        }
      },
      { passive: false },
    );

    if (this.rootEl && this.overlayLayerEl) {
      this.cleanupFns.push(bindOverlayMotion(this.rootEl, this.overlayLayerEl));
    }

    // Dismiss open dropdowns / context menus when clicking outside overlayLayerEl (e.g. toolbar, formula bar, footer)
    this.rootEl?.addEventListener('pointerdown', (e: PointerEvent) => {
      if (!this.overlayLayerEl || this.overlayLayerEl.childElementCount === 0) return;
      const target = e.target as Node | null;
      if (!target) return;
      const activeScrim = this.overlayLayerEl.querySelector<HTMLElement>('.rs-modal-scrim');
      if (activeScrim && (activeScrim.dataset['refPicking'] === 'true' || activeScrim.dataset['dock'] === 'right')) {
        if (this.overlayLayerEl.contains(target)) return;
        if (this.canvasEl && (target === this.canvasEl || this.canvasEl.contains(target))) {
          return;
        }
        if (activeScrim.dataset['dock'] === 'right') {
          return;
        }
      }
      if (this.overlayLayerEl.contains(target)) {
        // Click directly on `.rs-modal-scrim` backdrop closes modal cleanly
        if ((target as Element).classList?.contains('rs-modal-scrim')) {
          this.closeFloatingMenus(true);
        }
        return;
      }
      if (this.lastPopupTrigger && this.lastPopupTrigger.contains(target)) {
        return;
      }
      if (this.canvasEl && (target === this.canvasEl || this.canvasEl.contains(target))) {
        return;
      }
      this.closeFloatingMenus(false);
    });

    // After a mouse command or `<select>` change, keyboard focus returns immediately to the grid.
    const returnToGrid = (forceFromSelectOrPointer = false): void => {
      if ((this.overlayLayerEl?.childElementCount ?? 0) > 0) return;
      const active = this.shadowRoot?.activeElement as HTMLElement | null;
      if (active === this.formulaInputEl || active === this.nameBoxEl) return;
      if (active && this.activeTabRename && active === this.activeTabRename.inputEl) return;
      const isCommandControl = Boolean(
        active?.matches?.('button, select, [role="radio"], [role="button"]'),
      );
      const notKeyboardFocusRing = !active?.matches?.(':focus-visible');
      if (!active || (isCommandControl && (forceFromSelectOrPointer || notKeyboardFocusRing))) {
        this.mirrorEl?.focus({ preventScroll: true });
      }
    };
    this.rootEl?.addEventListener('click', (e) => {
      const tag = (e.target as Element | null)?.tagName;
      if (tag !== 'SELECT') {
        const fromPointer = typeof (e as MouseEvent).detail === 'number' && (e as MouseEvent).detail > 0;
        returnToGrid(fromPointer);
      }
    });
    this.rootEl?.addEventListener('change', (e) => {
      const target = e.target as Element | null;
      if (
        target === this.mirrorEl ||
        target === this.formulaInputEl ||
        target === this.nameBoxEl
      ) {
        return;
      }
      returnToGrid(target?.tagName === 'SELECT');
    });

    // Root-level sheet switch shortcut (`Ctrl+PageUp/Down` & `Alt+PageUp/Down`) works from any non-modal focus inside `<r-spreadsheet>`
    this.rootEl?.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.defaultPrevented) return;
      if (!this.readOnly && KEYS_KEPT_FROM_BROWSER.has(commandForKey(e) ?? '')) {
        e.preventDefault();
        return;
      }
      const ctrl = Boolean(e.ctrlKey || e.metaKey);
      const alt = Boolean(e.altKey);
      // A host with its own file commands has its own Ctrl+S.
      if (ctrl && !alt && !e.shiftKey && e.key.toLowerCase() === 's' && !this.readOnly && !this.hostActions) {
        e.preventDefault();
        if (!e.repeat && !this.overlayLayerEl?.querySelector('.rs-modal-scrim')) this.requestSave();
        return;
      }
      if ((ctrl !== alt) && !e.shiftKey && (e.key === 'PageUp' || e.key === 'PageDown')) {
        if (this.overlayLayerEl && this.overlayLayerEl.querySelector('.rs-modal-scrim')) {
          return;
        }
        e.preventDefault();
        const next = neighbourSheet(this.backend, e.key === 'PageDown' ? 1 : -1);
        if (next === null) return;
        this.switchSheetOrPointMode(next);
      }
    });

    const onCopy = (e: ClipboardEvent): void => {
      if (this.handlingFallbackCopy) return;
      const focused = this.shadowRoot?.activeElement;
      if (!e.clipboardData || this.inputController?.isEditing || focused !== this.mirrorEl) return;
      const isCut = e.type === 'cut' && !this.readOnly;
      const payload = this.inputController?.copySelection(isCut, undefined, false);
      if (!payload) return;
      e.preventDefault();
      e.clipboardData.setData('text/html', payload.html);
      e.clipboardData.setData('text/plain', payload.plainText);
    };
    this.rootEl?.addEventListener('copy', onCopy);
    this.rootEl?.addEventListener('cut', onCopy);

    // Native system paste handler (reads Excel HTML + TSV directly from OS clipboard!)
    this.rootEl?.addEventListener('paste', (e: ClipboardEvent) => {
      if (this.inputController?.isEditing || this.shadowRoot?.activeElement !== this.mirrorEl) {
        return;
      }
      const dt = e.clipboardData;
      if (!dt) return;
      const html = dt.getData('text/html');
      const plainText = dt.getData('text/plain');
      if (html || plainText) {
        e.preventDefault();
        this.inputController?.pasteFromKeys({ html, plainText });
      }
    });
  }

  /** Synchronizes the canvas renderer viewport to the element's current CSS box and repaints. */
  resizeViewport(): void {
    if (!this.renderer) return;
    const rect = (this.canvasStageEl ?? this).getBoundingClientRect?.();
    if (!rect || rect.width <= 0 || rect.height <= 0) return;
    const w = Math.max(100, Math.round(rect.width));
    const h = Math.max(100, Math.round(rect.height));
    const dpr = (typeof window !== 'undefined' && window.devicePixelRatio) || 1;
    this.cachedStageWidth = w;
    this.cachedStageHeight = h;
    this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, true);
    this.syncRibbonResponsiveLayout(w);
    this.renderer.renderNow();
  }

  /** As narrow as a phone, or as low as one on its side: the ribbon would leave little of the sheet. */
  private hasPhoneRoom(width: number): boolean {
    const height = this.rootEl?.getBoundingClientRect?.().height ?? 0;
    return width < 640 || (height > 0 && height < 480 && hasCoarsePointer());
  }

  private syncRibbonResponsiveLayout(fallbackWidthPx?: number): void {
    if (!this.toolbarEl) return;
    const rectW = this.toolbarEl.getBoundingClientRect?.().width ?? 0;
    const width = Math.round(rectW > 0 ? rectW : (fallbackWidthPx ?? this.cachedStageWidth));
    if (width > 0) {
      fitRibbonDensity(this.toolbarEl, width);
      this.toolbarEl.dataset['ribbonSnug'] = String(width < 1080);
      const nextNarrow = width < 640 ? 'true' : 'false';
      if (this.toolbarEl.dataset['ribbonNarrow'] !== nextNarrow) {
        this.toolbarEl.dataset['ribbonNarrow'] = nextNarrow;
      }
      if (!this.ribbonCollapseChosen) this.applyRibbonCollapsed(this.hasPhoneRoom(width));
    }
    this.ribbonOverflowHandle?.sync();
    this.tabsOverflowHandle?.sync();
    if (this.currentViewMode === 'page-layout') {
      this.syncPageLayoutView();
    }
  }

  private setupMediaAndResizeObservers(): void {
    if (typeof window === 'undefined') return;

    if (this.canvasStageEl && this.renderer) {
      const initialRect = this.canvasStageEl.getBoundingClientRect();
      if (initialRect.width > 0 && initialRect.height > 0) {
        const w = Math.max(100, Math.round(initialRect.width));
        const h = Math.max(100, Math.round(initialRect.height));
        const dpr = window.devicePixelRatio || 1;
        this.cachedStageWidth = w;
        this.cachedStageHeight = h;
        this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, false);
      }
    }

    if (typeof ResizeObserver !== 'undefined' && this.canvasStageEl) {
      this.resizeObserver = new ResizeObserver((entries) => {
        for (const item of entries) {
          if (this.toolbarEl && item.target === this.toolbarEl) {
            const tw = item.contentRect.width;
            if (tw > 0) {
              if (typeof requestAnimationFrame === 'function') {
                requestAnimationFrame(() => this.syncRibbonResponsiveLayout(tw));
              } else {
                this.syncRibbonResponsiveLayout(tw);
              }
            }
          }
        }
        const entry =
          entries.find((it) => !it.target || it.target === this.canvasStageEl) ?? null;
        if (!entry || !this.renderer) return;
        if (entry.contentRect.width <= 0 || entry.contentRect.height <= 0) {
          this.cachedStageWidth = 0;
          this.cachedStageHeight = 0;
          return;
        }
        const wasHidden = this.cachedStageWidth <= 0 || this.cachedStageHeight <= 0;
        const w = Math.max(100, Math.round(entry.contentRect.width));
        const h = Math.max(100, Math.round(entry.contentRect.height));
        const dpr = window.devicePixelRatio || 1;
        this.cachedStageWidth = w;
        this.cachedStageHeight = h;
        this.syncRibbonResponsiveLayout(w);
        const cur = this.renderer.viewport;
        if (!wasHidden && cur.viewportWidth === w && cur.viewportHeight === h && cur.dpr === dpr) {
          return;
        }
        // Defer DOM/canvas resize out of ResizeObserver delivery step to prevent ResizeObserver loop warnings.
        if (typeof requestAnimationFrame === 'function') {
          if (this.resizeRafId !== null && typeof cancelAnimationFrame === 'function') {
            cancelAnimationFrame(this.resizeRafId);
          }
          this.resizeRafId = requestAnimationFrame(() => {
            this.resizeRafId = null;
            if (!this.renderer) return;
            this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, true);
            this.inputController?.repositionTextareaMirror();
            this.syncRibbonResponsiveLayout(w);
          });
        } else {
          this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, true);
          this.inputController?.repositionTextareaMirror();
        }
      });
      this.resizeObserver.observe(this.canvasStageEl);
      if (this.toolbarEl) {
        this.resizeObserver.observe(this.toolbarEl);
      }
    }
    this.syncRibbonResponsiveLayout();

    const onWindowFocus = (): void => {
      const before = this.backend.getTimezoneOffsetMinutes?.();
      this.backend.syncTimezoneOffset?.(Date.now());
      const after = this.backend.getTimezoneOffsetMinutes?.();
      if (before !== undefined && after !== undefined && before !== after) {
        this.renderer?.invalidate();
      }
    };
    window.addEventListener('focus', onWindowFocus);
    this.cleanupFns.push(() => window.removeEventListener('focus', onWindowFocus));

    const onWindowBlur = (): void => {
      this.inputController?.handlePointerUp();
    };
    window.addEventListener('blur', onWindowBlur);
    this.cleanupFns.push(() => window.removeEventListener('blur', onWindowBlur));

    const onWindowResize = (): void => {
      this.syncRibbonResponsiveLayout();
    };
    window.addEventListener('resize', onWindowResize);
    this.cleanupFns.push(() => window.removeEventListener('resize', onWindowResize));

    if (typeof window.matchMedia === 'function') {
      this.darkMediaQuery = window.matchMedia('(prefers-color-scheme: dark)');
      const onDarkChange = (ev: MediaQueryListEvent): void => {
        this.controller.setSystemPrefersDark(ev.matches);
        this.applyThemeLive();
      };
      this.darkMediaQuery.addEventListener('change', onDarkChange);
      this.cleanupFns.push(() => this.darkMediaQuery?.removeEventListener('change', onDarkChange));

      this.reducedMotionQuery = window.matchMedia('(prefers-reduced-motion: reduce)');
      const onMotionChange = (ev: MediaQueryListEvent): void => {
        this.renderer?.setReducedMotion(ev.matches);
      };
      this.reducedMotionQuery.addEventListener('change', onMotionChange);
      this.cleanupFns.push(() =>
        this.reducedMotionQuery?.removeEventListener('change', onMotionChange),
      );

      // Multi-monitor DPI change listener (ResizeObserver does not fire when moving between displays without resize)
      let dprMediaQuery: MediaQueryList | null = null;
      let onDprChange: (() => void) | null = null;
      let dprDisposed = false;
      const watchDpr = (): void => {
        if (dprDisposed) return;
        if (dprMediaQuery && onDprChange) {
          dprMediaQuery.removeEventListener('change', onDprChange);
        }
        const curDpr = window.devicePixelRatio || 1;
        dprMediaQuery = window.matchMedia(`(resolution: ${curDpr}dppx)`);
        onDprChange = (): void => {
          if (dprDisposed) return;
          const nextDpr = window.devicePixelRatio || 1;
          if (this.renderer && this.renderer.viewport.dpr !== nextDpr) {
            this.renderer.setViewport({ dpr: nextDpr }, true);
            this.inputController?.repositionTextareaMirror();
          }
          watchDpr();
        };
        dprMediaQuery.addEventListener('change', onDprChange, { once: true });
      };
      watchDpr();
      this.cleanupFns.push(() => {
        dprDisposed = true;
        if (dprMediaQuery && onDprChange) {
          dprMediaQuery.removeEventListener('change', onDprChange);
        }
        dprMediaQuery = null;
        onDprChange = null;
      });
    }
  }

  private applyAttributesFromHost(): void {
    const themeAttr = this.getAttribute('theme');
    if (themeAttr === 'dark' || themeAttr === 'auto' || themeAttr === 'light') {
      this.controller.setThemePreference(themeAttr);
    }
    const modeAttr = this.getAttribute('mode');
    if (modeAttr === 'table' || modeAttr === 'sheet' || modeAttr === 'viewer') {
      this.controller.setMode(modeAttr === 'table' ? 'table' : 'sheet');
    }
    const locAttr = this.getAttribute('locale');
    const resolvedLoc = locAttr && locAttr.trim().length > 0
      ? resolveInitialLocale(locAttr)
      : detectBrowserLocale();
    this.controller.setLocale(resolvedLoc);
    this.ensureLocalePackLoaded(resolvedLoc);
    if (this.rootEl) {
      this.rootEl.dataset['compact'] = this.hasAttribute('compact-toolbar') ? 'true' : 'false';
      this.rootEl.dataset['viewer'] = this.isViewerMode ? 'true' : 'false';
      this.rootEl.dataset['hideAppActions'] = this.hideAppActions ? 'true' : 'false';
      this.rootEl.dataset['flat'] = this.flat ? 'true' : 'false';
    }
    this.syncViewerMode();
    if (
      this.toolbarEl &&
      (this.hideAppActions !== this.lastRenderedHideAppActions ||
        this.hostActions !== this.lastRenderedHostActions ||
        this.isShareLan !== this.lastRenderedIsShareLan ||
        this.hasAttribute('compact-toolbar') !== this.lastRenderedCompactToolbar ||
        this.controller.locale !== this.lastRenderedToolbarLocale)
    ) {
      this.rebuildToolbarDom();
    }
    this.syncLocaleLabels();
    this.applyThemeLive();
  }

  /** Updates Shadow DOM theme, active cell editor, open popups, and Canvas synchronously without destroying focus. */
  private labelFormulaBar(): void {
    if (!this.formulaInputEl) return;
    const label = this.controller.messages.formulaPlaceholder;
    this.formulaInputEl.placeholder = label;
    this.formulaInputEl.setAttribute('aria-label', label);
  }

  private syncLocaleLabels(): void {
    const msg = this.controller.messages;
    this.lastRibbonStateKey = '';
    this.labelFormulaBar();
    this.nameBoxEl?.setAttribute('aria-label', msg.nameBoxLabel);
    this.mirrorEl?.setAttribute('aria-label', msg.cellEditorLabel);
    if (this.tabsPrevBtnEl) {
      this.tabsPrevBtnEl.title = msg.tabsScrollLeft;
      this.tabsPrevBtnEl.setAttribute('aria-label', msg.tabsScrollLeft);
    }
    if (this.tabsNextBtnEl) {
      this.tabsNextBtnEl.title = msg.tabsScrollRight;
      this.tabsNextBtnEl.setAttribute('aria-label', msg.tabsScrollRight);
    }
    this.syncViewModeButtonsDom();
    if (this.currentViewMode === 'page-layout') {
      this.syncPageLayoutView();
    }
    if (this.errorBannerCloseBtn) {
      this.errorBannerCloseBtn.title = msg.close;
      this.errorBannerCloseBtn.setAttribute('aria-label', msg.close);
    }
    this.syncRejectedBannerActions();
    if (
      this.errorBannerRecord &&
      this.errorBannerEl &&
      !this.errorBannerEl.hidden &&
      this.errorBannerTextEl
    ) {
      this.errorBannerTextEl.textContent = this.formatUiErrorMessage(
        this.errorBannerRecord.err,
        msg[this.errorBannerRecord.fallbackKey],
      );
    }
    this.inputController?.refreshLocale();
    this.cellPrompt?.update();
  }

  private applyThemeLive(): void {
    if (this.rootEl) {
      this.rootEl.dataset['rsTheme'] = this.controller.effectiveThemeMode;
    }
    this.renderer?.setTheme(this.controller.themeTokens);
    this.inputController?.repositionTextareaMirror();
    this.updateThemeToggleButtonDom();
  }

  private updateThemeToggleButtonDom(): void {
    const btn = this.toolbarCmdButtons.get('toggle-theme');
    if (!btn) return;
    const isDark = this.controller.effectiveThemeMode === 'dark';
    const changed = btn.getAttribute('aria-pressed') !== String(isDark);
    btn.innerHTML = renderIconSvg(isDark ? 'sun' : 'moon', { size: 16, strokeWidth: 1.5 });
    btn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
    if (changed) turnIcon(btn);
  }

  /* --------------------------------------------------------------------------
   * 4-Tier Grouped Ribbon & Compact 40px Single-Row Toolbar Construction
   * -------------------------------------------------------------------------- */

  private dispatchHostAction(action: string): boolean {
    if (typeof CustomEvent === 'undefined') return false;
    const ev = new CustomEvent('rs-host-action', {
      detail: { action },
      bubbles: true,
      composed: true,
      cancelable: true,
    });
    const notCanceled = this.dispatchEvent(ev);
    return !notCanceled || Boolean(ev.defaultPrevented);
  }

  private handleHostOrFallbackAction(action: HostActionId, triggerBtn: HTMLButtonElement): void {
    this.lastPopupTrigger = triggerBtn;
    if (action === 'print') {
      if (!this.dispatchHostAction('print')) {
        this.requestPrintFromUi(triggerBtn);
      }
      return;
    }
    if (this.dispatchHostAction(action)) {
      return;
    }
    if (action === 'open-file') {
      if (!this.readOnly) this.fileInputEl?.click();
    } else if (action === 'save-file') {
      void this.exportWorkbookBytes('xlsx');
    } else if (action === 'save-as') {
      this.showExportMenu(triggerBtn);
    } else if (action === 'share-lan') {
      if (!this.readOnly) this.showLanShareDialog(triggerBtn);
    }
  }

  private showLocalePickerMenu(anchorEl: HTMLElement): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    const wasOpen = anchorEl.getAttribute('aria-expanded') === 'true';
    this.closeFloatingMenus();
    if (wasOpen) return;

    const activeCode = normalizeSupportedLocale(this.controller.locale);
    anchorEl.setAttribute('aria-expanded', 'true');

    const { menu, searchInput } = createLocalePickerPopover({
      activeCode,
      messages: this.controller.messages,
      getActiveElement: () => this.shadowRoot?.activeElement ?? null,
      onSelect: (code: SupportedLocaleCode) => {
        anchorEl.setAttribute('aria-expanded', 'false');
        this.closeFloatingMenus();
        if (
          normalizeSupportedLocale(this.controller.locale) !== code ||
          this.getAttribute('locale') !== code
        ) {
          this.setAttribute('locale', code);
        }
        this.dispatchEvent(
          new CustomEvent('rs-locale-change', {
            bubbles: true,
            composed: true,
            detail: { locale: code },
          }),
        );
        this.toolbarEl?.querySelector<HTMLElement>('[data-cmd="change-locale"]')?.focus({ preventScroll: true });
      },
      onClose: () => {
        anchorEl.setAttribute('aria-expanded', 'false');
        this.closeFloatingMenus();
        anchorEl.focus({ preventScroll: true });
      },
    });

    this.overlayLayerEl.appendChild(menu);
    this.lastPopupTrigger = anchorEl;

    const root = this.rootEl.getBoundingClientRect();
    const anchor = anchorEl.getBoundingClientRect();
    const menuW = menu.offsetWidth || 248;
    const left = Math.max(8, Math.min(this.rootEl.clientWidth - menuW - 8, anchor.right - root.left - menuW));
    const top = Math.max(8, anchor.bottom - root.top + 4);
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;
    menu.style.setProperty('--rs-origin', `${Math.round(anchor.right - root.left - left)}px 0px`);
    searchInput.focus({ preventScroll: true });
  }

  private showRibbonFileMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    if (this.hostActions) {
      const { active, peers } = this.hostLanState;
      const hostEntries: MenuEntry[] = [
        {
          icon: 'file-spreadsheet',
          label: msg.newWorkbook,
          shortcut: 'Ctrl+N',
          run: () => this.handleHostOrFallbackAction('new-workbook', anchorBtn),
        },
        {
          icon: 'layout-template',
          label: msg.templateGallery,
          run: () => this.handleHostOrFallbackAction('open-templates', anchorBtn),
        },
        {
          icon: 'folder-open',
          label: msg.openFile,
          shortcut: 'Ctrl+O',
          run: () => this.handleHostOrFallbackAction('open-file', anchorBtn),
        },
        'separator',
        {
          icon: 'save',
          label: stripTrailingShortcut(msg.saveFile),
          shortcut: 'Ctrl+S',
          run: () => this.handleHostOrFallbackAction('save-file', anchorBtn),
        },
        {
          icon: 'download',
          label: stripTrailingShortcut(msg.saveAsFile),
          shortcut: 'Ctrl+Shift+S',
          run: () => this.handleHostOrFallbackAction('save-as', anchorBtn),
        },
        'separator',
        {
          icon: 'print',
          label: stripTrailingShortcut(msg.printPdf),
          shortcut: 'Ctrl+P',
          run: () => this.handleHostOrFallbackAction('print', anchorBtn),
        },
      ];
      if (this.isShareLan) {
        hostEntries.push({
          icon: 'share-lan',
          label: !active
            ? msg.shareLan
            : peers
              ? msg.lanSharingPeers.replace('{0}', String(peers))
              : msg.lanSharingActive,
          run: () => this.handleHostOrFallbackAction('share-lan', anchorBtn),
        });
      }
      if (this.customHostFileMenuItems.length > 0) {
        hostEntries.push('separator');
        for (const extra of this.customHostFileMenuItems) {
          hostEntries.push({
            icon: extra.icon,
            label: extra.label,
            shortcut: extra.shortcut,
            run: () => {
              this.dispatchHostAction(extra.action);
            },
          });
        }
      }
      this.openMenu(hostEntries, anchorBtn);
      return;
    }

    const entries: MenuEntry[] = [
      {
        icon: 'folder-open',
        label: msg.importFile,
        disabled: this.readOnly,
        run: () => this.fileInputEl?.click(),
      },
      'separator',
      {
        icon: 'save',
        label: msg.exportXlsx,
        run: () => void this.exportWorkbookBytes('xlsx'),
      },
      {
        icon: 'download',
        label: msg.exportCsv,
        run: () => void this.exportWorkbookBytes('csv'),
      },
      'separator',
      {
        icon: 'print',
        label: stripTrailingShortcut(msg.printPdf),
        shortcut: 'Ctrl+P',
        run: () => {
          this.requestPrintFromUi(anchorBtn);
        },
      },
    ];
    if (this.isShareLan) {
      entries.push({
        icon: 'share-lan',
        label: msg.shareLan,
        disabled: this.readOnly,
        run: () => this.showLanShareDialog(anchorBtn),
      });
    }
    this.openMenu(entries, anchorBtn);
  }

  private runFeatureCommand(featureId: string): void {
    const feature = featureById(featureId);
    if (!feature) throw new Error(`Unknown feature: ${featureId}`);
    const host = this.featureHost();
    if (!this.canRunFeature(feature, host)) return;
    feature.run(host);
    this.syncToolbarActiveStates();
  }

  private stepSelectionFontSize(deltaSteps: 1 | -1): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const cur =
      this.backend.getCellSnapshot(this.backend.getActiveSheetIndex(), ac.row, ac.col).style
        .fontSizePt ?? 11;
    const nextPt = stepExcelFontSizePt(cur, deltaSteps, FONT_SIZE_STEPS);
    this.applyStyleToSelection({ fontSizePt: nextPt });
  }

  private stepSelectionIndent(delta: 1 | -1): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const cur = this.backend.getCellSnapshot(this.backend.getActiveSheetIndex(), ac.row, ac.col).style.indent ?? 0;
    this.applyStyleToSelection({ indent: Math.max(0, Math.min(15, cur + delta)) });
  }

  private stepSelectionDecimals(delta: 1 | -1): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const snap = this.backend.getCellSnapshot(
      this.backend.getActiveSheetIndex(),
      ac.row,
      ac.col,
    );
    const nextCode = stepExcelNumberFormatDecimals({
      style: snap.style,
      rawValue: snap.rawValue,
      displayText: snap.displayText,
      localeId: this.controller.locale,
      delta,
    });
    if (!nextCode) return;
    this.applyStyleToSelection({ checkbox: false, numberFormatCode: nextCode });
  }

  private beginFormulaFunction(funcName: string): void {
    if (this.readOnly || !this.formulaInputEl) return;
    const draft = `=${funcName}(`;
    this.formulaInputEl.value = draft;
    this.formulaInputEl.focus({ preventScroll: true });
    this.formulaInputEl.setSelectionRange(draft.length, draft.length);
    this.inputController?.setDraftFromFormulaBar(draft, draft.length);
    this.refreshAutocomplete(draft, draft.length);
    this.refreshFormulaAssist(draft, draft.length, true);
  }

  private showRibbonClearMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const resetPatch: CellStylePatch = {
      fontFamily: null,
      fontSizePt: 11,
      bold: false,
      italic: false,
      underline: false,
      strike: false,
      wrap: false,
      checkbox: false,
      fgColor: null,
      bgColor: null,
      hAlign: 'general',
      vAlign: 'middle',
      indent: 0,
      numberFormat: 'general',
      borders: { top: null, right: null, bottom: null, left: null },
    };
    this.openMenu(
      [
        {
          icon: 'eraser',
          label: msg.clearAll,
          run: () => {
            const ranges = this.inputController?.editableRanges ?? [];
            this.edit((b) =>
              b.batch(() => {
                for (const r of ranges) {
                  b.clearRangeContents(sheetIdx, r, Date.now());
                  b.setRangeStyle(sheetIdx, r, resetPatch, Date.now());
                }
              }),
            );
            this.syncToolbarActiveStates();
          },
        },
        {
          icon: 'sparkles',
          label: msg.clearFormats,
          run: () => this.applyStyleToSelection(resetPatch),
        },
        {
          icon: 'delete',
          label: msg.clearContents,
          shortcut: 'Del',
          run: () => {
            const ranges = this.inputController?.editableRanges ?? [];
            this.edit((b) =>
              b.batch(() => ranges.forEach((r) => b.clearRangeContents(sheetIdx, r, Date.now()))),
            );
          },
        },
      ],
      anchorBtn,
    );
  }

  private setZoomPercent(pct: number): void {
    const clamped = Math.max(25, Math.min(400, pct));
    this.renderer?.setViewport({ zoom: clamped / 100 }, true);
    this.inputController?.repositionTextareaMirror();
    syncZoomSelectValue(this.statusZoomSelectEl, clamped);
    this.syncToolbarActiveStates();
  }

  private updateToolbarSwatchBar(cmdId: 'fill-color' | 'text-color', color: string): void {
    const btn = this.toolbarCmdButtons.get(cmdId);
    const bar = btn?.querySelector<HTMLElement>('.rs-swatch-bar');
    if (bar) {
      bar.style.background = color;
    }
  }

  private showCondFormatMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    this.openMenu(
      [
        {
          icon: 'plus',
          label: msg.condFormatNewRule,
          run: () => this.runFeatureCommand('conditional-format'),
        },
        {
          icon: 'sparkles',
          label: msg.condFormatManageRules,
          run: () => this.runFeatureCommand('conditional-format-rules'),
        },
        'separator',
        {
          icon: 'eraser',
          label: msg.condFormatClearRules,
          run: () => this.runFeatureCommand('conditional-format-clear'),
        },
      ],
      anchorBtn,
    );
  }

  private showDeleteCellsMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    const ac = this.inputController?.currentActiveCell ?? { row: 0, col: 0 };
    const r = this.inputController?.allSelectedRanges.at(-1) ?? {
      startRow: ac.row,
      endRow: ac.row,
      startCol: ac.col,
      endCol: ac.col,
    };
    const { rows, cols } = this.axisCommands;
    this.openMenu(
      [
        {
          icon: 'delete',
          label: msg.deleteRow,
          danger: true,
          disabled: !rows,
          run: () =>
            this.deleteShownRows(r),
        },
        {
          icon: 'delete',
          label: msg.deleteCol,
          danger: true,
          disabled: !cols,
          run: () =>
            this.edit((b) =>
              b.deleteCols(b.getActiveSheetIndex(), r.startCol, r.endCol - r.startCol + 1, Date.now()),
            ),
        },
      ],
      anchorBtn,
    );
  }

  private rebuildToolbarDom(): void {
    if (!this.toolbarEl) return;
    this.lastRibbonStateKey = '';
    const msg = this.controller.messages;
    const compact = this.hasAttribute('compact-toolbar');
    if (this.rootEl) {
      this.rootEl.dataset['ribbonCollapsed'] = !compact && this.ribbonCollapsedState ? 'true' : 'false';
    }
    this.lastRenderedHideAppActions = this.hideAppActions;
    this.lastRenderedHostActions = this.hostActions;
    this.lastRenderedIsShareLan = this.isShareLan;
    this.lastRenderedCompactToolbar = compact;
    this.lastRenderedToolbarLocale = this.controller.locale;

    const pluginSpecs: PluginToolbarButtonSpec[] = this.plugins.getToolbarItems().map((item) => {
      const slotCtx = this.buildUiSlotContext();
      return {
        id: item.id,
        label: item.label,
        tooltip: item.tooltip,
        icon: item.icon,
        disabled: Boolean(item.isDisabled?.(slotCtx)),
        active: Boolean(item.isActive?.(slotCtx)),
        onExecute: () => {
          void Promise.resolve(
            this.plugins.executeToolbarItem(item.id, this.buildUiSlotContext()),
          ).catch((err) => {
            this.reportUiError('plugin', err, 'pluginActionError');
          });
        },
      };
    });

    const selectedRange = (): { readonly startRow: number; readonly endRow: number; readonly startCol: number; readonly endCol: number } => {
      const ac = this.inputController?.currentActiveCell ?? { row: 0, col: 0 };
      return this.inputController?.allSelectedRanges.at(-1) ?? {
        startRow: ac.row,
        endRow: ac.row,
        startCol: ac.col,
        endCol: ac.col,
      };
    };

    this.ribbonOverflowHandle?.dispose();
    this.ribbonOverflowHandle = renderSpreadsheetRibbon({
      toolbarEl: this.toolbarEl,
      backend: this.backend,
      locale: this.controller.locale,
      messages: msg,
      readOnly: this.readOnly,
      compact,
      ribbonCollapsed: this.ribbonCollapsedState,
      hideAppActions: this.hideAppActions,
      hostActions: this.hostActions,
      isShareLan: this.isShareLan,
      activeTab: this.ribbonActiveTab,
      themeMode: this.controller.effectiveThemeMode,
      fillSwatchColor: this.fillSwatchColor,
      textSwatchColor: this.textSwatchColor,
      printSetup: this.controller.printSetup,
      showPageBreaks: this.isActiveSheetShowingPageBreaks(),
      zoomPercent: Math.round((this.renderer?.viewport.zoom ?? 1) * 100),
      viewMode: this.currentViewMode,
      toolbarCmdButtons: this.toolbarCmdButtons,
      toolbarCmdSelects: this.toolbarCmdSelects,
      editControls: this.editControls,
      pluginItems: pluginSpecs,
      ribbonBar: this.ribbonBarItems,
      onOpenHostMenu: (btn, items) => this.openMenu(items, btn),
      onSelectRibbonTab: (tab) => {
        const wasCollapsed = this.ribbonCollapsedState;
        this.ribbonActiveTab = tab;
        this.ribbonCollapseChosen = true;
        this.ribbonCollapsedState = false;
        if (this.rootEl) {
          this.rootEl.dataset['ribbonCollapsed'] = 'false';
        }
        this.rebuildToolbarDom();
        if (wasCollapsed) {
          this.resizeViewport();
        }
      },
      onToggleRibbonCollapsed: (nextCollapsed) => {
        this.ribbonCollapsed = nextCollapsed;
      },
      onToggleCompact: (nextCompact) => {
        if (nextCompact) this.setAttribute('compact-toolbar', '');
        else this.removeAttribute('compact-toolbar');
        this.resizeViewport();
      },
      onHostOrFallbackAction: (action, btn) => this.handleHostOrFallbackAction(action, btn),
      onOpenFileMenu: (btn) => this.showRibbonFileMenu(btn),
      onUndo: () => void this.stepHistory(false),
      onRedo: () => void this.stepHistory(true),
      onCopy: (isCut) => {
        this.inputController?.copySelection(isCut);
      },
      onPaste: () => void this.pasteFromMenu(),
      onFormatPainter: (doubleClick) => {
        const input = this.inputController;
        if (input?.isPaintingFormat && !doubleClick) input.stopFormatPainter();
        else input?.startFormatPainter(doubleClick);
      },
      onApplyStyle: (patch) => this.applyStyleToSelection(patch),
      onStepFontSize: (delta) => this.stepSelectionFontSize(delta),
      onStepIndent: (delta) => this.stepSelectionIndent(delta),
      onStepDecimals: (delta) => this.stepSelectionDecimals(delta),
      onToggleStyleBool: (flag) => this.toggleStyleBool(flag),
      onToggleMerge: () => this.toggleMergeSelection(),
      onOpenBordersMenu: (btn) => this.showBordersMenu(btn),
      onApplyFillSwatchColor: () => this.applyStyleToSelection({ bgColor: this.fillSwatchColor }),
      onOpenFillColorMenu: (anchorEl) =>
        this.showColorSwatchPopover(anchorEl, 'fill', this.fillSwatchColor, (c) => {
          if (c) {
            this.fillSwatchColor = c;
            this.updateToolbarSwatchBar('fill-color', c);
          }
          this.applyStyleToSelection({ bgColor: c });
        }),
      onApplyTextSwatchColor: () => this.applyStyleToSelection({ fgColor: this.textSwatchColor }),
      onOpenTextColorMenu: (anchorEl) =>
        this.showColorSwatchPopover(anchorEl, 'text', this.textSwatchColor, (c) => {
          if (c) {
            this.textSwatchColor = c;
            this.updateToolbarSwatchBar('text-color', c);
          }
          this.applyStyleToSelection({ fgColor: c });
        }),
      onOpenCondFormatMenu: (btn) => this.showCondFormatMenu(btn),
      onOpenDeleteCellsMenu: (btn) => this.showDeleteCellsMenu(btn),
      onToggleAutoFilter: () => this.toggleAutoFilter(),
      onQuickSort: (desc) => quickSort(this.featureHost(), desc),
      onQuickSum: () => this.insertQuickSum(),
      onBeginFormulaFunction: (fnName) => this.beginFormulaFunction(fnName),
      onOpenClearMenu: (btn) => this.showRibbonClearMenu(btn),
      onOpenFreezeMenu: (btn) => this.showFreezeMenu(btn),
      onOpenFeatureMenu: (btn, menu) => this.showFeatureMenu(btn, menu),
      onRunFeature: (id) => this.runFeatureCommand(id),
      onInsertRows: () => {
        const r = selectedRange();
        this.edit((b) => b.insertRows(b.getActiveSheetIndex(), r.startRow, r.endRow - r.startRow + 1, Date.now()));
      },
      onInsertCols: () => {
        const r = selectedRange();
        this.edit((b) => b.insertCols(b.getActiveSheetIndex(), r.startCol, r.endCol - r.startCol + 1, Date.now()));
      },
      onDeleteRows: () => {
        const r = selectedRange();
        this.deleteShownRows(r);
      },
      onDeleteCols: () => {
        const r = selectedRange();
        this.edit((b) => b.deleteCols(b.getActiveSheetIndex(), r.startCol, r.endCol - r.startCol + 1, Date.now()));
      },
      onAddSheet: () => {
        this.edit((b) => b.addSheet());
        this.syncDomChrome();
        this.renderer?.renderNow();
      },
      onUpdatePrintSetup: (patch) => {
        this.edit(() => {
          this.controller.updatePrintSetup(patch);
        });
        this.syncToolbarActiveStates();
      },
      onOpenPrintAreaMenu: (btn) => this.showPrintAreaMenu(btn),
      onOpenPageBreaksMenu: (btn) => this.openMenu(this.pageBreaksMenuItems(), btn),
      onRepeatSelectedRows: () => {
        const { startRow, endRow } = selectedRange();
        this.lastRibbonStateKey = '';
        this.applyPrintSetup({ titleRows: [startRow, endRow] });
      },
      onSetZoomPercent: (pct) => this.setZoomPercent(pct),
      onSetViewMode: (mode) => this.setViewMode(mode),
      onTogglePrintGridlines: () => {
        this.edit(() => {
          this.controller.updatePrintSetup({
            showGridlines: !this.controller.printSetup.showGridlines,
          });
        });
        this.syncToolbarActiveStates();
      },
      onOpenFind: (replaceMode) => this.showFindReplaceBar(replaceMode),
      onOpenLocaleMenu: (anchorEl) => this.showLocalePickerMenu(anchorEl),
      onToggleTheme: () => {
        const next = this.controller.effectiveThemeMode === 'dark' ? 'light' : 'dark';
        this.setTheme(next);
      },
    });

    this.syncToolbarActiveStates();
    this.syncRibbonResponsiveLayout();
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => this.syncRibbonResponsiveLayout());
    }
  }

  private syncToolbarActiveStates(): void {
    if (!this.toolbarEl) return;
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    this.syncFeatureButtons();
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const viewFlags = this.backend.getSheetViewFlags?.(sheetIdx);
    const isMerged = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col) !== null;
    const hasFilter = this.backend.getAutoFilterRange(sheetIdx) !== null;
    const ps = this.controller.printSetup;
    const showBreaks = this.isActiveSheetShowingPageBreaks();
    const zoomPct = Math.round((this.renderer?.viewport.zoom ?? 1) * 100);
    const isPainting = this.inputController?.isPaintingFormat ?? false;
    const isPainterLocked = this.inputController?.isFormatPainterLocked ?? false;
    const paKey = ps.printArea
      ? `${ps.printArea.startRow},${ps.printArea.startCol}:${ps.printArea.endRow},${ps.printArea.endCol}`
      : '';
    const st = snap.style;
    const stateKey =
      `${sheetIdx}|${this.inputController?.currentScope ?? ''}|${st.fontFamily ?? ''}|${st.fontSizePt ?? 11}|` +
      `${st.bold ? 1 : 0}${st.italic ? 1 : 0}${st.underline ? 1 : 0}${st.strike ? 1 : 0}${st.wrap ? 1 : 0}${st.checkbox ? 1 : 0}|` +
      `${st.hAlign ?? ''}|${st.vAlign ?? ''}|${st.numberFormat ?? ''}|${st.numberFormatCode ?? ''}|` +
      `${isMerged ? 1 : 0}|${hasFilter ? 1 : 0}|${isPainting ? 1 : 0}${isPainterLocked ? 1 : 0}|` +
      `${(viewFlags?.showGridlines ?? true) ? 1 : 0}${(viewFlags?.showFormulas ?? false) ? 1 : 0}|` +
      `${this.focusCrosshairEnabled ? 1 : 0}|${showBreaks ? 1 : 0}|${this.currentViewMode}|` +
      `${ps.paperSize}|${ps.orientation}|${ps.fitMode}|${repeatedRowsChoice(ps).value}|${ps.showGridlines ? 1 : 0}|${paKey}|${zoomPct}`;

    if (stateKey === this.lastRibbonStateKey) {
      this.syncPageBreakOverlay();
      return;
    }
    this.lastRibbonStateKey = stateKey;
    this.syncAxisButtons();

    const setPressed = (cmd: string, active: boolean): void => {
      const btn = this.toolbarCmdButtons.get(cmd);
      if (!btn) return;
      const next = active ? 'true' : 'false';
      if (btn.getAttribute('aria-pressed') !== next) {
        btn.setAttribute('aria-pressed', next);
      }
    };

    const vAlign = st.vAlign ?? 'middle';
    setPressed('bold', Boolean(st.bold));
    setPressed('italic', Boolean(st.italic));
    setPressed('underline', Boolean(st.underline));
    setPressed('strike', Boolean(st.strike));
    setPressed('wrap', Boolean(st.wrap));
    setPressed('checkbox', Boolean(st.checkbox));
    setPressed('valign-top', vAlign === 'top');
    setPressed('valign-middle', vAlign === 'middle');
    setPressed('valign-bottom', vAlign === 'bottom');
    setPressed('align-left', st.hAlign === 'left');
    setPressed('align-center', st.hAlign === 'center');
    setPressed('align-right', st.hAlign === 'right');
    setPressed('merge', isMerged);
    setPressed('format-painter', isPainting);
    const painterBtn = this.toolbarCmdButtons.get('format-painter');
    if (painterBtn) {
      painterBtn.dataset['locked'] = isPainterLocked ? 'true' : 'false';
    }
    setPressed('filter', hasFilter);
    setPressed('toggle-gridlines', viewFlags?.showGridlines ?? true);
    setPressed('print-gridlines', ps.showGridlines);
    setPressed('print-area', Boolean(ps.printArea));
    setPressed('toggle-page-breaks', showBreaks);
    setPressed('toggle-show-formulas', viewFlags?.showFormulas ?? false);
    setPressed('toggle-focus-crosshair', this.focusCrosshairEnabled);
    for (const mode of ['normal', 'page-break', 'page-layout']) setPressed(`view-${mode}`, mode === this.currentViewMode);

    const paBtn = this.toolbarCmdButtons.get('print-area');
    if (paBtn) {
      const paA1 = formatPrintAreaA1(ps.printArea);
      const paTip = paA1
        ? `${this.controller.messages.tilePrintArea}: ${paA1}`
        : this.controller.messages.tilePrintArea;
      paBtn.title = paTip;
      paBtn.setAttribute('aria-label', paTip);
    }

    const show = (cmd: string, value: string, label = value): void => {
      const select = this.toolbarCmdSelects.get(cmd);
      if (!select || select.value === value) return;
      let found = false;
      for (let i = 0; i < select.options.length; i++) {
        if (select.options[i]!.value === value) {
          found = true;
          break;
        }
      }
      if (!found) {
        const option = document.createElement('option');
        option.value = value;
        option.textContent = label;
        select.appendChild(option);
      }
      select.value = value;
    };
    const cleanFont =
      (snap.style.fontFamily ?? '').replace(/^['"]+|['"]+$/g, '').trim() || 'Inter';
    show('font-family', cleanFont);
    const fontSelEl = this.toolbarCmdSelects.get('font-family');
    if (fontSelEl) {
      fontSelEl.title = `${this.controller.messages.fontFamily}: ${cleanFont}`;
    }
    show('font-size', String(snap.style.fontSizePt ?? 11));
    show('number-format', snap.style.checkbox ? 'checkbox' : (snap.style.numberFormat ?? 'general'));
    show('ribbon-paper-size', ps.paperSize);
    show('ribbon-orientation', ps.orientation);
    show('ribbon-fit-mode', ps.fitMode, this.controller.messages.fitCustom);
    const repSel = this.toolbarCmdSelects.get('ribbon-repeat-rows');
    if (repSel) {
      const repeated = repeatedRowsChoice(ps);
      let opt = repSel.querySelector<HTMLOptionElement>('option[data-custom-repeat="true"]');
      if (!['0', '1', '2'].includes(repeated.value)) {
        if (!opt) {
          opt = document.createElement('option');
          opt.setAttribute('data-custom-repeat', 'true');
          repSel.appendChild(opt);
        }
        opt.value = repeated.value;
        opt.textContent = `${this.controller.messages.repeatRows}: ${repeated.label}`;
      } else if (opt) {
        opt.remove();
      }
      repSel.value = repeated.value;
    }
    syncZoomSelectValue(
      this.toolbarCmdSelects.get('ribbon-zoom'),
      Math.round((this.renderer?.viewport.zoom ?? 1) * 100),
    );
    this.syncPageBreakOverlay();
  }

  /* --------------------------------------------------------------------------
   * Sheet Tab Bar & Status Bar Footer
   * -------------------------------------------------------------------------- */

  private syncDomChrome(): void {
    this.renderSheetTabs();
    this.updateStatusBar();
    this.syncToolbarActiveStates();
    this.refreshFormulaBar();
    this.syncFilterViewBar();
    if (this.currentViewMode === 'page-layout') this.syncPageLayoutView();
  }

  private syncFilterViewBar(): void {
    if (!this.filterViewBarEl || !this.filterViewInfoEl || !this.filterViewExitBtnEl) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const views = this.backend.listFilterViews?.(sheetIdx) ?? [];
    const active = views.find((v) => v.active) ?? null;
    if (!active) {
      this.filterViewBarEl.hidden = true;
      return;
    }
    const msg = this.controller.messages;
    const title = msg.filterViewBanner.replace('{0}', active.name);
    const meta = msg.filterViewHidden.replace('{0}', String(active.hiddenCount));
    setChildren(this.filterViewInfoEl);
    const iconSpan = document.createElement('span');
    iconSpan.innerHTML = renderIconSvg('filter', { size: 14 });
    const textSpan = document.createElement('span');
    textSpan.textContent = title;
    const metaSpan = document.createElement('span');
    metaSpan.className = 'rs-filter-view-meta rs-tabular-nums';
    metaSpan.textContent = `(${meta})`;
    this.filterViewInfoEl.append(iconSpan, textSpan, metaSpan);
    this.filterViewExitBtnEl.textContent = msg.exitFilterView;
    this.filterViewBarEl.hidden = false;
  }

  private revealActiveSheetTabInStrip(): void {
    const scrollEl = this.tabsScrollEl;
    if (!scrollEl) return;
    const vw = scrollEl.clientWidth || 0;
    if (vw <= 0 || scrollEl.scrollWidth <= vw + 2) {
      this.tabsOverflowHandle?.sync();
      return;
    }
    const activeTab = this.renderedTabButtons.find(
      (b) => b.getAttribute('aria-selected') === 'true',
    );
    if (!activeTab) return;
    const vpRect = scrollEl.getBoundingClientRect?.();
    const tabRect = activeTab.getBoundingClientRect?.();
    if (!vpRect || !tabRect || vpRect.width <= 0) return;
    const sl = scrollEl.scrollLeft || 0;
    const left = tabRect.left - vpRect.left + sl;
    const right = left + tabRect.width;
    if (right > sl + vw) {
      scrollEl.scrollLeft = Math.max(0, Math.ceil(right - vw + 6));
    } else if (left < sl) {
      scrollEl.scrollLeft = Math.max(0, Math.floor(left - 6));
    }
    this.tabsOverflowHandle?.sync();
  }

  private renderSheetTabs(): void {
    if (!this.tabsStripEl) return;
    const strip = this.tabsStripEl;

    // Never blow away `strip.innerHTML` while the user is actively typing
    // an inline sheet tab rename when remote Presence or OpDelta arrives!
    if (
      this.activeTabRename &&
      strip.contains(this.activeTabRename.inputEl)
    ) {
      this.updateSheetTabPeersInPlace();
      return;
    }

    const msg = this.controller.messages;
    const sheets = this.backend.listSheets();
    const activeIdx = this.backend.getActiveSheetIndex();
    const peers = this.controller.activePeers;
    const visibleSheets = sheets.filter((s) => !s.hidden);
    const canMove = !this.readOnly && Boolean(this.backend.moveSheet);

    // Structural fingerprint: skip tearing down & recreating .rs-sheet-tab DOM nodes when tabs didn't change
    let structureKey = `${this.readOnly ? 1 : 0}|${canMove ? 1 : 0}|${msg.allSheets}|${msg.addSheet}`;
    for (const s of visibleSheets) {
      structureKey += `|${s.id}:${s.index}:${s.name}:${s.tabColor ?? ''}`;
    }
    let peersKey = '';
    for (const p of peers) {
      peersKey += `${p.peerId}:${p.colorSlot}:${p.activeSheetId}:${p.displayName}|`;
    }

    if (
      structureKey === this.lastTabsStructureKey &&
      this.tabsScrollEl &&
      this.renderedTabButtons.length === visibleSheets.length &&
      this.renderedTabButtons.every((btn) => btn.parentElement === this.tabsScrollEl)
    ) {
      if (activeIdx !== this.lastTabsActiveIdx) {
        const hasSelectedVisible = visibleSheets.some((s) => s.index === activeIdx);
        const from = indicatorBox(
          this.renderedTabButtons.find((tab) => tab.getAttribute('aria-selected') === 'true'),
          '::after',
        );
        this.renderedTabButtons.forEach((tab, visiblePos) => {
          const sIdx = Number(tab.dataset['sheetIdx'] ?? -1);
          const isSelected = sIdx === activeIdx;
          const selStr = isSelected ? 'true' : 'false';
          if (tab.getAttribute('aria-selected') !== selStr) {
            tab.setAttribute('aria-selected', selStr);
          }
          const nextTabIdx = isSelected || (!hasSelectedVisible && visiblePos === 0) ? 0 : -1;
          if (tab.tabIndex !== nextTabIdx) {
            tab.tabIndex = nextTabIdx;
          }
        });
        this.lastTabsActiveIdx = activeIdx;
        this.revealActiveSheetTabInStrip();
        glideIndicator(
          from,
          this.renderedTabButtons.find((tab) => tab.getAttribute('aria-selected') === 'true'),
          '::after',
        );
      }
      if (peersKey !== this.lastTabsPeersKey) {
        this.updateSheetTabPeersInPlace();
        this.lastTabsPeersKey = peersKey;
      }
      return;
    }

    // Keep persistent all-sheets, scroll paddles `‹` `›`, `.rs-tabs-scroll`, and pinned `+` button.
    if (!this.allSheetsBtnEl) {
      const listBtn = document.createElement('button');
      listBtn.type = 'button';
      listBtn.className = 'rs-btn rs-all-sheets';
      listBtn.innerHTML = renderIconSvg('table', { size: 15 });
      listBtn.addEventListener('mousedown', (e) => {
        if (this.inputController?.canPointModeAcceptReference()) {
          e.preventDefault();
        }
      });
      listBtn.addEventListener('click', () => this.showAllSheetsMenu(listBtn));
      this.allSheetsBtnEl = listBtn;
    }
    const listBtn = this.allSheetsBtnEl;
    listBtn.title = msg.allSheets;
    listBtn.setAttribute('aria-label', msg.allSheets);

    if (!this.tabsPrevBtnEl) {
      const prev = document.createElement('div');
      prev.className = 'rs-btn rs-tabs-nav-btn';
      prev.setAttribute('role', 'button');
      prev.tabIndex = 0;
      prev.hidden = true;
      prev.dataset['tabsNav'] = 'prev';
      prev.innerHTML = renderIconSvg('chevron-left', { size: 13, strokeWidth: 1.75 });
      this.tabsPrevBtnEl = prev;
    }
    this.tabsPrevBtnEl.title = msg.tabsScrollLeft;
    this.tabsPrevBtnEl.setAttribute('aria-label', msg.tabsScrollLeft);

    if (!this.tabsScrollEl) {
      const scrollBox = document.createElement('div');
      scrollBox.className = 'rs-tabs-scroll';
      this.tabsScrollEl = scrollBox;
    }
    const tabsContainer = this.tabsScrollEl;

    if (!this.tabsNextBtnEl) {
      const next = document.createElement('div');
      next.className = 'rs-btn rs-tabs-nav-btn';
      next.setAttribute('role', 'button');
      next.tabIndex = 0;
      next.hidden = true;
      next.dataset['tabsNav'] = 'next';
      next.innerHTML = renderIconSvg('chevron-right', { size: 13, strokeWidth: 1.75 });
      this.tabsNextBtnEl = next;
    }
    this.tabsNextBtnEl.title = msg.tabsScrollRight;
    this.tabsNextBtnEl.setAttribute('aria-label', msg.tabsScrollRight);

    if (!this.addSheetBtnEl) {
      const addBtn = document.createElement('button');
      addBtn.type = 'button';
      addBtn.className = 'rs-btn rs-add-sheet-btn';
      addBtn.innerHTML = renderIconSvg('plus', { size: 15 });
      addBtn.addEventListener('click', () => {
        this.edit((b) => b.addSheet());
        this.syncDomChrome();
        this.renderer?.renderNow();
      });
      this.addSheetBtnEl = addBtn;
    }
    const addBtn = this.addSheetBtnEl;
    addBtn.title = msg.addSheet;
    addBtn.setAttribute('aria-label', msg.addSheet);

    const tabsWereAt = tabPositions(this.renderedTabButtons);
    setChildren(tabsContainer);
    if (this.readOnly) {
      setChildren(strip, listBtn, this.tabsPrevBtnEl, tabsContainer, this.tabsNextBtnEl);
    } else {
      setChildren(strip, listBtn, this.tabsPrevBtnEl, tabsContainer, this.tabsNextBtnEl, addBtn);
    }

    if (!this.tabsOverflowHandle) {
      this.tabsOverflowHandle = bindRibbonScrollableStrip(
        tabsContainer,
        this.tabsPrevBtnEl,
        this.tabsNextBtnEl,
        strip,
      );
    }

    const hasSelectedVisible = visibleSheets.some((s) => s.index === activeIdx);
    const nextTabButtons: HTMLButtonElement[] = [];

    visibleSheets.forEach((s, visiblePos) => {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'rs-sheet-tab';
      tab.dataset['sheetId'] = String(s.id);
      tab.dataset['sheetIdx'] = String(s.index);
      const isSelected = s.index === activeIdx;
      tab.setAttribute('role', 'tab');
      tab.setAttribute('aria-selected', isSelected ? 'true' : 'false');
      tab.tabIndex = isSelected || (!hasSelectedVisible && visiblePos === 0) ? 0 : -1;
      if (s.tabColor) {
        tab.classList.add('rs-tab-colored');
        tab.style.setProperty('--rs-tab-color', s.tabColor);
      }
      tab.addEventListener('mousedown', (e) => {
        if (this.inputController?.canPointModeAcceptReference()) {
          e.preventDefault();
        }
      });
      if (canMove) {
        tab.addEventListener('pointerdown', (e) => {
          if (this.inputController?.canPointModeAcceptReference()) return;
          this.beginTabDrag(e, s.index);
        });
      }

      const labelSpan = document.createElement('span');
      labelSpan.className = 'rs-tab-label';
      labelSpan.textContent = s.name;
      tab.appendChild(labelSpan);

      const peerWrap = document.createElement('span');
      peerWrap.className = 'rs-tab-peers';
      peerWrap.style.display = 'inline-flex';
      peerWrap.style.alignItems = 'center';
      peerWrap.style.gap = '4px';
      this.populateSheetTabPeerDots(peerWrap, s.id, s.index, peers);
      tab.appendChild(peerWrap);

      tab.addEventListener('click', () => {
        this.switchSheetOrPointMode(s.index);
      });

      tab.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowRight' || e.key === 'ArrowLeft' || e.key === 'Home' || e.key === 'End') {
          e.preventDefault();
          const tabBtns = Array.from(strip.querySelectorAll<HTMLButtonElement>('.rs-sheet-tab'));
          const curPos = tabBtns.indexOf(tab);
          if (curPos >= 0 && tabBtns.length > 0) {
            const nextPos =
              e.key === 'Home'
                ? 0
                : e.key === 'End'
                  ? tabBtns.length - 1
                  : (curPos + (e.key === 'ArrowRight' ? 1 : -1) + tabBtns.length) % tabBtns.length;
            const nextBtn = tabBtns[nextPos];
            if (nextBtn) {
              for (const b of tabBtns) b.tabIndex = b === nextBtn ? 0 : -1;
              nextBtn.focus();
            }
          }
        } else if (e.key === 'F2') {
          e.preventDefault();
          this.beginInlineTabRename(tab, s.index, s.id, s.name);
        } else if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) {
          e.preventDefault();
          this.showSheetTabContextMenu(s.index, tab);
        }
      });

      tab.addEventListener('dblclick', () => this.beginInlineTabRename(tab, s.index, s.id, s.name));
      tab.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        this.showSheetTabContextMenu(s.index, tab);
      });

      tabsContainer.appendChild(tab);
      nextTabButtons.push(tab);
    });

    this.renderedTabButtons = nextTabButtons;
    this.lastTabsStructureKey = structureKey;
    this.lastTabsActiveIdx = activeIdx;
    this.lastTabsPeersKey = peersKey;
    this.revealActiveSheetTabInStrip();
    settleTabs(tabsWereAt, nextTabButtons);
  }

  private beginTabDrag(down: PointerEvent, sheet: number): void {
    const strip = this.tabsStripEl;
    // A finger scrolls the tabs.
    if (!strip || down.button !== 0 || down.pointerType === 'touch') return;
    this.activeTabDragCleanup?.();
    const marker = document.createElement('span');
    marker.className = 'rs-tab-drop';
    const move = (e: PointerEvent): void => {
      if (!marker.isConnected && Math.abs(e.clientX - down.clientX) < 6) return;
      const tabs = Array.from(strip.querySelectorAll<HTMLElement>('.rs-sheet-tab'));
      const next = tabs.find((tab) => {
        const { left, width } = tab.getBoundingClientRect();
        return e.clientX < left + width / 2;
      });
      if (next) next.before(marker);
      else tabs.at(-1)?.after(marker);
    };
    const cleanup = (): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', drop);
      window.removeEventListener('pointercancel', drop);
      marker.remove();
      if (this.activeTabDragCleanup === cleanup) {
        this.activeTabDragCleanup = null;
      }
    };
    const drop = (e: PointerEvent): void => {
      const wasConnected = marker.isConnected;
      const next = (marker.nextElementSibling as HTMLElement | null)?.dataset['sheetIdx'];
      const previous = (marker.previousElementSibling as HTMLElement | null)?.dataset['sheetIdx'];
      cleanup();
      if (!wasConnected) return;
      const before = next === undefined ? Number(previous) + 1 : Number(next);
      const to = before > sheet ? before - 1 : before;
      if (e.type !== 'pointerup' || to === sheet) return;
      this.edit((b) => {
        b.setActiveSheetIndex(sheet);
        b.moveSheet!(sheet, to);
      });
      this.mirrorEl?.focus({ preventScroll: true });
    };
    this.activeTabDragCleanup = cleanup;
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', drop);
    window.addEventListener('pointercancel', drop);
  }

  private populateSheetTabPeerDots(
    container: HTMLElement,
    sheetId: number,
    sheetIdx: number,
    peers: readonly SyncPeerPresence[],
  ): void {
    container.innerHTML = '';
    const matchId = sheetId >= 0 ? sheetId : sheetIdx;
    const sheetPeers = peers.filter((p) => p.activeSheetId === matchId);
    for (const peer of sheetPeers.slice(0, 3)) {
      const dot = document.createElement('span');
      dot.className = 'rs-peer-dot';
      dot.style.background = getPeerPresenceColor(peer.colorSlot).base;
      dot.title = peer.displayName;
      container.appendChild(dot);
    }
    if (sheetPeers.length > 3) {
      const more = document.createElement('span');
      more.className = 'rs-tabular-nums';
      more.style.fontSize = '11px';
      more.textContent = `+${sheetPeers.length - 3}`;
      container.appendChild(more);
    }
  }

  private updateSheetTabPeersInPlace(): void {
    if (!this.tabsStripEl) return;
    const peers = this.controller.activePeers;
    const activeIdx = this.backend.getActiveSheetIndex();
    const tabs = this.tabsStripEl.querySelectorAll<HTMLButtonElement>('.rs-sheet-tab');
    tabs.forEach((tab) => {
      const sId = Number(tab.dataset['sheetId'] ?? -1);
      const sIdx = Number(tab.dataset['sheetIdx'] ?? -1);
      tab.setAttribute('aria-selected', sIdx === activeIdx ? 'true' : 'false');
      const peerWrap = tab.querySelector<HTMLElement>('.rs-tab-peers');
      if (peerWrap) {
        this.populateSheetTabPeerDots(peerWrap, sId, sIdx, peers);
      }
    });
  }

  private beginInlineTabRename(
    tabEl: HTMLButtonElement,
    sheetIdx: number,
    sheetId: number,
    currentName: string,
  ): void {
    if (this.readOnly) return;
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'rs-input rs-tab-rename-input';
    input.value = currentName;
    input.style.width = '116px';
    input.style.height = '26px';
    this.activeTabRename = { sheetId, sheetIdx, inputEl: input };
    tabEl.replaceWith(input);
    input.focus();
    input.select();

    let finished = false;
    const finish = (commit: boolean, byKey = false): void => {
      if (finished) return;
      const name = input.value.trim();
      if (commit && name.length > 0 && name !== currentName) {
        const at = this.backend.listSheets().findIndex((s) => s.id === sheetId);
        const renamed = this.edit((b) => {
          b.renameSheet(at >= 0 ? at : sheetIdx, name);
          return true;
        });
        if (!renamed && byKey) {
          input.focus();
          input.select();
          return;
        }
      }
      finished = true;
      this.activeTabRename = null;
      this.lastTabsStructureKey = '';
      this.renderSheetTabs();
      this.renderer?.invalidate();
    };

    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        finish(true, true);
        if (finished) this.mirrorEl?.focus({ preventScroll: true });
      } else if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        finish(false);
        this.dismissErrorBanner();
        this.mirrorEl?.focus({ preventScroll: true });
      }
    });
    input.addEventListener('blur', () => finish(true));
  }

  private syncViewModeButtonsDom(): void {
    const msg = this.controller.messages;
    if (this.statusViewModeGroupEl) {
      this.statusViewModeGroupEl.setAttribute('aria-label', msg.viewModeGroupLabel);
    }
    const labels: Record<SpreadsheetViewMode, string> = {
      normal: msg.viewModeNormal,
      'page-break': msg.viewModePageBreak,
      'page-layout': msg.viewModePageLayout,
    };
    const buttons = [...this.statusViewModeBtns.values()];
    const pressedBtn = (): HTMLButtonElement | undefined =>
      buttons.find((btn) => btn.getAttribute('aria-pressed') === 'true');
    const wasPressed = pressedBtn();
    const from = indicatorBox(wasPressed, '::before');
    for (const [mode, btn] of this.statusViewModeBtns.entries()) {
      const label = labels[mode];
      if (btn.title !== label) {
        btn.title = label;
        btn.setAttribute('aria-label', label);
      }
      const pressed = this.currentViewMode === mode ? 'true' : 'false';
      if (btn.getAttribute('aria-pressed') !== pressed) {
        btn.setAttribute('aria-pressed', pressed);
      }
    }
    if (pressedBtn() !== wasPressed) glideIndicator(from, pressedBtn(), '::before');
  }

  private ensureStatusBarDom(): void {
    const box = this.statusRightEl;
    if (!box) return;
    if (this.statusZoomSelectEl && box.contains(this.statusZoomSelectEl)) {
      return;
    }

    box.innerHTML = '';

    const staleChip = document.createElement('span');
    staleChip.className = 'rs-stale-chip';
    staleChip.setAttribute('role', 'status');
    staleChip.hidden = true;
    this.statusStaleChipEl = staleChip;

    const syncChip = document.createElement('span');
    syncChip.className = 'rs-sync-chip';
    syncChip.hidden = true;
    syncChip.addEventListener('click', () => {
      const count = this.controller.unsyncedRejectedCount;
      if (count > 0) {
        this.showCollabUnsyncedBanner(count);
      }
    });
    this.statusSyncChipEl = syncChip;

    const peerPills = document.createElement('span');
    peerPills.style.display = 'contents';
    this.statusPeerPillsEl = peerPills;

    const aggGroup = document.createElement('span');
    aggGroup.className = 'rs-agg-group';
    aggGroup.hidden = true;
    const aggDiv = document.createElement('span');
    aggDiv.className = 'rs-status-divider';
    const aggText = document.createElement('span');
    aggText.className = 'rs-tabular-nums rs-agg-text';
    aggGroup.append(aggDiv, aggText);
    this.statusAggGroupEl = aggGroup;
    this.statusAggTextEl = aggText;

    const pluginWidgets = document.createElement('span');
    pluginWidgets.style.display = 'contents';
    this.statusPluginWidgetsEl = pluginWidgets;

    const zDiv = document.createElement('span');
    zDiv.className = 'rs-status-divider';

    const viewGroup = document.createElement('div');
    viewGroup.className = 'rs-view-mode-group';
    viewGroup.setAttribute('role', 'group');
    this.statusViewModeGroupEl = viewGroup;
    this.statusViewModeBtns.clear();
    const viewSpecs: readonly [SpreadsheetViewMode, IconName][] = [
      ['normal', 'grid-3x3'],
      ['page-break', 'columns-2'],
      ['page-layout', 'layout-template'],
    ];
    for (const [mode, icon] of viewSpecs) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-btn rs-view-mode-btn';
      btn.dataset['viewMode'] = mode;
      btn.innerHTML = renderIconSvg(icon, { size: 13, strokeWidth: 1.65 });
      btn.addEventListener('click', () => this.setViewMode(mode));
      viewGroup.appendChild(btn);
      this.statusViewModeBtns.set(mode, btn);
    }
    this.syncViewModeButtonsDom();

    const zoomSel = document.createElement('select');
    zoomSel.className = 'rs-select rs-zoom-select rs-tabular-nums';
    for (const pct of [50, 75, 100, 125, 150, 200]) {
      const opt = document.createElement('option');
      opt.value = String(pct);
      opt.textContent = `${pct}%`;
      zoomSel.appendChild(opt);
    }
    zoomSel.addEventListener('change', () => {
      this.setZoomPercent(Number(zoomSel.value));
    });
    this.statusZoomSelectEl = zoomSel;

    this.lastStatusStaleText = '';
    this.lastStatusSyncState = '';
    this.lastStatusSyncText = '';
    this.lastStatusPeersKey = '';
    this.lastStatusAggText = '';
    this.lastStatusPluginsKey = '';

    box.append(staleChip, syncChip, peerPills, aggGroup, pluginWidgets, zDiv, viewGroup, zoomSel);
  }

  private renderStatusAggregates(
    agg: ReturnType<SheetBackend['getSelectionAggregates']> | null,
  ): void {
    const msg = this.controller.messages;
    const locale = this.controller.locale;
    const statItems: { readonly id: string; readonly label: string; readonly value: string }[] = [];
    if (agg && agg.count > 1) {
      // Like the active cell: a column of dates has a first and a last date, not two serial numbers.
      const sheet = this.backend.getActiveSheetIndex();
      const ac = this.inputController?.currentActiveCell ?? { row: 0, col: 0 };
      const isDate = this.backend.getCellSnapshot(sheet, ac.row, ac.col).style.numberFormat === 'date';
      const fmtAgg = (n: number): string =>
        this.backend.formatLike?.(sheet, ac, n) ||
        formatNumberForLocale(n, locale, { useGrouping: true, maxFractionDigits: 2 });
      statItems.push({ id: 'count', label: msg.statusCount, value: String(agg.count) });
      if (agg.numericCount > 0) {
        statItems.push({
          id: 'numericCount',
          label: msg.statusNumericCount,
          value: String(agg.numericCount),
        });
      }
      if (agg.sum !== null && !isDate) {
        statItems.push({ id: 'sum', label: msg.statusSum, value: fmtAgg(agg.sum) });
      }
      if (agg.average !== null) {
        statItems.push({ id: 'avg', label: msg.statusAvgShort, value: fmtAgg(agg.average) });
      }
      if (agg.min !== null) {
        statItems.push({ id: 'min', label: msg.statusMin, value: fmtAgg(agg.min) });
      }
      if (agg.max !== null) {
        statItems.push({ id: 'max', label: msg.statusMax, value: fmtAgg(agg.max) });
      }
    }
    const nextAggKey = statItems.map((s) => `${s.id}:${s.label}:${s.value}`).join('|');
    if (this.statusAggGroupEl && this.statusAggTextEl) {
      const shouldHide = statItems.length === 0;
      if (this.statusAggGroupEl.hidden !== shouldHide) {
        this.statusAggGroupEl.hidden = shouldHide;
      }
      if (!shouldHide && this.lastStatusAggText !== nextAggKey) {
        // While a selection is being dragged the figures only follow it; once it rests, a change shows.
        const now = Date.now();
        const rested = now - this.lastStatusAggAt > 250;
        this.lastStatusAggAt = now;
        const before = new Map(
          (rested ? Array.from(this.statusAggTextEl.children) : []).map((el) => [
            (el as HTMLElement).dataset['stat'],
            el.querySelector?.('strong')?.textContent,
          ]),
        );
        setChildren(this.statusAggTextEl);
        for (const stat of statItems) {
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'rs-agg-item rs-tabular-nums';
          btn.dataset['stat'] = stat.id;
          const tip = msg.copyStatTooltip.replace('{0}', stat.label);
          btn.title = tip;
          btn.setAttribute('aria-label', `${stat.label}: ${stat.value} — ${tip}`);
          const lbl = document.createElement('span');
          lbl.textContent = `${stat.label}: `;
          const val = document.createElement('strong');
          val.textContent = stat.value;
          btn.append(lbl, val);
          btn.addEventListener('click', () => {
            void this.copyTextWithFallback(stat.value).then((ok) => {
              if (ok) {
                this.showNotice(
                  msg.copiedStat.replace('{0}', stat.label).replace('{1}', stat.value),
                );
              } else {
                this.showNotice(msg.copyFailed, 'error');
              }
            });
          });
          this.statusAggTextEl.append(btn);
          if (before.has(stat.id) && before.get(stat.id) !== stat.value) settleFigure(val);
        }
      }
      this.lastStatusAggText = nextAggKey;
    }
  }

  private updateStatusBar(): void {
    if (!this.statusRightEl) return;
    this.ensureStatusBarDom();
    const msg = this.controller.messages;

    // 0. Workbook-level stale/outdated cached formula indicator (visible even when cursor is elsewhere)
    if (this.statusStaleChipEl) {
      const staleCount = this.backend.getStaleExternalFormulaCount?.() ?? 0;
      const shouldHide = staleCount <= 0;
      if (this.statusStaleChipEl.hidden !== shouldHide) {
        this.statusStaleChipEl.hidden = shouldHide;
      }
      const nextStaleText = shouldHide
        ? ''
        : msg.staleCachedCellsBadge.replace('{0}', String(staleCount));
      if (this.lastStatusStaleText !== nextStaleText) {
        this.statusStaleChipEl.textContent = nextStaleText;
        this.statusStaleChipEl.title = shouldHide ? '' : msg.staleCachedCellsTooltip;
        this.lastStatusStaleText = nextStaleText;
      }
    }

    // 1. LAN Collaboration Sync Chip + Active Viewer Badges (hidden when idle offline with 0 unsynced deltas!)
    const syncState = this.controller.syncState;
    const unsyncedRejected = this.controller.unsyncedRejectedCount;
    const isIdleOffline =
      (!syncState || syncState === 'disconnected') && unsyncedRejected === 0;
    if (this.statusSyncChipEl) {
      if (this.statusSyncChipEl.hidden !== isIdleOffline) {
        this.statusSyncChipEl.hidden = isIdleOffline;
      }
      if (isIdleOffline) {
        if (this.lastStatusSyncText !== '') {
          this.statusSyncChipEl.textContent = '';
          this.lastStatusSyncText = '';
        }
        this.statusSyncChipEl.style.cursor = '';
      } else {
        const baseSyncText =
          syncState === 'connected'
            ? msg.syncConnected
            : syncState === 'connecting' || syncState === 'reconnecting'
              ? msg.syncConnecting
              : syncState === 'error'
                ? msg.syncError
                : '';
        const unsyncedLabel = msg.syncUnsyncedChip.replace('{0}', String(unsyncedRejected));
        const syncText =
          unsyncedRejected > 0
            ? baseSyncText
              ? `${baseSyncText} · ${unsyncedLabel}`
              : unsyncedLabel
            : baseSyncText;
        const effectiveChipState = unsyncedRejected > 0 ? 'error' : syncState;
        if (this.lastStatusSyncState !== effectiveChipState) {
          this.statusSyncChipEl.dataset['state'] = effectiveChipState;
          this.lastStatusSyncState = effectiveChipState;
        }
        if (this.lastStatusSyncText !== syncText) {
          this.statusSyncChipEl.textContent = syncText;
          this.lastStatusSyncText = syncText;
        }
        this.statusSyncChipEl.style.cursor = unsyncedRejected > 0 ? 'pointer' : '';
      }
    }
    this.syncRejectedBannerActions();

    const visiblePeers = this.controller.activePeers.slice(0, 3);
    let peersKey = '';
    for (const peer of visiblePeers) {
      peersKey += `${peer.peerId}:${peer.colorSlot}:${peer.displayName}|`;
    }
    if (this.statusPeerPillsEl && peersKey !== this.lastStatusPeersKey) {
      this.lastStatusPeersKey = peersKey;
      this.statusPeerPillsEl.innerHTML = '';
      for (const peer of visiblePeers) {
        const pColor = getPeerPresenceColor(peer.colorSlot);
        const pill = document.createElement('span');
        pill.className = 'rs-sync-chip';
        pill.style.background = pColor.tagFill;
        pill.style.color = pColor.tagText;
        pill.textContent = peer.displayName;
        this.statusPeerPillsEl.appendChild(pill);
      }
    }

    // 2. Full Selection Aggregates (`Đếm | Đếm số | Tổng | TB | Min | Max`, click-to-copy, async-debounced > 50,000 cells!)
    if (this.pendingAggTimer !== null) {
      clearTimeout(this.pendingAggTimer);
      this.pendingAggTimer = null;
    }
    const gen = ++this.aggComputeGeneration;
    const ranges = this.inputController?.allSelectedRanges ?? [];
    const hasMultiCellSelection =
      ranges.length > 1 ||
      (ranges.length === 1 &&
        (ranges[0]!.startRow !== ranges[0]!.endRow || ranges[0]!.startCol !== ranges[0]!.endCol));
    if (!hasMultiCellSelection) {
      this.renderStatusAggregates(null);
    } else {
      let totalSelectedArea = 0;
      for (const r of ranges) {
        totalSelectedArea +=
          (Math.abs(r.endRow - r.startRow) + 1) * (Math.abs(r.endCol - r.startCol) + 1);
        if (totalSelectedArea > 50_000) break;
      }
      if (totalSelectedArea > 50_000) {
        const snapshotRanges = ranges.map((r) => ({ ...r }));
        const targetSheet = this.backend.getActiveSheetIndex();
        this.pendingAggTimer = setTimeout(() => {
          this.pendingAggTimer = null;
          if (gen !== this.aggComputeGeneration || !this.isConnected) return;
          const agg = this.backend.getSelectionAggregates(targetSheet, snapshotRanges);
          this.renderStatusAggregates(agg);
        }, 16);
      } else {
        const agg = this.backend.getSelectionAggregates(this.backend.getActiveSheetIndex(), ranges);
        this.renderStatusAggregates(agg);
      }
    }

    // 3. PluginRegistry Status Bar Widgets (diffed in-place!)
    if (this.statusPluginWidgetsEl) {
      const widgets = this.plugins.renderStatusBarWidgets(this.buildUiSlotContext());
      let pluginsKey = '';
      for (const w of widgets) {
        pluginsKey += `${w.pluginId}:${w.widgetId}:${w.state.text}:${w.state.tooltip ?? ''}:${w.state.tabularNums ? 1 : 0}|`;
      }
      if (pluginsKey !== this.lastStatusPluginsKey) {
        this.lastStatusPluginsKey = pluginsKey;
        this.statusPluginWidgetsEl.innerHTML = '';
        for (const w of widgets) {
          const wSpan = document.createElement('span');
          if (w.state.tabularNums) wSpan.className = 'rs-tabular-nums';
          if (w.state.tooltip) wSpan.title = w.state.tooltip;
          wSpan.textContent = w.state.text;
          this.statusPluginWidgetsEl.appendChild(wSpan);
        }
      }
    }

    // 4. View Mode Group + Persistent Zoom Control
    this.syncViewModeButtonsDom();
    if (this.statusZoomSelectEl) {
      if (this.statusZoomSelectEl.getAttribute('aria-label') !== msg.zoomLabel) {
        this.statusZoomSelectEl.setAttribute('aria-label', msg.zoomLabel);
      }
      syncZoomSelectValue(
        this.statusZoomSelectEl,
        Math.round((this.renderer?.viewport.zoom ?? 1) * 100),
      );
    }
  }

  /* --------------------------------------------------------------------------
   * Formula Bar Autocomplete & F4 Lock Handling
   * -------------------------------------------------------------------------- */

  private refreshAutocomplete(text: string, caretPos: number): void {
    if (!this.autocompleteEl) return;
    const items = this.controller.getFormulaSuggestions(text, caretPos);
    this.acEntries = items;
    this.acSelectedIndex = 0;
    this.acUserNavigated = false;

    if (items.length === 0) {
      this.hideAutocomplete();
      return;
    }

    const box = this.autocompleteEl;
    box.innerHTML = '';
    items.forEach((entry, idx) => {
      const row = document.createElement('div');
      row.className = 'rs-ac-item';
      row.setAttribute('role', 'option');
      row.setAttribute('aria-selected', idx === this.acSelectedIndex ? 'true' : 'false');
      row.innerHTML =
        `<div class="rs-ac-head"><span class="rs-ac-name">${escapeHtml(entry.name)}</span>` +
        `<span class="rs-ac-cat">${escapeHtml(entry.category)}</span></div>` +
        `<div class="rs-ac-desc">${escapeHtml(entry.summary)}</div>`;
      row.title = entry.summary;
      row.addEventListener('mousedown', (e) => {
        e.preventDefault();
        this.acceptAutocompleteEntry(entry);
      });
      box.appendChild(row);
    });
    box.hidden = false;
    this.positionFormulaPopups();
  }

  /** Moves the choice in the suggestion list, round from the last to the first. */
  private stepAutocomplete(delta: 1 | -1): void {
    this.acUserNavigated = true;
    const rows = this.autocompleteEl?.querySelectorAll<HTMLElement>('.rs-ac-item');
    const from = indicatorBox(rows?.[this.acSelectedIndex], '::before');
    this.acSelectedIndex = (this.acSelectedIndex + delta + this.acEntries.length) % this.acEntries.length;
    rows?.forEach((el, idx) => {
      const selected = idx === this.acSelectedIndex;
      el.setAttribute('aria-selected', selected ? 'true' : 'false');
      if (selected && typeof el.scrollIntoView === 'function') el.scrollIntoView({ block: 'nearest' });
    });
    glideIndicator(from, rows?.[this.acSelectedIndex], '::before');
  }

  private hideAutocomplete(): void {
    if (this.autocompleteEl) {
      this.autocompleteEl.hidden = true;
      this.autocompleteEl.style.top = '';
      this.autocompleteEl.style.left = '';
      this.autocompleteEl.innerHTML = '';
    }
    this.acEntries = [];
    this.acUserNavigated = false;
  }

  private shouldSuppressImplicitAutocompleteTab(text: string, caretPos: number): boolean {
    if (this.acUserNavigated) return false;
    const extracted = extractFormulaFunctionPrefix(text, caretPos);
    if (!extracted) return true;
    const up = extracted.prefix.toUpperCase();
    if (up === 'TRUE' || up === 'FALSE') return true;
    const names = this.backend.listDefinedNames?.() ?? [];
    return names.some((d) => d.name.toUpperCase() === up);
  }

  /** The reference chips share the line of the formula bar with the formula, and give way to it. */
  private syncRefsBarRoom(): void {
    const input = this.formulaInputEl;
    const bar = this.formulaRefsBarEl;
    const context = document.createElement('canvas').getContext?.('2d');
    if (!input || !bar || bar.hidden || !context || typeof getComputedStyle === 'undefined') return;
    const style = getComputedStyle(input);
    context.font = style.font;
    const text = context.measureText(input.value.split('\n', 1)[0]!).width + Number.parseFloat(style.paddingLeft);
    bar.toggleAttribute('data-crowded', text + 12 > input.clientWidth - bar.offsetWidth);
  }

  /**
   * Positions `.rs-autocomplete` and `.rs-param-hint` right below/above the inline edited cell
   * when `activeEditSource === 'mirror'` on the editing sheet, or anchors them below the Formula Bar
   * when typing in `.rs-formula-input` or pointing across sheets.
   */
  private positionFormulaPopups(): void {
    const ic = this.inputController;
    const inlineOnOriginSheet =
      Boolean(ic?.isEditing) &&
      ic?.activeEditSource === 'mirror' &&
      this.backend.getActiveSheetIndex() === ic?.currentEditSheetIndex &&
      Boolean(this.mirrorEl);

    if (inlineOnOriginSheet && this.mirrorEl) {
      const wrapRect = this.formulaInputEl?.parentElement?.getBoundingClientRect?.();
      const mirrorRect = this.mirrorEl.getBoundingClientRect?.();
      const rootRect = this.rootEl?.getBoundingClientRect?.();
      const hasRealMirrorRect = Boolean(
        wrapRect &&
          mirrorRect &&
          rootRect &&
          mirrorRect.height > 0 &&
          rootRect.height > 0 &&
          mirrorRect.height < rootRect.height,
      );

      let mirrorTopRel: number;
      let mirrorBottomRel: number;
      let mirrorLeftRel: number;
      let rootTopRel: number;
      let rootBottomRel: number;
      let rootLeftRel: number;
      let rootRightRel: number;

      if (hasRealMirrorRect) {
        mirrorTopRel = mirrorRect!.top - wrapRect!.top;
        mirrorBottomRel = mirrorRect!.bottom - wrapRect!.top;
        mirrorLeftRel = mirrorRect!.left - wrapRect!.left;
        rootTopRel = rootRect!.top - wrapRect!.top;
        rootBottomRel = rootRect!.bottom - wrapRect!.top;
        rootLeftRel = rootRect!.left - wrapRect!.left;
        rootRightRel = rootRect!.right - wrapRect!.left;
      } else {
        const stageTop = Number.parseFloat(this.mirrorEl.style.top || '0') || 0;
        const stageLeft = Number.parseFloat(this.mirrorEl.style.left || '0') || 0;
        const mirrorH =
          Number.parseFloat(this.mirrorEl.style.minHeight || this.mirrorEl.style.height || '24') ||
          24;
        mirrorTopRel = 38 + stageTop;
        mirrorBottomRel = mirrorTopRel + mirrorH;
        mirrorLeftRel = -120 + stageLeft;
        rootTopRel = -80;
        rootBottomRel = 560;
        rootLeftRel = -130;
        rootRightRel = 820;
      }

      const placeBox = (
        box: HTMLElement | null,
        fallbackW: number,
        fallbackH: number,
        extraDx = 0,
        extraDy = 0,
      ): void => {
        if (!box || box.hidden) return;
        const below = rootBottomRel - 8 - (mirrorBottomRel + 4);
        const above = mirrorTopRel - 4 - (rootTopRel + 4);
        if (box === this.paramHintEl) {
          box.toggleAttribute?.('data-folded', this.paramHintFolded);
          if ((box.offsetHeight || fallbackH) > Math.max(below, above)) box.toggleAttribute?.('data-folded', true);
        }
        box.style.maxHeight = '';
        const wantedH = box.offsetHeight || fallbackH;
        const flipAbove = wantedH > below && above > below;
        const boxH = Math.min(wantedH, Math.max(below, above));
        if (boxH < wantedH) box.style.maxHeight = `${Math.floor(boxH)}px`;
        const boxW = box.offsetWidth || fallbackW;
        const baseTop = flipAbove ? mirrorTopRel - boxH - 4 : mirrorBottomRel + 4;
        const clampedLeft = Math.max(
          rootLeftRel + 8,
          Math.min(rootRightRel - boxW - 8, mirrorLeftRel),
        );
        box.style.top = `${Math.round(baseTop + extraDy)}px`;
        box.style.left = `${Math.round(clampedLeft + extraDx)}px`;
      };

      placeBox(this.autocompleteEl, 340, 220);
      placeBox(
        this.paramHintEl,
        320,
        52,
        this.paramHintDragOffset?.dx ?? 0,
        this.paramHintDragOffset?.dy ?? 0,
      );
      return;
    }

    this.paramHintEl?.toggleAttribute?.('data-folded', this.paramHintFolded);
    const wrapLeft = this.formulaInputEl?.parentElement?.getBoundingClientRect?.().left ?? 0;
    const rootRight = this.rootEl?.getBoundingClientRect?.().right ?? 0;
    for (const box of [this.autocompleteEl, this.paramHintEl]) {
      if (!box || box.hidden) continue;
      const drag = box === this.paramHintEl ? this.paramHintDragOffset : null;
      const left = Math.min(0, rootRight - 8 - wrapLeft - (box.offsetWidth || 0)) + (drag?.dx ?? 0);
      box.style.maxHeight = '';
      box.style.left = rootRight > 0 ? `${Math.round(left)}px` : '';
      const gap = this.gapPastEditedCell(box) + (drag?.dy ?? 0);
      box.style.top = gap ? `calc(100% + ${Math.round(4 + gap)}px)` : '';
    }
  }

  /** How far a box under the formula bar has to move down to show the cell being typed, which it may cover. */
  private gapPastEditedCell(box: HTMLElement): number {
    const ic = this.inputController;
    const here = ic?.isEditing && ic.currentEditSheetIndex === this.backend.getActiveSheetIndex();
    const cell = here ? this.mirrorEl?.getBoundingClientRect?.() : undefined;
    const root = this.rootEl?.getBoundingClientRect?.();
    if (!cell || !root || cell.height === 0) return 0;
    box.style.top = '';
    const at = box.getBoundingClientRect();
    const gap = cell.bottom - at.top + 4;
    const covers = at.top < cell.bottom && at.bottom > cell.top && at.left < cell.right && at.right > cell.left;
    return covers && at.bottom + gap <= root.bottom - 8 ? gap : 0;
  }

  /** Handles `ArrowUp`/`ArrowDown`/`Tab` in inline cell editor when formula autocomplete is open. */
  private handleInlineEditKeyDown(ev: GridKeyEventLike): boolean {
    if (this.autocompleteEl?.hidden || this.acEntries.length === 0) return false;
    if (ev.key === 'Escape') {
      ev.preventDefault?.();
      ev.stopPropagation?.();
      this.hideAutocomplete();
      return true;
    }
    if (ev.ctrlKey || ev.metaKey || ev.altKey) return false;
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault?.();
      this.stepAutocomplete(ev.key === 'ArrowDown' ? 1 : -1);
      return true;
    }
    if (ev.key === 'Tab' && !ev.shiftKey) {
      const draft = this.mirrorEl?.value ?? '';
      const caret = this.mirrorEl?.selectionStart ?? draft.length;
      if (this.shouldSuppressImplicitAutocompleteTab(draft, caret)) {
        this.hideAutocomplete();
        return false;
      }
      ev.preventDefault?.();
      const chosen = this.acEntries[this.acSelectedIndex];
      if (chosen) this.acceptAutocompleteEntry(chosen);
      return true;
    }
    return false;
  }

  private acceptAutocompleteEntry(entry: FunctionAutocompleteEntry): void {
    const fromFormulaBar = this.shadowRoot?.activeElement === this.formulaInputEl;
    const activeInput = fromFormulaBar ? this.formulaInputEl : (this.mirrorEl ?? this.formulaInputEl);
    if (!activeInput) return;
    const caret = activeInput.selectionStart ?? activeInput.value.length;
    const extracted = extractFormulaFunctionPrefix(activeInput.value, caret);
    if (!extracted) return;

    const tail = activeInput.value.slice(caret);
    const existingOpenParen = /^\s*\(/.exec(tail);
    const inserted = existingOpenParen ? entry.name : `${entry.name}(`;
    const nextText =
      activeInput.value.slice(0, extracted.tokenStart) + inserted + tail;
    const nextPos =
      extracted.tokenStart +
      inserted.length +
      (existingOpenParen ? existingOpenParen[0].length : 0);

    if (fromFormulaBar && this.formulaInputEl) {
      this.formulaInputEl.value = nextText;
      this.formulaInputEl.setSelectionRange(nextPos, nextPos);
      this.inputController?.setDraftFromFormulaBar(nextText, nextPos);
    } else {
      if (this.formulaInputEl) {
        this.formulaInputEl.value = nextText;
      }
      this.inputController?.applyInlineEditText(nextText, nextPos);
    }
    this.hideAutocomplete();
    this.refreshFormulaAssist(nextText, nextPos, true);
  }

  /** Renders live parameter hint tooltip & colored reference highlights/chips with DOM/overlay key diffing. */
  private refreshFormulaAssist(formulaText: string, caretPos: number, isEditing: boolean): void {
    if (!isEditing || !formulaText.trimStart().startsWith('=')) {
      this.clearFormulaAssist();
      return;
    }

    // 1. Colored Reference Highlights (Canvas overlay — zero grid cache bust!) + Floating Ref Chips
    const refs = parseFormulaReferences(formulaText);
    const originSheetIdx =
      this.inputController?.currentEditSheetIndex ?? this.backend.getActiveSheetIndex();
    const viewedSheetIdx = this.backend.getActiveSheetIndex();
    const sheets = this.backend.listSheets();
    const themeMode = this.controller.effectiveThemeMode;

    const highlights: FormulaRefHighlight[] = [];
    for (const tok of refs) {
      const targetSheetIdx =
        tok.sheetName === null
          ? originSheetIdx
          : sheets.findIndex((s) => s.name.toLowerCase() === tok.sheetName!.toLowerCase());
      if (targetSheetIdx < 0) continue;
      const touchesCaret = caretPos >= tok.start && caretPos <= tok.end;
      highlights.push({
        sheetIdx: targetSheetIdx,
        range: tok.range,
        colorIndex: tok.colorIndex,
        active: touchesCaret,
      });
    }
    let highlightsKey = `${viewedSheetIdx}|`;
    for (const h of highlights) {
      highlightsKey += `${h.sheetIdx}:${h.range.startRow}:${h.range.startCol}:${h.range.endRow}:${h.range.endCol}:${h.colorIndex}:${h.active ? 1 : 0};`;
    }
    if (highlightsKey !== this.lastFormulaHighlightsKey) {
      this.lastFormulaHighlightsKey = highlightsKey;
      this.renderer?.setFormulaRefHighlights(highlights);
    }

    let refsBarChanged = false;
    if (this.formulaRefsBarEl) {
      if (refs.length === 0) {
        if (this.lastFormulaRefsBarKey !== '' || !this.formulaRefsBarEl.hidden) {
          this.lastFormulaRefsBarKey = '';
          this.formulaRefsBarEl.hidden = true;
          setChildren(this.formulaRefsBarEl);
          refsBarChanged = true;
        }
      } else {
        const seenTexts = new Set<string>();
        const uniqueRefs: FormulaRefToken[] = [];
        for (const r of refs) {
          if (seenTexts.has(r.text)) continue;
          seenTexts.add(r.text);
          uniqueRefs.push(r);
        }
        const visibleRefs = uniqueRefs.slice(0, 12);
        let refsBarKey = `${themeMode}|`;
        for (const tok of visibleRefs) {
          refsBarKey += `${tok.text}:${tok.start}:${tok.end}:${tok.colorIndex}|`;
        }
        if (refsBarKey !== this.lastFormulaRefsBarKey || this.formulaRefsBarEl.hidden) {
          this.lastFormulaRefsBarKey = refsBarKey;
          setChildren(this.formulaRefsBarEl);
          for (const tok of visibleRefs) {
            const color = getFormulaRefColor(tok.colorIndex, themeMode);
            const chip = document.createElement('button');
            chip.type = 'button';
            chip.className = 'rs-formula-ref-chip';
            chip.style.borderColor = color.stroke;
            chip.title = tok.text;
            chip.setAttribute('aria-label', tok.text);
            const dot = document.createElement('span');
            dot.className = 'rs-formula-ref-dot';
            dot.style.background = color.stroke;
            const label = document.createElement('span');
            label.textContent = tok.text;
            chip.append(dot, label);
            chip.addEventListener('mousedown', (e) => {
              e.preventDefault();
              if (this.formulaInputEl) {
                this.formulaInputEl.focus({ preventScroll: true });
                this.formulaInputEl.setSelectionRange(tok.start, tok.end);
                this.refreshFormulaAssist(this.formulaInputEl.value, tok.end, true);
              }
            });
            this.formulaRefsBarEl.append(chip);
          }
          this.formulaRefsBarEl.hidden = false;
          refsBarChanged = true;
        }
      }
    }

    // 2. Live parameter hint tooltip (shown when autocomplete dropdown is hidden, anchored below ref chips)
    let hintChanged = false;
    if (this.paramHintEl) {
      const hint =
        !this.autocompleteEl || this.autocompleteEl.hidden
          ? this.controller.getFormulaParameterHint(formulaText, caretPos)
          : null;
      const hintKey = hint
        ? `${hint.name}|${hint.activeParamIndex}|${hint.summary}|${hint.params.join(',')}`
        : '';
      if (hintKey !== this.lastParamHintKey) {
        this.lastParamHintKey = hintKey;
        hintChanged = true;
        if (hint) {
          this.renderParamHint(hint);
          this.paramHintEl.hidden = false;
        } else {
          this.paramHintEl.hidden = true;
          setChildren(this.paramHintEl);
        }
      }
    }

    this.syncRefsBarRoom();
    if (refsBarChanged || hintChanged) {
      this.positionFormulaPopups();
    }
  }

  private get paramHintFolded(): boolean {
    return this.paramHintFoldChosen ?? this.hasPhoneRoom(this.rootEl?.getBoundingClientRect?.().width || 1280);
  }

  /** The syntax with the argument being typed, then a line for each argument that says what to enter. */
  private renderParamHint(hint: FormulaParameterHint): void {
    const box = this.paramHintEl;
    if (!box) return;
    const host = this.featureHost();
    const piece = (tag: string, className: string, text = ''): HTMLElement => {
      const el = document.createElement(tag);
      el.className = className;
      el.textContent = text;
      return el;
    };

    const sigEl = piece('div', 'rs-param-sig');
    const separator = `${getNumberCulture(this.controller.locale).listSep} `;
    sigEl.append(`${hint.name}(`);
    hint.params.forEach((param, idx) => {
      const part = piece('span', 'rs-param-part');
      part.append(
        idx === hint.activeParamIndex ? piece('span', 'rs-param-active', param) : param,
        idx === hint.repeatsAfter ? `${separator}…` : '',
        idx === hint.params.length - 1 ? ')' : separator,
      );
      sigEl.append(part);
    });
    if (hint.params.length === 0) sigEl.append(')');

    const extras = loadedExtras();
    const translated = getLoadedLocalePack(this.controller.locale)?.functions?.params;
    const textDirection = getLocaleMetadata(this.controller.locale).rtl ? 'rtl' : 'ltr';
    const listEl = piece('dl', 'rs-param-list');
    hint.params.forEach((param, idx) => {
      const name = param.replace(/[[\]]/g, '');
      const text =
        hint.descriptions?.[name] ?? extras?.describeFormulaParam(hint.name, param, this.controller.locale, translated);
      if (!text) return;
      const nameEl = piece('dt', 'rs-param-row', name);
      const textEl = piece('dd', 'rs-param-row', text);
      textEl.dir = textDirection;
      if (param !== name) {
        textEl.append(' ', piece('span', 'rs-param-optional', host.say({ vi: 'Tùy chọn', en: 'Optional', zh: '可选' })));
      }
      if (idx === hint.activeParamIndex) {
        nameEl.setAttribute('data-active', 'true');
        textEl.setAttribute('data-active', 'true');
      }
      listEl.append(nameEl, textEl);
    });

    const foldBtn = piece('button', 'rs-param-fold') as HTMLButtonElement;
    foldBtn.type = 'button';
    foldBtn.innerHTML = renderIconSvg('chevron-up', { size: 14 });
    const syncFold = (): void => {
      foldBtn.setAttribute('aria-expanded', String(!this.paramHintFolded));
      foldBtn.title = this.paramHintFolded
        ? host.say({ vi: 'Hiển thị tất cả đối số', en: 'Show All Arguments', zh: '显示全部参数' })
        : host.say({ vi: 'Thu gọn đối số', en: 'Collapse Arguments', zh: '折叠参数' });
      foldBtn.setAttribute('aria-label', foldBtn.title);
    };
    syncFold();
    foldBtn.addEventListener('pointerdown', (e) => {
      // Neither drags the hint nor takes the focus from the formula.
      e.stopPropagation();
      e.preventDefault();
    });
    foldBtn.addEventListener('mousedown', (e) => e.preventDefault());
    foldBtn.addEventListener('click', () => {
      this.paramHintFoldChosen = !this.paramHintFolded;
      syncFold();
      this.positionFormulaPopups();
    });
    foldBtn.hidden = hint.params.length < 2;

    const headEl = piece('div', 'rs-param-head');
    headEl.append(sigEl, foldBtn);
    const summaryEl = piece('div', 'rs-param-desc', hint.summary);
    summaryEl.dir = textDirection;
    setChildren(box, headEl, summaryEl, listEl);

    if (!extras && !hint.descriptions) {
      const key = this.lastParamHintKey;
      void loadExtras().then(
        () => {
          if (key !== this.lastParamHintKey) return;
          this.renderParamHint(hint);
          this.positionFormulaPopups();
        },
        // Offline, the hint keeps the syntax and the summary.
        () => undefined,
      );
    }
  }

  private clearFormulaAssist(): void {
    this.paramHintDragOffset = null;
    if (
      this.lastParamHintKey === '' &&
      this.lastFormulaRefsBarKey === '' &&
      this.lastFormulaHighlightsKey === '' &&
      (this.paramHintEl?.hidden ?? true) &&
      (this.formulaRefsBarEl?.hidden ?? true)
    ) {
      return;
    }
    this.lastParamHintKey = '';
    this.lastFormulaRefsBarKey = '';
    this.lastFormulaHighlightsKey = '';
    if (this.paramHintEl) {
      this.paramHintEl.hidden = true;
      this.paramHintEl.style.top = '';
      this.paramHintEl.style.left = '';
      setChildren(this.paramHintEl);
    }
    if (this.autocompleteEl) {
      this.autocompleteEl.style.top = '';
      this.autocompleteEl.style.left = '';
    }
    if (this.formulaRefsBarEl) {
      this.formulaRefsBarEl.hidden = true;
      setChildren(this.formulaRefsBarEl);
    }
    this.renderer?.setFormulaRefHighlights([]);
  }

  /**
   * Writes both `text/html` and `text/plain` to the OS clipboard:
   * - On non-secure HTTP (`!window.isSecureContext`) or when `navigator.clipboard` is unavailable,
   *   runs the synchronous `execCommand('copy')` + capture `copy` listener fallback directly inside
   *   the active user gesture (works reliably inside both `iframe` and `ShadowRoot`).
   * - On secure origins, tries `navigator.clipboard.write`/`writeText` first and falls back to
   *   `execCommand('copy')` if rejected.
   * - Never silently swallows failure: shows a clear localized error toast if both paths fail.
   */
  private writeClipboardPayload(payload: ClipboardSerializedPayload): void {
    const doc = this.ownerDocument ?? (typeof document !== 'undefined' ? document : null);
    const win = doc?.defaultView ?? (typeof window !== 'undefined' ? window : undefined);
    const nav = typeof navigator !== 'undefined' ? navigator : undefined;
    const isSecure = win ? win.isSecureContext !== false : true;
    const clip = nav?.clipboard;
    const hasAsyncWrite =
      isSecure &&
      Boolean(clip && (typeof clip.write === 'function' || typeof clip.writeText === 'function'));

    if (!hasAsyncWrite) {
      const ok = this.writeClipboardViaExecCommand(payload);
      if (!ok) {
        this.showNotice(this.controller.messages.copyFailed, 'error');
      }
      return;
    }

    const fallbackOrNotify = (): void => {
      const ok = this.writeClipboardViaExecCommand(payload);
      if (ok) return;
      if (isSecure && clip && typeof clip.writeText === 'function') {
        void Promise.resolve(clip.writeText(payload.plainText)).catch(() => {
          this.showNotice(this.controller.messages.copyFailed, 'error');
        });
        return;
      }
      this.showNotice(this.controller.messages.copyFailed, 'error');
    };

    try {
      if (typeof ClipboardItem !== 'undefined' && typeof clip!.write === 'function') {
        const item = new ClipboardItem({
          'text/html': new Blob([payload.html], { type: 'text/html' }),
          'text/plain': new Blob([payload.plainText], { type: 'text/plain' }),
        });
        void Promise.resolve(clip!.write([item])).catch(() => fallbackOrNotify());
      } else {
        // When `ClipboardItem` is unavailable, prefer synchronous `execCommand('copy')` so BOTH
        // `text/html` and `text/plain` reach the OS clipboard, falling back to `writeText` if needed.
        fallbackOrNotify();
      }
    } catch {
      fallbackOrNotify();
    }
  }

  /**
   * Synchronous user-gesture fallback for HTTP / iframe / ShadowRoot copy:
   * temporarily attaches an offscreen `<textarea>` to `document.body` (outside ShadowRoot so
   * Chromium selection/focus inside Shadow DOM never blocks `execCommand('copy')`), intercepts
   * the synchronous `copy` event in capture phase to write BOTH `text/html` and `text/plain`,
   * removes the node, and restores focus to `this.mirrorEl`.
   */
  private writeClipboardViaExecCommand(payload: {
    readonly html?: string;
    readonly plainText: string;
  }): boolean {
    const doc = this.ownerDocument ?? (typeof document !== 'undefined' ? document : null);
    if (!doc || typeof doc.execCommand !== 'function') return false;
    const mountTarget = doc.body ?? doc.documentElement;
    if (!mountTarget) return false;

    const temp = doc.createElement('textarea');
    // Chromium skips firing the `copy` event when a textarea selection is empty; keep at least
    // one character selected while `onFallbackCopy` writes the exact `html` and `plainText`.
    temp.value = payload.plainText.length > 0 ? payload.plainText : ' ';
    temp.setAttribute('aria-hidden', 'true');
    temp.tabIndex = -1;
    temp.style.position = 'fixed';
    temp.style.left = '-9999px';
    temp.style.top = '0';
    temp.style.width = '1px';
    temp.style.height = '1px';
    temp.style.opacity = '0';
    temp.style.pointerEvents = 'none';

    const onFallbackCopy = (ev: ClipboardEvent): void => {
      if (!ev.clipboardData) return;
      ev.preventDefault();
      ev.stopImmediatePropagation?.();
      if (payload.html !== undefined) {
        ev.clipboardData.setData('text/html', payload.html);
      }
      ev.clipboardData.setData('text/plain', payload.plainText);
    };

    this.handlingFallbackCopy = true;
    doc.addEventListener('copy', onFallbackCopy as EventListener, { capture: true });
    mountTarget.appendChild(temp);
    let ok = false;
    try {
      temp.focus?.({ preventScroll: true });
      temp.select?.();
      temp.setSelectionRange?.(0, temp.value.length);
      ok = Boolean(doc.execCommand('copy'));
    } catch {
      ok = false;
    } finally {
      doc.removeEventListener('copy', onFallbackCopy as EventListener, { capture: true });
      temp.remove();
      this.handlingFallbackCopy = false;
      this.mirrorEl?.focus?.({ preventScroll: true });
    }
    return ok;
  }

  /** Copies plain text to clipboard with an HTTP/non-secure-context fallback (`execCommand('copy')`). */
  private async copyTextWithFallback(text: string): Promise<boolean> {
    const doc = this.ownerDocument ?? (typeof document !== 'undefined' ? document : null);
    const win = doc?.defaultView ?? (typeof window !== 'undefined' ? window : undefined);
    const isSecure = win ? win.isSecureContext !== false : true;
    if (isSecure && typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch {
        return this.writeClipboardViaExecCommand({ plainText: text });
      }
    }
    return this.writeClipboardViaExecCommand({ plainText: text });
  }

  private handleFormulaBarKeyDown(e: KeyboardEvent): void {
    if (!this.formulaInputEl) return;

    if (!this.autocompleteEl?.hidden && this.acEntries.length > 0) {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.hideAutocomplete();
        return;
      }
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        this.stepAutocomplete(e.key === 'ArrowDown' ? 1 : -1);
        return;
      }
      if (e.key === 'Tab' && !e.shiftKey) {
        const caret = this.formulaInputEl.selectionStart ?? this.formulaInputEl.value.length;
        if (!this.shouldSuppressImplicitAutocompleteTab(this.formulaInputEl.value, caret)) {
          e.preventDefault();
          const chosen = this.acEntries[this.acSelectedIndex];
          if (chosen) this.acceptAutocompleteEntry(chosen);
          return;
        }
        this.hideAutocomplete();
      }
    }

    if (
      (e.ctrlKey || e.metaKey) &&
      !e.altKey &&
      (e.code === 'Semicolon' || e.key === ';' || (e.shiftKey && e.key === ':'))
    ) {
      if (this.readOnly) return;
      e.preventDefault();
      const now = new Date();
      const stamp =
        e.shiftKey || e.key === ':'
          ? `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`
          : `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
      const pos = this.formulaInputEl.selectionStart ?? this.formulaInputEl.value.length;
      const end = this.formulaInputEl.selectionEnd ?? pos;
      const cur = this.formulaInputEl.value;
      const nextText = `${cur.slice(0, pos)}${stamp}${cur.slice(end)}`;
      const nextCaret = pos + stamp.length;
      this.formulaInputEl.value = nextText;
      this.formulaInputEl.setSelectionRange(nextCaret, nextCaret);
      this.inputController?.setDraftFromFormulaBar(nextText, nextCaret);
      this.refreshFormulaAssist(nextText, nextCaret, true);
      return;
    }

    if (e.key === 'F4' && !e.ctrlKey && !e.metaKey && !e.altKey) {
      if (this.readOnly) return;
      e.preventDefault();
      const res = toggleFormulaReferenceLock(
        this.formulaInputEl.value,
        this.formulaInputEl.selectionStart ?? 0,
        this.formulaInputEl.selectionEnd ?? 0,
      );
      if (res.changed) {
        this.formulaInputEl.value = res.text;
        this.formulaInputEl.setSelectionRange(res.selectionStart, res.selectionEnd);
        this.inputController?.setDraftFromFormulaBar(res.text, res.selectionEnd);
        this.refreshFormulaAssist(res.text, res.selectionEnd, true);
      }
      return;
    }

    if (e.key === 'Enter' && e.altKey && !e.ctrlKey && !e.metaKey) {
      if (this.readOnly) return;
      e.preventDefault();
      const pos = this.formulaInputEl.selectionStart ?? this.formulaInputEl.value.length;
      const end = this.formulaInputEl.selectionEnd ?? pos;
      const cur = this.formulaInputEl.value;
      const nextText = `${cur.slice(0, pos)}\n${cur.slice(end)}`;
      const nextCaret = pos + 1;
      this.formulaInputEl.value = nextText;
      this.formulaInputEl.setSelectionRange(nextCaret, nextCaret);
      const linesCount = Math.min(3, nextText.split('\n').length);
      this.formulaInputEl.style.height = `${Math.max(32, Math.min(76, 14 + linesCount * 19))}px`;
      this.inputController?.setDraftFromFormulaBar(nextText, nextCaret, true);
      this.refreshFormulaAssist(nextText, nextCaret, true);
      this.positionFormulaPopups();
      return;
    }

    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey) {
      e.preventDefault();
      this.hideAutocomplete();
      this.inputController?.setDraftFromFormulaBar(this.formulaInputEl.value);
      this.inputController?.commitEditToSelection(() => {
        this.mirrorEl?.focus({ preventScroll: true });
      });
      if (!this.inputController?.isEditing) {
        this.mirrorEl?.focus({ preventScroll: true });
      }
      return;
    }

    if (e.key === 'Enter' && !e.altKey && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      const dr = e.shiftKey ? -1 : 1;
      this.hideAutocomplete();
      this.inputController?.setDraftFromFormulaBar(this.formulaInputEl.value);
      this.afterEdit(() => {
        this.inputController?.moveByTabOrEnter(dr, 0);
        this.mirrorEl?.focus({ preventScroll: true });
      });
      return;
    }

    if (e.key === 'Tab' && !e.altKey && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      const dc = e.shiftKey ? -1 : 1;
      this.hideAutocomplete();
      this.inputController?.setDraftFromFormulaBar(this.formulaInputEl.value);
      this.afterEdit(() => {
        this.inputController?.moveByTabOrEnter(0, dc);
        this.mirrorEl?.focus({ preventScroll: true });
      });
      return;
    }

    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      this.hideAutocomplete();
      this.inputController?.cancelEdit();
      this.mirrorEl?.focus({ preventScroll: true });
      return;
    }

    if (this.inputController?.handleFormulaBarEditKey(e)) {
      return;
    }

    const wasEditing = this.inputController?.isEditing;
    if (this.inputController?.handleCommandKey(e) && wasEditing && !this.inputController.isEditing) {
      this.hideAutocomplete();
      this.mirrorEl?.focus({ preventScroll: true });
    }
  }

  /* --------------------------------------------------------------------------
   * Popups & Modals (Filter Popup 296px, Context Menu 32px/item, Print Preview, LAN Share)
   * -------------------------------------------------------------------------- */

  /** Whether the open dialog is picking a range on the grid, or docked beside it as an inspector. */
  private openDialogUsesGrid(): boolean {
    const scrim = this.overlayLayerEl?.querySelector<HTMLElement>('.rs-modal-scrim');
    return scrim?.dataset['refPicking'] === 'true' || scrim?.dataset['dock'] === 'right';
  }

  private notifySelectionListeners(): void {
    if (this.selectionListeners.size === 0 || this.selectionListenersQueued) return;
    const notify = (): void => {
      this.selectionListenersQueued = false;
      for (const listener of this.selectionListeners) listener();
    };
    this.selectionListenersQueued = true;
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(notify);
    else notify();
  }

  private closeFloatingMenus(restoreFocus = false): void {
    this.selectionListeners.clear();
    const cancelWarning = this.activeSaveWarningCancel;
    this.activeSaveWarningCancel = null;
    cancelWarning?.();
    this.lastFocusedRefEditInput = null;
    if (!this.inputController?.isEditing) {
      this.renderer?.setFormulaRefHighlights([]);
    }
    if (this.overlayLayerEl) {
      this.overlayLayerEl.innerHTML = '';
    }
    if (this.lastPopupTrigger?.getAttribute('aria-expanded') === 'true') {
      this.lastPopupTrigger.setAttribute('aria-expanded', 'false');
    }
    this.lastPopupTrigger = null;
    if (restoreFocus) {
      if (
        this.inputController?.isEditing &&
        this.formulaInputEl &&
        this.shadowRoot?.activeElement === this.formulaInputEl
      ) {
        this.formulaInputEl.focus({ preventScroll: true });
      } else {
        this.mirrorEl?.focus({ preventScroll: true });
      }
    }
  }

  private attachMenuKeyboardNav(menuEl: HTMLElement): void {
    menuEl.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.closeFloatingMenus(false);
        this.mirrorEl?.focus({ preventScroll: true });
        return;
      }
      if (
        e.key !== 'ArrowDown' &&
        e.key !== 'ArrowUp' &&
        e.key !== 'Home' &&
        e.key !== 'End'
      ) {
        return;
      }
      const items = Array.from(
        menuEl.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'),
      );
      if (items.length === 0) return;
      e.preventDefault();
      const active = this.shadowRoot?.activeElement as HTMLButtonElement | null;
      const curIdx = active ? items.indexOf(active) : -1;

      let nextIdx = 0;
      if (e.key === 'Home') {
        nextIdx = 0;
      } else if (e.key === 'End') {
        nextIdx = items.length - 1;
      } else if (e.key === 'ArrowDown') {
        nextIdx = curIdx < 0 ? 0 : (curIdx + 1) % items.length;
      } else {
        nextIdx = curIdx <= 0 ? items.length - 1 : curIdx - 1;
      }
      items[nextIdx]?.focus({ preventScroll: true });
    });
  }

  private trapFocusOnTab(container: HTMLElement, e: KeyboardEvent): void {
    if (e.key !== 'Tab') return;
    const stops = Array.from(
      container.querySelectorAll<HTMLElement>(
        'button, input, select, textarea, summary, [tabindex]:not([tabindex="-1"])',
      ),
    ).filter(
      (el) =>
        !(el as HTMLButtonElement).disabled &&
        !el.hidden &&
        el.offsetParent !== null,
    );
    if (stops.length === 0) return;
    const active = (this.shadowRoot?.activeElement ?? e.target) as HTMLElement | null;
    const first = stops[0]!;
    const last = stops[stops.length - 1]!;
    if (e.shiftKey) {
      if (active === first || active === container || !active || !container.contains(active)) {
        e.preventDefault();
        last.focus({ preventScroll: true });
      }
    } else if (active === last || !active || !container.contains(active)) {
      e.preventDefault();
      first.focus({ preventScroll: true });
    }
  }

  private showFilterPopup(col: number, rootXPx: number, rootYPx: number): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    const msg = this.controller.messages;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const allValues = this.backend.getColumnDistinctValues(sheetIdx, col);
    const shownBefore = allValues.filter((v) => v.selected).map((v) => v.displayText);
    const selectedSet = new Set(shownBefore);
    let currentFiltered = allValues;

    const popup = document.createElement('div');
    popup.className = 'rs-filter-popup';
    popup.tabIndex = -1;
    popup.setAttribute('role', 'dialog');
    popup.setAttribute('aria-modal', 'true');
    popup.setAttribute('aria-label', msg.filterDialogLabel);
    const maxLeft = Math.max(8, this.rootEl.clientWidth - 304);
    popup.style.left = `${Math.max(8, Math.min(maxLeft, rootXPx))}px`;

    // Top Sort & Clear Actions (32px items)
    const top = document.createElement('div');
    top.className = 'rs-filter-top';

    const addAction = (icon: IconName, label: string, fn: () => void, current = ''): void => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-menu-item';
      btn.innerHTML = `<span class="rs-menu-item-left">${renderIconSvg(icon, { size: 16 })}<span>${escapeHtml(label)}</span></span>`;
      if (current) {
        const state = document.createElement('span');
        state.className = 'rs-menu-shortcut rs-filter-current';
        state.textContent = state.title = current;
        btn.append(state);
      }
      btn.addEventListener('click', fn);
      top.appendChild(btn);
    };

    addAction('sort-asc', msg.sortAsc, () => {
      this.edit((b) => b.sortColumn(sheetIdx, col, 'asc'));
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    addAction('sort-desc', msg.sortDesc, () => {
      this.edit((b) => b.sortColumn(sheetIdx, col, 'desc'));
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    addAction('x', msg.clearFilter, () => {
      this.edit((b) => b.applyColumnFilter(sheetIdx, col, null));
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    const host = this.featureHost();
    const condition = conditionEntry(host, col);
    if (condition) {
      addAction(
        'filter',
        condition.label,
        () => {
          this.closeFloatingMenus();
          openCondition(host, col);
        },
        condition.current,
      );
    }

    const colorOptions = this.backend.getColumnColors?.(sheetIdx, col) ?? null;
    const hasColorFilterUi =
      Boolean(this.backend.setFilterColor) &&
      colorOptions !== null &&
      (colorOptions.fills.length > 0 || colorOptions.fonts.length > 0 || colorOptions.active !== null);
    let colorPanel: HTMLDivElement | null = null;
    const clampPopupTop = (): void => {
      if (!this.rootEl) return;
      const spaceBelow = this.rootEl.clientHeight - rootYPx - 8;
      if (spaceBelow >= 200) {
        popup.style.maxHeight = `${spaceBelow}px`;
        popup.style.top = `${Math.max(8, rootYPx)}px`;
        return;
      }
      const maxTop = this.rootEl.clientHeight - popup.offsetHeight - 8;
      popup.style.top = `${Math.max(8, Math.min(maxTop, rootYPx))}px`;
    };

    if (hasColorFilterUi && colorOptions) {
      const activeColor = colorOptions.active;
      const isColorActive = (cellColor: boolean, color: string | null): boolean =>
        activeColor !== null &&
        activeColor.cellColor === cellColor &&
        (activeColor.color?.toUpperCase() ?? null) === (color?.toUpperCase() ?? null);

      const toggleBtn = document.createElement('button');
      toggleBtn.type = 'button';
      toggleBtn.className = 'rs-menu-item rs-filter-color-toggle';
      toggleBtn.setAttribute('aria-expanded', activeColor ? 'true' : 'false');

      const leftSpan = document.createElement('span');
      leftSpan.className = 'rs-menu-item-left';
      leftSpan.innerHTML = `${renderIconSvg('fill-color', { size: 16 })}<span>${escapeHtml(msg.filterByColor)}</span>`;

      const rightSpan = document.createElement('span');
      rightSpan.className = 'rs-filter-color-right';
      if (activeColor) {
        const dot = document.createElement('span');
        dot.className = 'rs-filter-color-dot';
        if (activeColor.cellColor) {
          if (activeColor.color) {
            dot.style.background = activeColor.color;
          } else {
            dot.className = 'rs-filter-color-none-icon';
          }
        } else {
          dot.textContent = 'A';
          if (activeColor.color) {
            dot.style.color = activeColor.color;
            dot.style.background =
              relativeLuminance(activeColor.color) > 0.5 ? '#2B2724' : '#FFFFFF';
          }
        }
        rightSpan.appendChild(dot);
      }
      const chevron = document.createElement('span');
      chevron.innerHTML = renderIconSvg('chevron-down', { size: 14 });
      rightSpan.appendChild(chevron);
      toggleBtn.append(leftSpan, rightSpan);

      colorPanel = document.createElement('div');
      colorPanel.className = 'rs-filter-color-panel';
      colorPanel.hidden = activeColor === null;

      const applyColor = (cellColor: boolean, color: string | null): void => {
        this.edit((b) => b.setFilterColor?.(sheetIdx, col, cellColor, color));
        this.closeFloatingMenus(true);
        this.renderer?.invalidate();
      };

      const fillColors = [...colorOptions.fills];
      if (
        activeColor?.cellColor &&
        activeColor.color &&
        !fillColors.some((c) => c.toUpperCase() === activeColor.color!.toUpperCase())
      ) {
        fillColors.unshift(activeColor.color);
      }
      const showFillSection = fillColors.length > 0 || activeColor?.cellColor === true;
      if (showFillSection) {
        const sec = document.createElement('div');
        sec.className = 'rs-filter-color-section';
        const heading = document.createElement('div');
        heading.className = 'rs-filter-color-heading';
        heading.textContent = msg.filterByFillColor;
        sec.appendChild(heading);

        if (fillColors.length > 0) {
          const chips = document.createElement('div');
          chips.className = 'rs-filter-color-chips';
          for (const hex of fillColors) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'rs-filter-color-chip';
            btn.dataset['filterColorKind'] = 'fill';
            btn.dataset['filterColor'] = hex.toUpperCase();
            btn.style.background = hex;
            const selected = isColorActive(true, hex);
            btn.setAttribute('aria-pressed', selected ? 'true' : 'false');
            btn.title = `${msg.filterByFillColor}: ${hex}`;
            btn.setAttribute('aria-label', `${msg.filterByFillColor}: ${hex}`);
            if (selected) {
              btn.style.color = relativeLuminance(hex) > 0.45 ? '#22252A' : '#FFFFFF';
              btn.innerHTML = renderIconSvg('check', { size: 14, strokeWidth: 2.2 });
            }
            btn.addEventListener('click', () => applyColor(true, hex));
            chips.appendChild(btn);
          }
          sec.appendChild(chips);
        }

        if (colorOptions.hasNoFill || isColorActive(true, null)) {
          const noFillBtn = document.createElement('button');
          noFillBtn.type = 'button';
          noFillBtn.className = 'rs-filter-color-text-btn';
          noFillBtn.dataset['filterColorKind'] = 'fill';
          noFillBtn.dataset['filterColor'] = 'none';
          const selected = isColorActive(true, null);
          noFillBtn.setAttribute('aria-pressed', selected ? 'true' : 'false');
          noFillBtn.innerHTML =
            `<span class="rs-menu-item-left"><span class="rs-filter-color-none-icon" aria-hidden="true"></span><span>${escapeHtml(msg.filterNoFill)}</span></span>` +
            (selected ? renderIconSvg('check', { size: 14, strokeWidth: 2 }) : '');
          noFillBtn.addEventListener('click', () => applyColor(true, null));
          sec.appendChild(noFillBtn);
        }
        colorPanel.appendChild(sec);
      }

      const fontColors = [...colorOptions.fonts];
      if (
        activeColor &&
        !activeColor.cellColor &&
        activeColor.color &&
        !fontColors.some((c) => c.toUpperCase() === activeColor.color!.toUpperCase())
      ) {
        fontColors.unshift(activeColor.color);
      }
      const showFontSection = fontColors.length > 0 || activeColor?.cellColor === false;
      if (showFontSection) {
        const sec = document.createElement('div');
        sec.className = 'rs-filter-color-section';
        const heading = document.createElement('div');
        heading.className = 'rs-filter-color-heading';
        heading.textContent = msg.filterByFontColor;
        sec.appendChild(heading);

        if (fontColors.length > 0) {
          const chips = document.createElement('div');
          chips.className = 'rs-filter-color-chips';
          for (const hex of fontColors) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'rs-filter-color-chip';
            btn.dataset['filterColorKind'] = 'font';
            btn.dataset['filterColor'] = hex.toUpperCase();
            btn.style.color = hex;
            btn.style.background = relativeLuminance(hex) > 0.5 ? '#2B2724' : '#FFFFFF';
            const selected = isColorActive(false, hex);
            btn.setAttribute('aria-pressed', selected ? 'true' : 'false');
            btn.title = `${msg.filterByFontColor}: ${hex}`;
            btn.setAttribute('aria-label', `${msg.filterByFontColor}: ${hex}`);
            btn.innerHTML = selected
              ? `<span>A</span>${renderIconSvg('check', { size: 11, strokeWidth: 2.2 })}`
              : 'A';
            btn.addEventListener('click', () => applyColor(false, hex));
            chips.appendChild(btn);
          }
          sec.appendChild(chips);
        }

        if (colorOptions.hasAutoFont || isColorActive(false, null)) {
          const autoFontBtn = document.createElement('button');
          autoFontBtn.type = 'button';
          autoFontBtn.className = 'rs-filter-color-text-btn';
          autoFontBtn.dataset['filterColorKind'] = 'font';
          autoFontBtn.dataset['filterColor'] = 'auto';
          const selected = isColorActive(false, null);
          autoFontBtn.setAttribute('aria-pressed', selected ? 'true' : 'false');
          autoFontBtn.innerHTML =
            `<span class="rs-menu-item-left"><span class="rs-filter-color-dot" aria-hidden="true">A</span><span>${escapeHtml(msg.filterAutoFont)}</span></span>` +
            (selected ? renderIconSvg('check', { size: 14, strokeWidth: 2 }) : '');
          autoFontBtn.addEventListener('click', () => applyColor(false, null));
          sec.appendChild(autoFontBtn);
        }
        colorPanel.appendChild(sec);
      }

      toggleBtn.addEventListener('click', () => {
        if (!colorPanel) return;
        colorPanel.hidden = !colorPanel.hidden;
        toggleBtn.setAttribute('aria-expanded', colorPanel.hidden ? 'false' : 'true');
        clampPopupTop();
      });

      top.append(toggleBtn, colorPanel);
    }
    const iconPanel = iconFilterPanel(host, col, () => this.closeFloatingMenus(true));
    if (iconPanel) top.append(iconPanel);
    popup.appendChild(top);

    // Search input (32px rounded 6px + 20x20 clear button)
    const searchWrap = document.createElement('div');
    searchWrap.className = 'rs-filter-search-wrap';
    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.className = 'rs-input rs-filter-search';
    searchInput.placeholder = msg.filterSearchPlaceholder;
    searchInput.setAttribute('aria-label', msg.filterSearchPlaceholder);

    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.className = 'rs-btn rs-filter-clear-btn';
    clearBtn.title = msg.clearFilterSearch;
    clearBtn.setAttribute('aria-label', msg.clearFilterSearch);
    clearBtn.innerHTML = renderIconSvg('x', { size: 13 });
    clearBtn.hidden = true;
    clearBtn.addEventListener('click', () => {
      searchInput.value = '';
      clearBtn.hidden = true;
      addCurrentRow.hidden = true;
      addCurrentCb.checked = false;
      renderChecklist('');
      searchInput.focus();
    });
    searchWrap.append(searchInput, clearBtn);
    popup.appendChild(searchWrap);

    // Excel "Add current selection to filter" toggle (visible when search query is non-empty)
    const addCurrentRow = document.createElement('label');
    addCurrentRow.className = 'rs-filter-row rs-filter-add-current';
    addCurrentRow.hidden = true;
    const addCurrentLeft = document.createElement('span');
    addCurrentLeft.className = 'rs-filter-row-left';
    const addCurrentCb = document.createElement('input');
    addCurrentCb.type = 'checkbox';
    addCurrentCb.className = 'rs-filter-checkbox';
    const addCurrentTxt = document.createElement('span');
    addCurrentTxt.textContent = msg.filterAddCurrentSelection;
    addCurrentLeft.append(addCurrentCb, addCurrentTxt);
    addCurrentRow.appendChild(addCurrentLeft);
    popup.appendChild(addCurrentRow);

    const truncatedNote = document.createElement('div');
    truncatedNote.className = 'rs-filter-truncated';
    truncatedNote.setAttribute('role', 'status');
    truncatedNote.hidden = true;
    popup.appendChild(truncatedNote);

    // Virtualized Checklist (28px rows, renders ~20 visible rows for 10,000+ distinct values without 250 cap!)
    const FILTER_ROW_H = 28;
    const FILTER_VIRTUAL_WINDOW = 20;
    const listEl = document.createElement('div');
    listEl.className = 'rs-filter-list';

    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'rs-btn rs-btn-primary';
    okBtn.textContent = msg.applyOk;

    let renderVisibleVirtualSlice = (_force = false): void => {};
    listEl.addEventListener('scroll', () => {
      renderVisibleVirtualSlice();
    });

    const renderChecklist = (filterQuery: string): void => {
      listEl.innerHTML = '';
      listEl.scrollTop = 0;
      const q = filterQuery.trim().toLowerCase();
      addCurrentRow.hidden = q.length === 0;
      const filtered = allValues.filter((entry) => {
        const label = entry.displayText || msg.blankValue;
        return q.length === 0 || label.toLowerCase().includes(q);
      });
      currentFiltered = filtered;
      okBtn.disabled = q.length > 0 && filtered.length === 0;
      truncatedNote.hidden = true;
      truncatedNote.textContent = '';

      if (filtered.length === 0) {
        renderVisibleVirtualSlice = (_force = false) => {};
        okBtn.disabled = true;
        const empty = document.createElement('div');
        empty.style.padding = '12px 4px';
        empty.style.color = 'var(--rs-text-muted)';
        empty.textContent = msg.noFilterMatch;
        listEl.appendChild(empty);
        return;
      }

      const allRow = document.createElement('label');
      allRow.className = 'rs-filter-row';
      const allCb = document.createElement('input');
      allCb.type = 'checkbox';
      allCb.className = 'rs-filter-checkbox';

      const topSpacer = document.createElement('div');
      topSpacer.setAttribute('aria-hidden', 'true');
      const sliceWrap = document.createElement('div');
      sliceWrap.style.display = 'contents';
      const bottomSpacer = document.createElement('div');
      bottomSpacer.setAttribute('aria-hidden', 'true');

      const syncSelectionControls = (): void => {
        let checkedCount = 0;
        for (const f of filtered) {
          if (selectedSet.has(f.displayText)) checkedCount += 1;
        }
        allCb.checked = filtered.length > 0 && checkedCount === filtered.length;
        allCb.indeterminate = checkedCount > 0 && checkedCount < filtered.length;
        okBtn.disabled = checkedCount === 0;
      };

      let lastStartIdx = -1;
      let lastEndIdx = -1;
      renderVisibleVirtualSlice = (force = false): void => {
        const scrollTop = Math.max(0, (listEl.scrollTop || 0) - FILTER_ROW_H);
        const startIdx = Math.max(
          0,
          Math.min(
            Math.max(0, filtered.length - FILTER_VIRTUAL_WINDOW),
            Math.floor(scrollTop / FILTER_ROW_H) - 2,
          ),
        );
        const endIdx = Math.min(filtered.length, startIdx + FILTER_VIRTUAL_WINDOW);
        if (!force && startIdx === lastStartIdx && endIdx === lastEndIdx) return;
        lastStartIdx = startIdx;
        lastEndIdx = endIdx;
        topSpacer.style.height = `${startIdx * FILTER_ROW_H}px`;
        bottomSpacer.style.height = `${Math.max(0, filtered.length - endIdx) * FILTER_ROW_H}px`;
        setChildren(sliceWrap);
        for (let i = startIdx; i < endIdx; i++) {
          const entry = filtered[i]!;
          const row = document.createElement('label');
          row.className = 'rs-filter-row';
          const cb = document.createElement('input');
          cb.type = 'checkbox';
          cb.className = 'rs-filter-checkbox';
          cb.checked = selectedSet.has(entry.displayText);
          cb.addEventListener('change', () => {
            if (cb.checked) selectedSet.add(entry.displayText);
            else selectedSet.delete(entry.displayText);
            syncSelectionControls();
          });

          const left = document.createElement('span');
          left.className = 'rs-filter-row-left';
          const txt = document.createElement('span');
          txt.textContent = entry.displayText || msg.blankValue;
          left.append(cb, txt);

          const countSpan = document.createElement('span');
          countSpan.className = 'rs-tabular-nums';
          countSpan.style.color = 'var(--rs-text-muted)';
          countSpan.textContent = String(entry.count);

          row.append(left, countSpan);
          sliceWrap.appendChild(row);
        }
      };

      allCb.addEventListener('change', () => {
        for (const f of filtered) {
          if (allCb.checked) selectedSet.add(f.displayText);
          else selectedSet.delete(f.displayText);
        }
        renderVisibleVirtualSlice(true);
        syncSelectionControls();
      });
      const allLeft = document.createElement('span');
      allLeft.className = 'rs-filter-row-left';
      const allTxt = document.createElement('span');
      allTxt.style.fontWeight = '600';
      allTxt.textContent = msg.selectAll;
      allLeft.append(allCb, allTxt);
      allRow.appendChild(allLeft);
      listEl.append(allRow, topSpacer, sliceWrap, bottomSpacer);

      renderVisibleVirtualSlice(true);
      syncSelectionControls();
    };

    searchInput.addEventListener('input', () => {
      clearBtn.hidden = searchInput.value.length === 0;
      renderChecklist(searchInput.value);
    });
    renderChecklist('');
    popup.appendChild(listEl);

    // Footer (12px pad, Cancel / OK 30px height, min-width 76px)
    const foot = document.createElement('div');
    foot.className = 'rs-filter-foot';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'rs-btn rs-btn-secondary';
    cancelBtn.textContent = msg.cancel;
    cancelBtn.addEventListener('click', () => this.closeFloatingMenus(true));

    const applyFilterSelection = (): void => {
      if (okBtn.disabled) return;
      const q = searchInput.value.trim();
      let effective: Set<string>;
      if (q.length > 0) {
        const checkedMatches = currentFiltered
          .filter((entry) => selectedSet.has(entry.displayText))
          .map((entry) => entry.displayText);
        effective = addCurrentCb.checked
          ? new Set([...shownBefore, ...checkedMatches])
          : new Set(checkedMatches);
      } else {
        effective = selectedSet;
      }
      // An untouched list keeps the condition that ticked it.
      const changed =
        effective.size !== shownBefore.length ||
        shownBefore.some((v) => !effective.has(v));
      if (changed) {
        const nextFilter = effective.size === allValues.length ? null : effective;
        this.edit((b) => b.applyColumnFilter(sheetIdx, col, nextFilter));
      }
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    };

    okBtn.addEventListener('click', applyFilterSelection);

    foot.append(cancelBtn, okBtn);
    popup.appendChild(foot);

    const resizeGrip = document.createElement('div');
    resizeGrip.className = 'rs-filter-resize-grip';
    resizeGrip.setAttribute('aria-hidden', 'true');
    resizeGrip.addEventListener('pointerdown', (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      const startX = e.clientX;
      const startY = e.clientY;
      const startW = popup.offsetWidth || 304;
      const startListH = listEl.offsetHeight || 224;
      const onMove = (me: PointerEvent): void => {
        const maxW = Math.min(520, (this.rootEl?.clientWidth ?? 540) - 16);
        const nextW = Math.max(268, Math.min(maxW, startW + (me.clientX - startX)));
        const nextListH = Math.max(112, Math.min(460, startListH + (me.clientY - startY)));
        popup.style.width = `${Math.round(nextW)}px`;
        listEl.style.maxHeight = `${Math.round(nextListH)}px`;
        renderVisibleVirtualSlice();
      };
      const onEnd = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onEnd);
        window.removeEventListener('pointercancel', onEnd);
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onEnd);
      window.addEventListener('pointercancel', onEnd);
    });
    popup.appendChild(resizeGrip);

    popup.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') {
        e.preventDefault();
        this.closeFloatingMenus(true);
        return;
      }
      if (e.key === 'Tab') {
        this.trapFocusOnTab(popup, e);
        return;
      }
      if (e.key === 'Enter') {
        const active = this.shadowRoot?.activeElement;
        if (
          active === searchInput ||
          (active as HTMLInputElement | null)?.type === 'checkbox'
        ) {
          e.preventDefault();
          applyFilterSelection();
          return;
        }
      }
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        const focusables = Array.from(
          popup.querySelectorAll<HTMLElement>(
            '.rs-filter-top button:not(:disabled), .rs-filter-search, .rs-filter-checkbox:not(:disabled), .rs-filter-foot button:not(:disabled)',
          ),
        ).filter((el) => !el.hidden && el.offsetParent !== null);
        if (focusables.length === 0) return;
        e.preventDefault();
        const active = this.shadowRoot?.activeElement as HTMLElement | null;
        const curIdx = active ? focusables.indexOf(active) : -1;
        const nextIdx =
          e.key === 'ArrowDown'
            ? curIdx < 0
              ? 0
              : (curIdx + 1) % focusables.length
            : curIdx <= 0
              ? focusables.length - 1
              : curIdx - 1;
        focusables[nextIdx]?.focus({ preventScroll: true });
      }
    });

    this.overlayLayerEl.appendChild(popup);
    clampPopupTop();
    searchInput.focus();
  }

  private showContextMenu(
    target: ContextMenuTarget,
    xPx: number,
    yPx: number,
    row: number,
    col: number,
  ): void {
    const msg = this.controller.messages;
    if (this.isViewerMode) {
      const viewerItems: MenuEntry[] = [
        {
          icon: 'copy',
          label: msg.copy,
          shortcut: 'Ctrl+C',
          run: () => this.inputController?.copySelection(false),
        },
        {
          icon: 'search',
          label: msg.findOnly,
          shortcut: 'Ctrl+F',
          run: () => this.showFindReplaceBar(false),
        },
      ];
      this.openMenu(viewerItems, { x: xPx, y: yPx });
      return;
    }

    const host = this.featureHost();
    const copyEntry: MenuItem = {
      icon: 'copy',
      label: msg.copy,
      shortcut: 'Ctrl+C',
      run: () => {
        this.inputController?.copySelection(false);
      },
    };
    const items: MenuEntry[] = [];

    if (this.readOnly) {
      items.push(copyEntry);
      const roFeatures = featuresFor({ context: target }, this.backend, true);
      for (const group of roFeatures) {
        const usable = group.map((f) => this.featureItem(f, host)).filter((it) => !it.disabled);
        if (usable.length > 0) items.push('separator', ...usable);
      }
    } else {
      items.push(...this.editMenuItems(target, this.backend.getActiveSheetIndex(), row, col, host, copyEntry));
      if (this.currentViewMode === 'page-break') items.unshift(...this.pageBreakEditItems(), 'separator');
    }

    const ctx = this.buildUiSlotContext();
    const pluginItems = this.plugins
      .getContextMenuItems(target)
      .filter((item) => item.isVisible?.(ctx) ?? true);
    if (pluginItems.length > 0) items.push('separator');
    for (const item of pluginItems) {
      items.push({
        icon: item.icon,
        label: item.label,
        shortcut: item.shortcut,
        danger: item.danger,
        disabled: item.isDisabled?.(ctx),
        run: () => {
          void Promise.resolve(
            this.plugins.executeContextMenuItem(item.id, this.buildUiSlotContext()),
          ).catch((err) => this.reportUiError('plugin', err, 'pluginActionError'));
        },
      });
    }
    this.openMenu(items, { x: xPx, y: yPx });
  }

  /** Opens a menu below a button, or at a point inside the grid's root. */
  private openMenu(items: readonly MenuEntry[], at: HTMLElement | { readonly x: number; readonly y: number }): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    const isAnchoredDropdown = !('x' in at);
    const menu = document.createElement('div');
    menu.className = isAnchoredDropdown ? 'rs-context-menu rs-menu-popup' : 'rs-context-menu';
    menu.setAttribute('role', 'menu');
    for (const item of items) {
      if (item === 'separator') {
        const line = document.createElement('div');
        line.className = 'rs-menu-sep';
        menu.append(line);
        continue;
      }
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-menu-item';
      btn.setAttribute('role', item.checked !== undefined ? 'menuitemcheckbox' : 'menuitem');
      if (item.checked !== undefined) {
        btn.setAttribute('aria-checked', item.checked ? 'true' : 'false');
      }
      btn.disabled = item.disabled ?? false;
      if (item.danger) btn.dataset['danger'] = 'true';
      const checkMark =
        item.checked !== undefined
          ? `<span class="rs-menu-check">${item.checked ? renderIconSvg('check', { size: 14, strokeWidth: 2 }) : ''}</span>`
          : '';
      btn.innerHTML =
        `<span class="rs-menu-item-left">${safeRenderIcon(item.icon, 16)}<span>${escapeHtml(item.label)}</span></span>` +
        `<span class="rs-menu-item-left">${item.shortcut ? `<span class="rs-menu-shortcut">${escapeHtml(shortcutText(item.shortcut))}</span>` : ''}${checkMark}</span>`;
      btn.addEventListener('mousedown', (e) => {
        if (this.inputController?.canPointModeAcceptReference()) {
          e.preventDefault();
        }
      });
      btn.addEventListener('click', () => {
        this.closeFloatingMenus();
        this.focusEditor();
        item.run();
        this.renderer?.invalidate();
      });
      menu.append(btn);
    }
    this.attachMenuKeyboardNav(menu);
    this.overlayLayerEl.append(menu);

    const root = this.rootEl.getBoundingClientRect();
    let point: { readonly x: number; readonly y: number };
    let top: number;
    if (!('x' in at)) {
      this.lastPopupTrigger = at;
      const anchor = at.getBoundingClientRect();
      point = { x: anchor.left - root.left, y: anchor.bottom - root.top + 4 };
      // Keep toolbar dropdowns neatly below their trigger button (scrolling cleanly before covering the footer).
      const spaceBelow = Math.max(120, this.rootEl.clientHeight - point.y - 40);
      const spaceAbove = Math.max(0, anchor.top - root.top - 12);
      if (spaceBelow >= 180 || spaceBelow >= spaceAbove) {
        menu.style.maxHeight = `${spaceBelow}px`;
        top = point.y;
      } else {
        const cap = Math.max(120, spaceAbove);
        menu.style.maxHeight = `${cap}px`;
        top = Math.max(8, anchor.top - root.top - Math.min(menu.offsetHeight, cap) - 4);
      }
    } else {
      point = at;
      const maxTop = this.rootEl.clientHeight - menu.offsetHeight - 8;
      top = Math.max(8, Math.min(maxTop, point.y));
    }
    if (menu.scrollHeight > menu.clientHeight) {
      // Cut through an item, which shows that the menu goes on.
      const items = Array.from(menu.querySelectorAll<HTMLElement>('.rs-menu-item'));
      const middles = items.map((item) => item.offsetTop + item.offsetHeight / 2);
      const cut = middles.filter((y) => y <= menu.clientHeight).at(-1);
      if (cut) menu.style.maxHeight = `${Math.round(cut)}px`;
    }
    const left = Math.max(8, Math.min(this.rootEl.clientWidth - menu.offsetWidth - 8, point.x));
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;
    // It opens out of the point or button it belongs to, also where the window's edge pushed it aside.
    menu.style.setProperty('--rs-origin', `${Math.round(point.x - left)}px ${Math.round(point.y - top)}px`);
    if (top < point.y) menu.style.setProperty('--rs-rise', '3px');
    if (!this.inputController?.canPointModeAcceptReference()) {
      if ('x' in at) {
        // Like Excel, a menu opened on the grid highlights nothing until an arrow key or the pointer picks.
        menu.tabIndex = -1;
        menu.style.outline = 'none';
        menu.focus({ preventScroll: true });
      } else {
        menu.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
      }
    }
  }

  private editMenuItems(
    target: ContextMenuTarget,
    sheetIdx: number,
    row: number,
    col: number,
    host: FeatureHost,
    copyEntry: MenuItem,
  ): MenuEntry[] {
    const msg = this.controller.messages;
    const item = (
      icon: IconName,
      label: string,
      run: () => void,
      shortcut?: string,
      danger?: boolean,
    ): MenuItem => ({
      icon,
      label,
      run,
      shortcut,
      danger,
    });
    const cutEntry = item(
      'cut',
      msg.cut,
      () => {
        this.inputController?.copySelection(true);
      },
      'Ctrl+X',
    );
    const pasteEntry = item('paste', msg.paste, () => void this.pasteFromMenu(), 'Ctrl+V');
    const clearContentsEntry = item(
      'delete',
      msg.clearContents,
      () => {
        const ranges = this.inputController?.editableRanges ?? [];
        this.edit((b) =>
          b.batch(() => ranges.forEach((r) => b.clearRangeContents(sheetIdx, r, Date.now()))),
        );
      },
      'Del',
      true,
    );

    const items: MenuEntry[] = [cutEntry, copyEntry, pasteEntry];
    const selected = this.inputController?.allSelectedRanges.at(-1);

    if (target === 'col-header' || target === 'row-header') {
      items.push('separator');
      if (target === 'col-header') {
        const first = selected?.startCol ?? col;
        const count = selected ? Math.abs(selected.endCol - selected.startCol) + 1 : 1;
        items.push(
          item('insert-col', msg.insertColLeft, () =>
            this.edit((b) => b.insertCols(sheetIdx, first, count, Date.now())),
          ),
          item(
            'delete',
            msg.deleteCol,
            () => this.edit((b) => b.deleteCols(sheetIdx, first, count, Date.now())),
            '',
            true,
          ),
          clearContentsEntry,
        );
      } else {
        const first = selected?.startRow ?? row;
        const count = selected ? Math.abs(selected.endRow - selected.startRow) + 1 : 1;
        items.push(
          item('insert-row', msg.insertRowAbove, () =>
            this.edit((b) => b.insertRows(sheetIdx, first, count, Date.now())),
          ),
          item(
            'delete',
            msg.deleteRow,
            () => this.deleteShownRows({ startRow: first, startCol: 0, endRow: first + count - 1, endCol: 0 }),
            '',
            true,
          ),
          clearContentsEntry,
        );
      }
      for (const group of featuresFor({ context: target }, this.backend, false)) {
        const usable = group.map((f) => this.featureItem(f, host)).filter((it) => !it.disabled);
        if (usable.length > 0) items.push('separator', ...usable);
      }
      return items;
    }

    // Excel standard Cell Context Menu order:
    // 1. Cut / Copy / Paste / Paste Values / Paste Special…
    items.push(
      item(
        'paste',
        host.say({ vi: 'Chỉ dán giá trị', en: 'Paste Values', zh: '仅粘贴值' }),
        () => void this.pasteFromMenu({ ...PASTE_ALL, what: 'values' }),
        'Ctrl+Shift+V',
      ),
    );
    const pasteSpecialFeature = featureById('paste-special');
    if (
      pasteSpecialFeature &&
      pasteSpecialFeature.isSupported?.(this.backend) !== false
    ) {
      const psItem = this.featureItem(pasteSpecialFeature, host);
      if (!psItem.disabled) items.push(psItem);
    }

    // 2. Insert / Delete / Clear Contents
    const rowFirst = selected ? Math.min(selected.startRow, selected.endRow) : row;
    const rowCount = selected ? Math.abs(selected.endRow - selected.startRow) + 1 : 1;
    const colFirst = selected ? Math.min(selected.startCol, selected.endCol) : col;
    const colCount = selected ? Math.abs(selected.endCol - selected.startCol) + 1 : 1;
    const { rows: rowCommands, cols: colCommands } = this.axisCommands;
    items.push('separator');
    if (rowCommands) {
      items.push(
        item('insert-row', msg.insertRowAbove, () =>
          this.edit((b) => b.insertRows(sheetIdx, rowFirst, rowCount, Date.now())),
        ),
      );
    }
    if (colCommands) {
      items.push(
        item('insert-col', msg.insertColLeft, () =>
          this.edit((b) => b.insertCols(sheetIdx, colFirst, colCount, Date.now())),
        ),
      );
    }
    if (rowCommands) {
      items.push(
        item(
          'delete',
          msg.deleteRow,
          () => this.deleteShownRows({ startRow: rowFirst, startCol: 0, endRow: rowFirst + rowCount - 1, endCol: 0 }),
          '',
          true,
        ),
      );
    }
    if (colCommands) {
      items.push(
        item(
          'delete',
          msg.deleteCol,
          () => this.edit((b) => b.deleteCols(sheetIdx, colFirst, colCount, Date.now())),
          '',
          true,
        ),
      );
    }
    items.push(clearContentsEntry);

    // 3. Filter & Sort
    items.push(
      'separator',
      item('filter', msg.filter, () => this.toggleAutoFilter()),
      item('sort-asc', msg.sortAsc, () => quickSort(host, false)),
      item('sort-desc', msg.sortDesc, () => quickSort(host, true)),
    );

    // 4. Notes & Hyperlinks
    for (const group of featuresFor({ context: 'cell' }, this.backend, false)) {
      const usable = group
        .filter((f) => f.id !== 'paste-special')
        .map((f) => this.featureItem(f, host))
        .filter((it) => !it.disabled);
      if (usable.length > 0) items.push('separator', ...usable);
    }

    // 5. Merge / Checkbox / Format Cells… (Ctrl+1)
    items.push(
      'separator',
      item('merge', msg.mergeCells, () => this.toggleMergeSelection()),
      item('check', msg.toggleCheckbox, () => this.toggleStyleBool('checkbox')),
      item(
        'sparkles',
        host.say({ vi: 'Định dạng ô…', en: 'Format Cells…', zh: '设置单元格格式…' }),
        () => this.openFormatCellsDialog(),
        'Ctrl+1',
      ),
    );
    return items;
  }

  /** Reads system clipboard where permitted, falling back seamlessly to internal copy payload on LAN HTTP. */
  private async pasteFromMenu(options = PASTE_ALL): Promise<boolean> {
    if (this.readOnly) return false;
    const own = this.inputController?.lastInternalClipboard;
    let content: { html?: string; plainText?: string } | null = null;
    let clipboardBlocked = false;

    const doc = this.ownerDocument ?? (typeof document !== 'undefined' ? document : null);
    const win = doc?.defaultView ?? (typeof window !== 'undefined' ? window : undefined);
    const isSecure = win ? win.isSecureContext !== false : true;
    const clip = typeof navigator !== 'undefined' ? navigator.clipboard : undefined;

    if (isSecure && clip && typeof clip.read === 'function') {
      try {
        const [item] = await clip.read();
        const read = async (type: string): Promise<string> =>
          item?.types.includes(type) ? (await item.getType(type)).text() : '';
        content = { html: await read('text/html'), plainText: await read('text/plain') };
      } catch {
        clipboardBlocked = true;
      }
    } else if (isSecure && clip && typeof clip.readText === 'function') {
      try {
        const plainText = await clip.readText();
        content = { plainText };
      } catch {
        clipboardBlocked = true;
      }
    } else {
      clipboardBlocked = true;
    }

    if (clipboardBlocked) {
      if (!isSecure && own && (own.html || own.plainText)) {
        this.inputController?.pasteClipboardData(own, undefined, options);
        return true;
      }
      this.showNotice(this.controller.messages.pasteBlockedHttp);
      return false;
    }

    if (!content?.html && !content?.plainText) {
      if (own && (own.html || own.plainText)) {
        content = own;
      } else {
        return false;
      }
    }
    this.inputController?.pasteClipboardData(content, undefined, options);
    return true;
  }

  private showSheetTabContextMenu(sheetIdx: number, tab: HTMLElement): void {
    if (this.readOnly) return;
    const msg = this.controller.messages;
    const sheets = this.backend.listSheets();
    const sheet = sheets[sheetIdx];
    if (!sheet) return;
    this.lastPopupTrigger = tab;
    const host = this.featureHost();
    const byId = new Map(
      featuresFor({ context: 'sheet-tab' }, this.backend, false)
        .flat()
        .map((f) => [f.id, this.featureItem(f, host, sheetIdx)]),
    );
    const pick = (...ids: string[]): MenuItem[] =>
      ids.map((id) => byId.get(id)).filter((it): it is MenuItem => Boolean(it));

    const entries: MenuEntry[] = [
      {
        icon: 'plus',
        label: msg.addSheet,
        run: () => {
          this.edit((b) => b.addSheet());
          this.syncDomChrome();
          this.renderer?.renderNow();
        },
      },
      {
        icon: 'delete',
        label: msg.deleteSheet,
        danger: true,
        disabled: sheets.filter((s) => !s.hidden).length <= 1,
        run: () => {
          this.openDialog({
            title: msg.deleteSheet,
            okLabel: msg.deleteSheet,
            widthPx: 380,
            build: (form) => {
              form.note(msg.confirmDeleteSheet).style.color = 'inherit';
            },
            submit: () => {
              const idx = this.backend.listSheets().findIndex((s) => s.id === sheet.id);
              if (idx >= 0) {
                this.edit((b) => b.deleteSheet(idx));
                this.syncDomChrome();
                this.renderer?.renderNow();
              }
            },
          });
        },
      },
      'separator',
      {
        icon: 'pencil',
        label: msg.renameSheet,
        run: () => {
          const current = this.tabsStripEl?.querySelector<HTMLButtonElement>(
            `.rs-sheet-tab[data-sheet-idx="${sheetIdx}"]`,
          );
          if (current) this.beginInlineTabRename(current, sheetIdx, sheet.id, sheet.name);
        },
      },
      ...pick('duplicate-sheet', 'move-sheet-left', 'move-sheet-right'),
    ];
    const colorItems = pick('sheet-color');
    if (colorItems.length > 0) entries.push('separator', ...colorItems);
    const visItems = pick('hide-sheet', 'unhide-sheet');
    if (visItems.length > 0) entries.push('separator', ...visItems);

    this.openMenu(entries, tab);
  }

  private nudgeViewportOutFromFindBar(match: CellCoord, bar: HTMLElement): void {
    if (!this.renderer || !this.canvasStageEl) return;
    const stageW = this.cachedStageWidth || this.canvasStageEl.clientWidth || 0;
    if (stageW <= 0) return;
    const barW = bar.offsetWidth || 440;
    const barH = bar.offsetHeight || (bar.querySelector('[data-replace-only]') ? 78 : 44);
    // The bar is placed in the workspace, the cell in the stage.
    const { offsetLeft = 0, offsetTop = 0 } = this.canvasStageEl;
    const barLeft = (Number.parseFloat(bar.style.left || '') || Math.max(8, stageW + offsetLeft - barW - 22)) - offsetLeft;
    const barTop = (Number.parseFloat(bar.style.top || '') || 8) - offsetTop;
    const barRight = barLeft + barW;
    const barBottom = barTop + barH;
    const cellBox = this.stageRect({
      startRow: match.row,
      startCol: match.col,
      endRow: match.row,
      endCol: match.col,
    });
    const overlapsHoriz = cellBox.right > barLeft - 4 && cellBox.left < barRight + 4;
    const overlapsVert = cellBox.bottom > barTop - 4 && cellBox.top < barBottom + 4;
    if (!overlapsHoriz || !overlapsVert) return;

    const vp = this.renderer.viewport;
    const zoom = vp.zoom || 1;
    const sheet = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheet);
    if (match.row >= metrics.frozenRows) {
      const shiftLogicalY = (barBottom + 10 - cellBox.top) / zoom;
      if (vp.scrollY >= shiftLogicalY) {
        this.renderer.setViewport({ scrollY: Math.max(0, vp.scrollY - shiftLogicalY) });
        this.inputController?.repositionTextareaMirror();
        return;
      }
      const boundary = this.renderer.getSheetBoundaryMaxScroll(metrics);
      const pushDownY = Math.min(boundary.maxScrollY, vp.scrollY + (cellBox.bottom - Math.max(metrics.colHeaderHeightPx * zoom + 4, barTop - 8)) / zoom);
      if (pushDownY > vp.scrollY + 1 && barTop > metrics.colHeaderHeightPx * zoom + 28) {
        this.renderer.setViewport({ scrollY: pushDownY });
        this.inputController?.repositionTextareaMirror();
      }
    }
  }

  private showFindReplaceBar(replaceMode: boolean): void {
    if (!this.rootEl) return;
    this.activeFindDragCleanup?.();
    this.activeFindDragCleanup = null;
    this.findBarEl?.remove();
    this.findMatches = [];
    this.findIndex = -1;
    const msg = this.controller.messages;

    let matchCase = false;
    let matchEntireCell = false;
    let replaceExpanded = Boolean(replaceMode && !this.readOnly);

    const bar = document.createElement('div');
    bar.className = 'rs-find-bar';

    const row1 = document.createElement('div');
    row1.className = 'rs-find-row';

    const dragGrip = document.createElement('span');
    dragGrip.className = 'rs-find-drag-grip';
    dragGrip.setAttribute('aria-hidden', 'true');
    dragGrip.textContent = '⋮⋮';
    dragGrip.addEventListener('pointerdown', (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      this.activeFindDragCleanup?.();
      const parentRect = (this.workspaceEl ?? this.rootEl)!.getBoundingClientRect();
      const barRect = bar.getBoundingClientRect();
      const startX = e.clientX;
      const startY = e.clientY;
      const baseLeft = barRect.left - parentRect.left;
      const baseTop = barRect.top - parentRect.top;
      const onMove = (me: PointerEvent): void => {
        const maxL = Math.max(8, parentRect.width - (bar.offsetWidth || 360) - 8);
        const maxT = Math.max(8, parentRect.height - (bar.offsetHeight || 48) - 8);
        const nextL = Math.max(8, Math.min(maxL, baseLeft + (me.clientX - startX)));
        const nextT = Math.max(8, Math.min(maxT, baseTop + (me.clientY - startY)));
        bar.style.right = 'auto';
        bar.style.left = `${Math.round(nextL)}px`;
        bar.style.top = `${Math.round(nextT)}px`;
      };
      const cleanup = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', cleanup);
        window.removeEventListener('pointercancel', cleanup);
        if (this.activeFindDragCleanup === cleanup) {
          this.activeFindDragCleanup = null;
        }
      };
      this.activeFindDragCleanup = cleanup;
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', cleanup);
      window.addEventListener('pointercancel', cleanup);
    });

    const inputShell = document.createElement('div');
    inputShell.className = 'rs-find-input-shell';

    const findInput = document.createElement('input');
    findInput.type = 'text';
    findInput.className = 'rs-input';
    findInput.placeholder = msg.findPlaceholder;
    findInput.setAttribute('aria-label', msg.findPlaceholder);

    const countBadge = document.createElement('span');
    countBadge.className = 'rs-find-count rs-tabular-nums';
    countBadge.textContent = '0 / 0';
    inputShell.append(findInput, countBadge);
    findInput.value = this.lastFindQuery;

    const jumpToIndex = (nextIdx: number): void => {
      if (this.findMatches.length === 0) {
        this.findIndex = -1;
        countBadge.textContent = '0 / 0';
        return;
      }
      this.findIndex = ((nextIdx % this.findMatches.length) + this.findMatches.length) % this.findMatches.length;
      const m = this.findMatches[this.findIndex]!;
      countBadge.textContent = `${this.findIndex + 1} / ${this.findMatches.length}`;
      this.backend.setFindHighlights({ matches: this.findMatches, currentIndex: this.findIndex });
      this.inputController?.selectCell(m.row, m.col);
      this.nudgeViewportOutFromFindBar(m, bar);
      this.renderer?.invalidateOverlay();
    };

    const runFind = (preserveIdx = false): void => {
      this.lastFindQuery = findInput.value;
      const prevIdx = this.findIndex;
      const { matches } = this.controller.runSearch(findInput.value, matchCase, matchEntireCell);
      this.findMatches = matches;
      if (matches.length === 0) {
        this.findIndex = -1;
        countBadge.textContent = '0 / 0';
        this.renderer?.invalidateOverlay();
        return;
      }
      const targetIdx = preserveIdx && prevIdx >= 0 ? Math.min(prevIdx, matches.length - 1) : 0;
      jumpToIndex(targetIdx);
    };

    const closeFindBar = (): void => {
      this.activeFindDragCleanup?.();
      this.activeFindDragCleanup = null;
      this.backend.setFindHighlights({ matches: [], currentIndex: -1 });
      bar.remove();
      this.findBarEl = null;
      this.renderer?.invalidateOverlay();
      this.mirrorEl?.focus({ preventScroll: true });
    };

    bar.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        closeFindBar();
      } else if ((e.ctrlKey || e.metaKey) && /^[fh]$/i.test(e.key)) {
        e.preventDefault();
        this.showFindReplaceBar(e.key.toLowerCase() === 'h');
      }
    });

    findInput.addEventListener('input', () => runFind(false));
    findInput.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter') return;
      e.preventDefault();
      if (this.findMatches.length > 0) jumpToIndex(this.findIndex + (e.shiftKey ? -1 : 1));
      else runFind(false);
    });

    const prevBtn = document.createElement('button');
    prevBtn.type = 'button';
    prevBtn.className = 'rs-btn';
    prevBtn.title = msg.findPrev;
    prevBtn.setAttribute('aria-label', msg.findPrev);
    prevBtn.innerHTML = renderIconSvg('chevron-left', { size: 14, strokeWidth: 1.75 });
    prevBtn.addEventListener('click', () => jumpToIndex(this.findIndex - 1));

    const nextBtn = document.createElement('button');
    nextBtn.type = 'button';
    nextBtn.className = 'rs-btn';
    nextBtn.title = msg.findNext;
    nextBtn.setAttribute('aria-label', msg.findNext);
    nextBtn.innerHTML = renderIconSvg('chevron-right', { size: 14, strokeWidth: 1.75 });
    nextBtn.addEventListener('click', () => jumpToIndex(this.findIndex + 1));

    const matchCaseBtn = document.createElement('button');
    matchCaseBtn.type = 'button';
    matchCaseBtn.className = 'rs-btn rs-find-opt-btn';
    matchCaseBtn.textContent = 'Aa';
    matchCaseBtn.title = msg.findMatchCase;
    matchCaseBtn.setAttribute('aria-label', msg.findMatchCase);
    matchCaseBtn.setAttribute('aria-pressed', 'false');
    matchCaseBtn.addEventListener('click', () => {
      matchCase = !matchCase;
      matchCaseBtn.setAttribute('aria-pressed', matchCase ? 'true' : 'false');
      runFind(false);
    });

    const entireCellBtn = document.createElement('button');
    entireCellBtn.type = 'button';
    entireCellBtn.className = 'rs-btn rs-find-opt-btn';
    entireCellBtn.textContent = '[ab]';
    entireCellBtn.title = msg.findMatchEntireCell;
    entireCellBtn.setAttribute('aria-label', msg.findMatchEntireCell);
    entireCellBtn.setAttribute('aria-pressed', 'false');
    entireCellBtn.addEventListener('click', () => {
      matchEntireCell = !matchEntireCell;
      entireCellBtn.setAttribute('aria-pressed', matchEntireCell ? 'true' : 'false');
      runFind(false);
    });

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'rs-btn';
    closeBtn.title = msg.close;
    closeBtn.setAttribute('aria-label', msg.close);
    closeBtn.innerHTML = renderIconSvg('x', { size: 15 });
    closeBtn.addEventListener('click', closeFindBar);

    let row2: HTMLDivElement | null = null;
    const mountOrUnmountReplaceRow = (): void => {
      if (this.readOnly || !replaceExpanded) {
        row2?.remove();
        row2 = null;
        return;
      }
      if (row2) return;
      const r2 = document.createElement('div');
      r2.className = 'rs-find-row';
      r2.dataset['replaceOnly'] = 'true';

      const repInput = document.createElement('input');
      repInput.type = 'text';
      repInput.className = 'rs-input';
      repInput.style.flex = '1 1 auto';
      repInput.dataset['replaceOnly'] = 'true';
      repInput.placeholder = msg.replacePlaceholder;
      repInput.setAttribute('aria-label', msg.replacePlaceholder);

      const repOneBtn = document.createElement('button');
      repOneBtn.type = 'button';
      repOneBtn.className = 'rs-btn rs-btn-secondary';
      repOneBtn.dataset['replaceOnly'] = 'true';
      repOneBtn.textContent = msg.replaceOne;
      repOneBtn.addEventListener('click', () => {
        if (!findInput.value) return;
        if (this.findMatches.length === 0) {
          runFind(false);
          if (this.findMatches.length === 0) return;
        }
        const cur = this.findMatches[Math.max(0, this.findIndex)];
        if (cur) {
          const sheetIdx = this.backend.getActiveSheetIndex();
          this.edit((b) =>
            b.replaceMatches(
              sheetIdx,
              findInput.value,
              repInput.value,
              false,
              cur,
              matchCase,
              matchEntireCell,
            ),
          );
        }
        runFind(true);
      });

      const repAllBtn = document.createElement('button');
      repAllBtn.type = 'button';
      repAllBtn.className = 'rs-btn rs-btn-secondary';
      repAllBtn.dataset['replaceOnly'] = 'true';
      repAllBtn.textContent = msg.replaceAll;
      repAllBtn.addEventListener('click', () => {
        if (!findInput.value) return;
        const replaced = this.edit((b) =>
          b.replaceMatches(
            b.getActiveSheetIndex(),
            findInput.value,
            repInput.value,
            true,
            undefined,
            matchCase,
            matchEntireCell,
          ),
        );
        if (replaced !== undefined) {
          this.showNotice(msg.replacedCount.replace('{0}', formatNumberForLocale(replaced, this.controller.locale)));
        }
        runFind(false);
      });

      r2.append(repInput, repOneBtn, repAllBtn);
      row2 = r2;
      bar.appendChild(r2);
    };

    row1.append(dragGrip, inputShell, prevBtn, nextBtn, matchCaseBtn, entireCellBtn);
    if (!this.readOnly) {
      const toggleReplaceBtn = document.createElement('button');
      toggleReplaceBtn.type = 'button';
      toggleReplaceBtn.className = 'rs-btn rs-find-more';
      toggleReplaceBtn.title = msg.findToggleReplace;
      toggleReplaceBtn.setAttribute('aria-label', msg.findToggleReplace);
      toggleReplaceBtn.setAttribute('aria-expanded', replaceExpanded ? 'true' : 'false');
      toggleReplaceBtn.innerHTML = renderIconSvg(replaceExpanded ? 'chevron-up' : 'chevron-down', {
        size: 14,
        strokeWidth: 1.75,
      });
      toggleReplaceBtn.addEventListener('click', () => {
        replaceExpanded = !replaceExpanded;
        toggleReplaceBtn.setAttribute('aria-expanded', replaceExpanded ? 'true' : 'false');
        toggleReplaceBtn.innerHTML = renderIconSvg(
          replaceExpanded ? 'chevron-up' : 'chevron-down',
          { size: 14, strokeWidth: 1.75 },
        );
        mountOrUnmountReplaceRow();
      });
      row1.appendChild(toggleReplaceBtn);
    }
    row1.appendChild(closeBtn);
    bar.appendChild(row1);
    mountOrUnmountReplaceRow();

    this.findBarEl = bar;
    (this.workspaceEl ?? this.rootEl).appendChild(bar);
    if (this.lastFindQuery) {
      this.findMatches = this.controller.runSearch(this.lastFindQuery).matches;
      countBadge.textContent = `0 / ${this.findMatches.length}`;
      this.backend.setFindHighlights({ matches: this.findMatches, currentIndex: -1 });
    }
    findInput.focus();
    findInput.select();
  }

  private activeSheetPageBreaksKey(): string {
    const wbId = this.backend.getWorkbookInstanceId?.() ?? 'wb';
    const sheetIdx = this.backend.getActiveSheetIndex();
    const sheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    return `${wbId}:${sheetId}`;
  }

  private isActiveSheetShowingPageBreaks(): boolean {
    if (this.currentViewMode === 'page-break') return true;
    return this.pageBreaksBySheetKey.get(this.activeSheetPageBreaksKey()) ?? false;
  }

  private setActiveSheetShowPageBreaks(enabled: boolean): void {
    this.pageBreaksBySheetKey.set(this.activeSheetPageBreaksKey(), enabled);
    this.lastPageBreakOverlayKey = '';
    this.lastRibbonStateKey = '';
    this.syncPageBreakOverlay();
    this.syncToolbarActiveStates();
  }

  private computeLayoutPrintPlanCached(sheetIdx: number): PrintPlanSummary {
    const wbId = this.backend.getWorkbookInstanceId?.() ?? 'wb';
    const sheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    const geomEpoch = this.backend.getLayoutGeometryEpoch?.(sheetIdx) ?? -1;
    const verFallback = geomEpoch >= 0 ? geomEpoch : (this.backend.getContentVersion?.() ?? -1);
    const used =
      this.backend.getUsedVisualBounds?.(sheetIdx) ??
      (() => {
        const last = this.backend.getLastUsedCell(sheetIdx);
        return { startRow: 0, startCol: 0, endRow: last.row, endCol: last.col };
      })();
    const ps = this.controller.printSetup;
    const planKey =
      `${wbId}|${sheetId}|${verFallback}|${used.endRow}:${used.endCol}|` +
      `${ps.paperSize}:${ps.customPaperWidthMm ?? ps.customWidthMm ?? 0}x${ps.customPaperHeightMm ?? ps.customHeightMm ?? 0}|` +
      `${ps.orientation}|${ps.fitMode}:${ps.scalePercent}:${ps.fitToWidth ?? 0}x${ps.fitToHeight ?? 0}|` +
      `${ps.marginsMm.top},${ps.marginsMm.right},${ps.marginsMm.bottom},${ps.marginsMm.left},${ps.marginsMm.header},${ps.marginsMm.footer}|` +
      `${ps.headerTemplate ? 1 : 0}:${ps.footerTemplate ? 1 : 0}|${ps.showHeadings ? 1 : 0}|` +
      `${JSON.stringify([ps.titleRows, ps.titleCols, ps.repeatHeaderRows, ps.repeatHeaderCols, ps.manualRowBreaks, ps.manualColBreaks])}|` +
      `${ps.printArea ? `${ps.printArea.startRow},${ps.printArea.startCol}:${ps.printArea.endRow},${ps.printArea.endCol}` : ''}`;

    if (verFallback >= 0 && this.cachedPageBreakPlan?.key === planKey) {
      return this.cachedPageBreakPlan.plan;
    }
    const plan = this.controller.computePrintPlan();
    if (verFallback >= 0) {
      this.cachedPageBreakPlan = { key: planKey, plan };
    }
    return plan;
  }

  private syncPageBreakOverlay(): void {
    if (!this.renderer) return;
    if (this.currentViewMode === 'page-layout' || !this.isActiveSheetShowingPageBreaks()) {
      if (this.lastPageBreakOverlayKey !== 'off') {
        this.lastPageBreakOverlayKey = 'off';
        this.renderer.setPageBreakOverlay(null);
      }
      return;
    }
    const sheetIdx = this.backend.getActiveSheetIndex();
    const overlayMode =
      this.currentViewMode === 'page-break' ? 'page-break' : 'normal-breaks';
    const ps = this.controller.printSetup;
    const watermarkTpl = this.controller.messages.pageWatermarkLabel;
    const plan = this.computeLayoutPrintPlanCached(sheetIdx);
    const planRefKey = this.cachedPageBreakPlan?.key ?? `${Date.now()}`;
    const nextKey = `${overlayMode}|${ps.pageOrder}|${watermarkTpl}|${planRefKey}`;
    if (this.lastPageBreakOverlayKey === nextKey) return;
    this.lastPageBreakOverlayKey = nextKey;
    this.renderer.setPageBreakOverlay({
      sheetIndex: sheetIdx,
      printArea: plan.printArea,
      explicitPrintArea: plan.explicitPrintArea,
      rowBreaks: plan.rowBreaks,
      colBreaks: plan.colBreaks,
      manualRowBreaks: plan.manualRowBreaks,
      manualColBreaks: plan.manualColBreaks,
      mode: overlayMode,
      pageOrder: ps.pageOrder,
      pageWatermarkTemplate: watermarkTpl,
    });
  }

  private getPageLayoutHtmlCached(pageNo: number, cachePrefix: string): string {
    const lruKey = `${cachePrefix}|p${pageNo}`;
    const hit = this.pageLayoutHtmlLru.get(lruKey);
    if (hit !== undefined) {
      this.pageLayoutHtmlLru.delete(lruKey);
      this.pageLayoutHtmlLru.set(lruKey, hit);
      return hit;
    }
    const html = this.controller.renderPrintPagesHtml(
      pageNo,
      pageNo,
      this.getAttribute('title') || 'RSpreadsheet',
    );
    this.pageLayoutHtmlLru.set(lruKey, html);
    if (this.pageLayoutHtmlLru.size > 12) {
      const oldest = this.pageLayoutHtmlLru.keys().next().value;
      if (oldest !== undefined) {
        this.pageLayoutHtmlLru.delete(oldest);
      }
    }
    return html;
  }

  /** Keys of the grid under the page layout view: they scroll the pages, and typing says why nothing changes. */
  private handlePageLayoutKey(e: KeyboardEvent): void {
    const stage = this.pageLayoutStageEl;
    if (this.currentViewMode !== 'page-layout' || !stage || e.ctrlKey || e.metaKey || e.altKey) return;
    const page = stage.clientHeight * 0.9;
    const scrollBy: Record<string, number> = {
      ArrowDown: 60,
      ArrowUp: -60,
      PageDown: page,
      PageUp: -page,
      Home: -stage.scrollHeight,
      End: stage.scrollHeight,
    };
    const edits = e.key.length === 1 || ['Delete', 'Backspace', 'F2', 'Enter'].includes(e.key);
    const move = scrollBy[e.key];
    if (move === undefined && !edits && !e.key.startsWith('Arrow') && e.key !== 'Tab') return;
    e.preventDefault();
    e.stopImmediatePropagation();
    if (move !== undefined) stage.scrollBy({ top: move });
    else if (edits) this.showNotice(this.controller.messages.pageLayoutViewOnly);
  }

  private syncPageLayoutView(): void {
    if (this.currentViewMode !== 'page-layout') {
      if (this.pageLayoutStageEl) {
        this.pageLayoutStageEl.hidden = true;
      }
      for (const entry of this.pageLayoutCardMap.values()) {
        entry.card.remove();
      }
      this.pageLayoutCardMap.clear();
      return;
    }
    if (!this.workspaceEl) return;

    if (!this.pageLayoutStageEl) {
      const stage = document.createElement('div');
      stage.className = 'rs-page-layout-stage';
      stage.setAttribute('role', 'region');

      const track = document.createElement('div');
      track.className = 'rs-page-layout-track';

      const hud = document.createElement('div');
      hud.className = 'rs-page-layout-hud';
      const hudText = document.createElement('span');
      hudText.className = 'rs-tabular-nums';
      const hudPrintBtn = document.createElement('button');
      hudPrintBtn.type = 'button';
      hudPrintBtn.className = 'rs-btn rs-btn-secondary';
      hudPrintBtn.style.height = '22px';
      hudPrintBtn.style.padding = '0 8px';
      hudPrintBtn.addEventListener('click', () => {
        this.requestPrintFromUi(hudPrintBtn);
      });
      hud.append(hudText, hudPrintBtn);
      stage.append(track, hud);
      stage.addEventListener('scroll', () => this.renderVisiblePageLayoutCards());

      this.pageLayoutStageEl = stage;
      this.pageLayoutTrackEl = track;
      this.pageLayoutHudTextEl = hudText;
      this.pageLayoutHudPrintBtnEl = hudPrintBtn;
      this.workspaceEl.appendChild(stage);
      stage.addEventListener('dblclick', () => this.showNotice(this.controller.messages.pageLayoutViewOnly));
    }

    const msg = this.controller.messages;
    this.pageLayoutStageEl.hidden = false;
    this.pageLayoutStageEl.setAttribute('aria-label', msg.viewModePageLayout);
    if (this.pageLayoutHudPrintBtnEl) {
      this.pageLayoutHudPrintBtnEl.textContent = msg.tilePrintSetup;
      this.pageLayoutHudPrintBtnEl.title = msg.printPdf;
    }
    whenChartsCanPrint(this.backend, () => this.renderVisiblePageLayoutCards());
  }

  private renderVisiblePageLayoutCards(): void {
    const stage = this.pageLayoutStageEl;
    const track = this.pageLayoutTrackEl;
    if (!stage || !track || stage.hidden) return;

    const wbId = this.backend.getWorkbookInstanceId?.() ?? 'wb';
    const sheetIdx = this.backend.getActiveSheetIndex();
    const sheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    const ver = this.backend.getContentVersion?.() ?? -1;
    const ps = this.controller.printSetup;
    const planKey = `${wbId}|${sheetId}|${ver}|${this.controller.locale}|${JSON.stringify(ps)}`;
    let plan: PrintPlanSummary;
    if (ver >= 0 && this.cachedPageLayoutPlan?.key === planKey) {
      plan = this.cachedPageLayoutPlan.plan;
    } else {
      plan = this.controller.computePrintPlan();
      if (ver >= 0) {
        this.cachedPageLayoutPlan = { key: planKey, plan };
      }
    }

    const totalPages = Math.max(1, plan.totalPages);
    const stageW = stage.clientWidth || this.cachedStageWidth || 840;
    const stageH = stage.clientHeight || this.cachedStageHeight || 560;
    const paperW = ((plan.paperWidthMm || 210) * 96) / 25.4;
    const cardW = Math.round(Math.min(Math.max(300, stageW - 56), paperW));
    const aspect =
      (plan.paperHeightMm || 297) / Math.max(1, plan.paperWidthMm || 210);
    const cardH = Math.round(cardW * aspect);
    const gapPx = 24;
    const padPx = 24;
    const stride = cardH + gapPx;
    const rawHeight = Math.max(stageH, padPx * 2 + totalPages * cardH + Math.max(0, totalPages - 1) * gapPx);
    const MAX_SCROLL_TRACK_PX = 8_000_000;
    const trackHeight = Math.min(MAX_SCROLL_TRACK_PX, rawHeight);
    track.style.height = `${trackHeight}px`;

    const scrollTop = Math.max(0, stage.scrollTop || 0);
    const maxScroll = Math.max(1, trackHeight - stageH);
    const isCompressed = rawHeight > MAX_SCROLL_TRACK_PX && totalPages > 1;
    const curPage = isCompressed
      ? Math.max(1, Math.min(totalPages, 1 + Math.round((scrollTop / maxScroll) * (totalPages - 1))))
      : Math.max(1, Math.min(totalPages, 1 + Math.floor(Math.max(0, scrollTop - padPx + stride * 0.4) / stride)));

    if (this.pageLayoutHudTextEl) {
      this.pageLayoutHudTextEl.textContent = this.controller.messages.pageIndicator
        .replace('{0}', String(curPage))
        .replace('{1}', String(totalPages));
    }

    const keepPages = new Set<number>();
    for (let p = Math.max(1, curPage - 1); p <= Math.min(totalPages, curPage + 1); p++) {
      keepPages.add(p);
    }

    for (const [p, entry] of [...this.pageLayoutCardMap.entries()]) {
      if (!keepPages.has(p)) {
        entry.card.remove();
        this.pageLayoutCardMap.delete(p);
      }
    }

    const anchorTop = isCompressed
      ? Math.max(padPx, Math.min(trackHeight - cardH - padPx, scrollTop + padPx))
      : padPx + (curPage - 1) * stride;

    for (const p of keepPages) {
      let entry = this.pageLayoutCardMap.get(p);
      if (!entry) {
        const card = document.createElement('div');
        card.className = 'rs-page-layout-card';
        card.dataset['page'] = String(p);
        const iframe = document.createElement('iframe');
        iframe.setAttribute('sandbox', '');
        iframe.setAttribute('title', `Page ${p}`);
        card.appendChild(iframe);
        track.appendChild(card);
        entry = { card, iframe, htmlKey: '' };
        this.pageLayoutCardMap.set(p, entry);
      }
      const cardTop = isCompressed ? anchorTop + (p - curPage) * stride : padPx + (p - 1) * stride;
      entry.card.style.width = `${cardW}px`;
      entry.card.style.height = `${cardH}px`;
      entry.card.style.top = `${Math.max(0, Math.round(cardTop))}px`;
      entry.iframe.style.cssText = `width:${paperW}px;height:${paperW * aspect}px;transform:scale(${cardW / paperW});transform-origin:0 0`;
      const targetHtmlKey = `${planKey}|p${p}`;
      if (entry.htmlKey !== targetHtmlKey) {
        entry.htmlKey = targetHtmlKey;
        entry.iframe.srcdoc = this.getPageLayoutHtmlCached(p, planKey);
      }
    }
  }

  private currentSelectionRangeForPrint(): CellRange {
    const ranges = this.inputController?.allSelectedRanges;
    if (ranges && ranges.length > 0) {
      const r = ranges[0]!;
      return {
        startRow: Math.min(r.startRow, r.endRow),
        startCol: Math.min(r.startCol, r.endCol),
        endRow: Math.max(r.startRow, r.endRow),
        endCol: Math.max(r.startCol, r.endCol),
      };
    }
    const ac = this.inputController?.currentActiveCell ?? { row: 0, col: 0 };
    return { startRow: ac.row, startCol: ac.col, endRow: ac.row, endCol: ac.col };
  }

  /** Stores a change of the page setup as one step of the history. */
  private applyPrintSetup(patch: SetupPatch): void {
    this.edit(() => {
      this.controller.updatePrintSetup(patch);
    });
    this.syncToolbarActiveStates();
  }

  private applyPageBreaks(patch: SetupPatch | null): void {
    if (!patch) return;
    const before = this.controller.printSetup;
    this.applyPrintSetup(patch);
    if (!this.isActiveSheetShowingPageBreaks()) this.setActiveSheetShowPageBreaks(true);
    const { fitMode, scalePercent } = this.controller.printSetup;
    if (fitMode === before.fitMode && scalePercent === before.scalePercent) return;
    this.showNotice(this.controller.messages.pageBreakScaled.replace('{0}', String(scalePercent)));
  }

  private applyPageBreakDrop(drop: PageBreakDrop): void {
    if (drop.kind === 'area') {
      this.applyPrintSetup({ printArea: drop.range });
      return;
    }
    const plan = this.controller.computePrintPlan();
    this.applyPageBreaks(
      movePageBreak(this.controller.printSetup, plan, drop.axis, drop.from, drop.to, (override) =>
        this.controller.computePrintPlan(override),
      ),
    );
  }

  /** Insert, remove and reset, for the selected cell, rows or columns. */
  private pageBreakEditItems(): MenuItem[] {
    const msg = this.controller.messages;
    const setup = this.controller.printSetup;
    const plan = this.controller.computePrintPlan();
    const { startRow, startCol } = this.currentSelectionRangeForPrint();
    const scope = this.inputController?.currentScope ?? 'cells';
    const at = {
      row: scope === 'whole-cols' || scope === 'all' ? null : startRow,
      col: scope === 'whole-rows' || scope === 'all' ? null : startCol,
    };
    const removal = removePageBreaks(plan, at);
    return [
      {
        icon: 'plus',
        label: msg.insertPageBreak,
        run: () => {
          const patch = insertPageBreaks(setup, plan, at);
          if (patch) this.applyPageBreaks(patch);
          else this.showNotice(msg.pageBreakNoPlace);
        },
      },
      { icon: 'delete', label: msg.removePageBreak, disabled: !removal, run: () => this.applyPageBreaks(removal) },
      {
        icon: 'undo',
        label: msg.resetPageBreaks,
        disabled: !hasManualBreaks(setup),
        run: () => this.applyPageBreaks(NO_MANUAL_BREAKS),
      },
    ];
  }

  private pageBreaksMenuItems(): MenuEntry[] {
    const shown = this.isActiveSheetShowingPageBreaks();
    const toggle: MenuItem = {
      icon: 'eye',
      label: this.controller.messages.showPageBreaks,
      checked: shown,
      disabled: this.currentViewMode === 'page-break',
      run: () => this.setActiveSheetShowPageBreaks(!shown),
    };
    return this.readOnly ? [toggle] : [...this.pageBreakEditItems(), 'separator', toggle];
  }

  private showPrintAreaMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    const curPa = this.controller.printSetup.printArea ?? null;
    const items: [string, () => void][] = [
      [
        msg.setPrintArea,
        () => {
          const range = this.currentSelectionRangeForPrint();
          this.edit(() => {
            this.controller.updatePrintSetup({ printArea: range });
          });
          this.setActiveSheetShowPageBreaks(true);
        },
      ],
    ];
    if (curPa) {
      const paA1 = formatPrintAreaA1(curPa);
      items.push([
        msg.selectPrintArea.replace('{0}', paA1),
        () => {
          this.inputController?.selectRange(curPa);
          this.mirrorEl?.focus({ preventScroll: true });
        },
      ]);
      items.push([
        msg.clearPrintArea,
        () => {
          this.edit(() => {
            this.controller.updatePrintSetup({ printArea: null });
          });
          this.syncPageBreakOverlay();
          this.syncToolbarActiveStates();
        },
      ]);
    }
    this.showSimpleDropdown(anchorBtn, items);
  }

  private showPrintPreviewDialog(triggerBtn?: HTMLElement): void {
    if (!this.overlayLayerEl) return;
    const savedTrigger = triggerBtn ?? this.lastPopupTrigger;
    this.closeFloatingMenus();
    this.lastPopupTrigger = savedTrigger;

    let readOnlySessionSetup: PrintPageSetup = {
      ...this.controller.printSetup,
      marginsMm: { ...this.controller.printSetup.marginsMm },
    };

    // Counted here: the undo history has a limit, so its length may stay the same.
    let steps = 0;
    const refresh = (): void => {
      this.cachedPageBreakPlan = null;
      this.cachedPageLayoutPlan = null;
      this.pageLayoutHtmlLru.clear();
      this.lastPageBreakOverlayKey = '';
      this.lastRibbonStateKey = '';
      this.syncToolbarActiveStates();
      if (this.currentViewMode === 'page-layout') this.syncPageLayoutView();
    };

    const overlayLayerEl = this.overlayLayerEl;
    withExtras(this.featureHost(), (extras) =>
      extras.mountExcelPrintPreviewDialog({
        overlayLayerEl,
        messages: this.controller.messages,
        locale: this.controller.locale,
        workbookTitle: this.getAttribute('title') || 'RSpreadsheet',
        selectionRange: this.currentSelectionRangeForPrint(),
        getPrintSetup: () => (this.readOnly ? readOnlySessionSetup : this.controller.printSetup),
        updatePrintSetup: (patch) => {
          if (this.readOnly) {
            readOnlySessionSetup = mergePrintPageSetup(readOnlySessionSetup, patch);
            return readOnlySessionSetup;
          }
          const before = JSON.stringify(this.controller.printSetup);
          let out = this.controller.printSetup;
          this.edit(() => {
            out = this.controller.updatePrintSetup(patch);
          });
          if (JSON.stringify(out) !== before) steps++;
          refresh();
          return out;
        },
        canKeepSetup: !this.readOnly,
        onCancel: () => {
          this.edit((b) => {
            for (; steps > 0; steps--) b.undo(Date.now());
          });
          refresh();
          this.closeFloatingMenus(true);
        },
        computePrintPlan: (override) =>
          this.controller.computePrintPlan(
            this.readOnly ? { ...readOnlySessionSetup, ...override } : override,
          ),
        renderPrintPagesHtml: (startP, endP, title, override) =>
          this.controller.renderPrintPagesHtml(
            startP,
            endP,
            title,
            this.readOnly ? { ...readOnlySessionSetup, ...override } : override,
          ),
        onClose: (restoreFocus) => this.closeFloatingMenus(restoreFocus),
        trapFocusOnTab: (container, ev) => this.trapFocusOnTab(container, ev),
      }),
    );
  }

  private showLanShareDialog(triggerBtn?: HTMLElement): void {
    this.lastPopupTrigger = triggerBtn ?? this.lastPopupTrigger;
    const msg = this.controller.messages;
    let url: HTMLInputElement;
    let room: HTMLInputElement;
    let pin: HTMLInputElement;
    let name: HTMLInputElement;
    this.openDialog({
      title: msg.lanTitle,
      okLabel: msg.lanConnect,
      build: (form) => {
        url = form.text(msg.lanEndpoint, 'ws://127.0.0.1:7878/ws');
        room = form.text(msg.lanRoom, 'sheet-lan-01');
        pin = form.text(msg.lanPin, '123456', 6);
        name = form.text(msg.lanDisplayName, 'User 1');
        form.note(msg.lanReplaceNotice);
      },
      submit: async () => {
        const endpointUrl = url.value.trim();
        const roomId = room.value.trim();
        if (!endpointUrl || !roomId) return msg.lanConnectError;
        try {
          const session = await this.controller.connectViaRegisteredSyncPlugin(
            this.plugins.listSyncAdapters()[0]?.protocolId ?? 'rsws-lan',
            {
              endpointUrl,
              roomId,
              displayName: name.value.trim() || 'User',
              auth: { kind: 'pin', token: pin.value.trim() },
            },
            () => this.inputController?.notifyRemoteDeltaApplied(),
          );
          if (!session) return msg.lanAdapterMissing;
          this.dismissErrorBanner();
          return undefined;
        } catch (err) {
          return this.reportUiError('collab', err, 'lanConnectError', false);
        }
      },
      secondary: { label: msg.lanDisconnect, run: () => this.controller.detachCollabSession() },
    });
  }

  private openDialog(spec: DialogSpec): void {
    if (!this.overlayLayerEl) return;
    const trigger = this.lastPopupTrigger;
    this.closeFloatingMenus();
    this.lastPopupTrigger = trigger;
    const msg = this.controller.messages;
    showDialog(
      this.overlayLayerEl,
      spec,
      { close: msg.close, cancel: msg.cancel, ok: msg.applyOk },
      (restoreFocus) => this.closeFloatingMenus(restoreFocus),
      (err) => this.formatUiErrorMessage(err, msg.editError),
    );
  }

  /* --------------------------------------------------------------------------
   * Commands from `features/`
   * -------------------------------------------------------------------------- */

  private featureHost(): FeatureHost {
    const element = this;
    return {
      get backend() {
        return element.backend;
      },
      get sheet() {
        return element.backend.getActiveSheetIndex();
      },
      get activeCell() {
        return element.inputController?.currentActiveCell ?? { row: 0, col: 0 };
      },
      get selection() {
        const { row, col } = this.activeCell;
        return this.selections.at(-1) ?? { startRow: row, startCol: col, endRow: row, endCol: col };
      },
      get selections() {
        return element.inputController?.allSelectedRanges ?? [];
      },
      get locale() {
        return element.controller.locale;
      },
      get messages() {
        return element.controller.messages;
      },
      get readOnly() {
        return element.readOnly;
      },
      get userName() {
        return element.controller.localDisplayName;
      },
      say: (text) => shortcutText(element.sayLocalized(text)),
      edit: (change) => {
        const done = element.edit((b) => {
          let result: ReturnType<typeof change> | undefined;
          b.batch(() => {
            result = change(b);
          });
          return result;
        });
        element.syncDomChrome();
        element.syncToolbarActiveStates();
        element.renderer?.invalidate();
        return done as ReturnType<typeof change> | undefined;
      },
      select: (range) => element.inputController?.selectRange(range),
      visibleArea: () => element.renderer?.visibleSheetArea() ?? { x: 0, y: 0, w: 800, h: 500 },
      selectDrawing: (id) => element.inputController?.selectDrawing(id),
      paste: (options) => element.pasteFromMenu(options),
      openDialog: (spec) => element.openDialog(spec),
      openTabColorPopover: (sheetIndex) => element.openSheetTabColorPopover(sheetIndex),
      subscribeSelectionChange: (listener) => {
        element.selectionListeners.add(listener);
        return () => element.selectionListeners.delete(listener);
      },
      openLink: (link, at) => element.openLink(link, at),
      notify: (text) => element.showNotice(text),
      get focusCrosshair() {
        return element.focusCrosshairEnabled;
      },
      setFocusCrosshair: (enabled) => {
        element.focusCrosshair = enabled;
      },
      syncViewState: (localOnly = false) => {
        element.syncFilterViewBar();
        element.renderer?.invalidate();
        if (!localOnly && !element.readOnly && typeof CustomEvent !== 'undefined') {
          element.dispatchEvent(
            new CustomEvent('rs-view-change', {
              detail: { sheetIndex: element.backend.getActiveSheetIndex() },
              bubbles: true,
            }),
          );
        }
      },
    };
  }

  private showFeatureMenu(anchorBtn: HTMLButtonElement, menu: FeatureMenu): void {
    const host = this.featureHost();
    // While the menu is read, so that the dialog of the chosen command opens at once.
    void loadExtras().catch(() => undefined);
    this.openMenu(
      featuresFor({ menu }, this.backend, this.readOnly).flatMap((group, i) => [
        ...(i > 0 ? (['separator'] as const) : []),
        ...group.map((feature) => this.featureItem(feature, host)),
      ]),
      anchorBtn,
    );
  }

  private featureItem(feature: Feature, host: FeatureHost, sheetTab?: number): MenuItem {
    return {
      icon: feature.icon,
      label: host.say(feature.label),
      shortcut: feature.shortcut,
      disabled: !(feature.isEnabled?.(host, sheetTab) ?? true),
      ...(feature.isChecked ? { checked: feature.isChecked(host) } : {}),
      run: () => feature.run(host, sheetTab),
    };
  }

  private goTo({ sheet, range, axisScope }: Place): void {
    if (sheet !== this.backend.getActiveSheetIndex()) {
      this.showSheet(sheet);
      this.syncDomChrome();
    }
    if (axisScope === 'whole-cols') {
      this.inputController?.selectWholeCols(range.startCol, range.endCol, false);
    } else if (axisScope === 'whole-rows') {
      this.inputController?.selectWholeRows(range.startRow, range.endRow, false);
    } else {
      this.inputController?.selectRange(range);
    }
  }

  /** The page can handle a link itself by cancelling `rs-hyperlink-open`. */
  private openLink(link: HyperlinkTarget, { row, col }: CellCoord): void {
    const detail = { ...link, sheetIndex: this.backend.getActiveSheetIndex(), row, col };
    const event = new CustomEvent('rs-hyperlink-open', { detail, bubbles: true, composed: true, cancelable: true });
    if (!this.dispatchEvent(event)) return;
    if (canFollow(link.target)) {
      const address = link.location ? `${link.target}#${link.location}` : link.target;
      window.open(address, '_blank', 'noopener,noreferrer');
      return;
    }
    const place = link.target ? null : findPlace(this.backend, link.location ?? '');
    if (place) {
      this.goTo(place);
      return;
    }
    const shown = link.target || link.location || '';
    this.showNotice(
      this.sayLocalized({
        vi: 'Không mở được liên kết "{0}".',
        en: 'The link "{0}" cannot be opened.',
        zh: '无法打开链接“{0}”。',
        values: [shown],
      }),
    );
  }

  private showNotice(text: string, tone: 'info' | 'error' = 'info'): void {
    if (!this.rootEl || typeof document === 'undefined') return;
    if (this.noticeTimer !== null) {
      clearTimeout(this.noticeTimer);
      this.noticeTimer = null;
    }
    this.noticeEl?.remove();
    const notice = document.createElement('div');
    notice.className = 'rs-notice';
    notice.dataset['tone'] = tone;
    notice.setAttribute('role', tone === 'error' ? 'alert' : 'status');
    notice.textContent = text;
    this.rootEl.append(notice);
    this.noticeEl = notice;
    this.noticeTimer = setTimeout(() => {
      this.noticeTimer = null;
      notice.remove();
      if (this.noticeEl === notice) this.noticeEl = null;
    }, NOTICE_MS);
  }

  /* --------------------------------------------------------------------------
   * Small Toolbar Submenus & Command Helpers
   * -------------------------------------------------------------------------- */

  private openSheetTabColorPopover(sheetIndex: number): boolean {
    if (this.readOnly || !this.overlayLayerEl || !this.rootEl) return false;
    const sheet = this.backend.listSheets()[sheetIndex];
    if (!sheet) return false;
    const tabBtn =
      (this.lastPopupTrigger && this.lastPopupTrigger.isConnected ? this.lastPopupTrigger : null) ??
      this.tabsStripEl?.querySelector<HTMLElement>(`.rs-sheet-tab[data-sheet-idx="${sheetIndex}"]`) ??
      this.toolbarCmdButtons.get('tab-color-tile') ??
      this.tabsStripEl;
    if (!tabBtn) return false;
    this.showColorSwatchPopover(tabBtn, 'tab', sheet.tabColor ?? '#1D6AD0', (picked) => {
      const resolvedIdx = this.backend.listSheets().findIndex((s) => s.id === sheet.id);
      const targetIdx = resolvedIdx >= 0 ? resolvedIdx : sheetIndex;
      this.edit((b) => b.setSheetTabColor?.(targetIdx, picked));
      this.syncDomChrome();
      this.renderer?.invalidate();
    });
    return true;
  }

  private rememberRecentSwatchColor(hex: string): void {
    const up = hex.toUpperCase();
    const existing = this.recentSwatchColors.findIndex((c) => c.toUpperCase() === up);
    if (existing >= 0) {
      this.recentSwatchColors.splice(existing, 1);
    }
    this.recentSwatchColors.unshift(up);
    if (this.recentSwatchColors.length > 10) {
      this.recentSwatchColors.length = 10;
    }
  }

  private showColorSwatchPopover(
    anchorEl: HTMLElement,
    kind: 'fill' | 'text' | 'tab',
    activeColor: string,
    onPick: (color: string | null) => void,
  ): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    this.lastPopupTrigger = anchorEl;
    const msg = this.controller.messages;

    const pop = document.createElement('div');
    pop.className = 'rs-swatch-popover';
    pop.setAttribute('role', 'dialog');
    pop.tabIndex = -1;
    pop.setAttribute(
      'aria-label',
      kind === 'tab' ? msg.tileTabColor : kind === 'fill' ? msg.fillColor : msg.textColor,
    );

    const swatchBtns: HTMLButtonElement[] = [];
    let initialFocusBtn: HTMLButtonElement | null = null;

    const resetBtn = document.createElement('button');
    resetBtn.type = 'button';
    resetBtn.className = 'rs-swatch-reset-btn';
    const resetLabel =
      kind === 'tab'
        ? msg.swatchNoTabColor
        : kind === 'fill'
          ? msg.swatchNoFill
          : msg.swatchAutoText;
    const resetIcon = document.createElement('span');
    resetIcon.className = 'rs-filter-color-none-icon';
    resetIcon.setAttribute('aria-hidden', 'true');
    const resetTxt = document.createElement('span');
    resetTxt.textContent = resetLabel;
    resetBtn.append(resetIcon, resetTxt);
    resetBtn.addEventListener('click', () => {
      this.closeFloatingMenus(true);
      onPick(null);
    });
    pop.appendChild(resetBtn);
    swatchBtns.push(resetBtn);

    const appendPaletteSection = (heading: string, palette: readonly string[]): void => {
      if (palette.length === 0) return;
      const lbl = document.createElement('div');
      lbl.className = 'rs-swatch-section-label';
      lbl.textContent = heading;
      const grid = document.createElement('div');
      grid.className = 'rs-swatch-grid';
      for (const c of palette) {
        const sw = document.createElement('button');
        sw.type = 'button';
        sw.className = 'rs-swatch-cell';
        sw.style.background = c;
        sw.title = c;
        sw.setAttribute('aria-label', c);
        if (activeColor && c.toLowerCase() === activeColor.toLowerCase()) {
          sw.setAttribute('aria-current', 'true');
          initialFocusBtn ??= sw;
        }
        sw.addEventListener('click', () => {
          this.rememberRecentSwatchColor(c);
          this.closeFloatingMenus(true);
          onPick(c);
        });
        grid.appendChild(sw);
        swatchBtns.push(sw);
      }
      pop.append(lbl, grid);
    };

    appendPaletteSection(msg.swatchThemeColors, EXCEL_THEME_SWATCHES);
    appendPaletteSection(msg.swatchStandardColors, EXCEL_STANDARD_SWATCHES);
    appendPaletteSection(msg.swatchRecentColors, this.recentSwatchColors);

    // Custom Color row (`<label><span>Màu</span><input type="color"></label>` + `OK` button)
    const customRow = document.createElement('div');
    customRow.className = 'rs-swatch-custom-row';
    const customLabel = document.createElement('label');
    customLabel.className = 'rs-swatch-custom-label';
    const customSpan = document.createElement('span');
    customSpan.textContent = msg.swatchCustomColorLabel;
    const colorInput = document.createElement('input');
    colorInput.type = 'color';
    colorInput.className = 'rs-swatch-color-input';
    colorInput.setAttribute('aria-label', msg.swatchCustomColorLabel);
    colorInput.value = /^#[0-9a-f]{6}$/i.test(activeColor) ? activeColor : '#1d6ad0';
    customLabel.append(customSpan, colorInput);

    const customOkBtn = document.createElement('button');
    customOkBtn.type = 'button';
    customOkBtn.className = 'rs-btn rs-btn-primary';
    customOkBtn.textContent = msg.applyOk;
    customOkBtn.addEventListener('click', () => {
      const chosen = colorInput.value || '#1d6ad0';
      this.rememberRecentSwatchColor(chosen);
      this.closeFloatingMenus(true);
      onPick(chosen);
    });
    customRow.append(customLabel, customOkBtn);
    pop.appendChild(customRow);

    const colsPerRow = 10;
    pop.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.closeFloatingMenus(true);
        return;
      }
      if (e.key === 'Tab') {
        this.trapFocusOnTab(pop, e);
        return;
      }
      const active = this.shadowRoot?.activeElement as HTMLButtonElement | null;
      const curIdx = active ? swatchBtns.indexOf(active) : -1;
      if (curIdx < 0) return;

      let nextIdx = curIdx;
      if (e.key === 'ArrowRight') {
        e.preventDefault();
        nextIdx = (curIdx + 1) % swatchBtns.length;
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault();
        nextIdx = (curIdx - 1 + swatchBtns.length) % swatchBtns.length;
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        nextIdx =
          curIdx === 0
            ? Math.min(1, swatchBtns.length - 1)
            : Math.min(swatchBtns.length - 1, curIdx + colsPerRow);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        nextIdx = curIdx <= colsPerRow ? 0 : curIdx - colsPerRow;
      } else if (e.key === 'Home') {
        e.preventDefault();
        nextIdx = 0;
      } else if (e.key === 'End') {
        e.preventDefault();
        nextIdx = swatchBtns.length - 1;
      }
      if (nextIdx !== curIdx) {
        swatchBtns[nextIdx]?.focus({ preventScroll: true });
      }
    });

    this.overlayLayerEl.appendChild(pop);
    const rect = anchorEl.getBoundingClientRect();
    const rootRect = this.rootEl.getBoundingClientRect();
    const popW = pop.offsetWidth || 248;
    const popH = pop.offsetHeight || 292;
    const maxLeft = Math.max(8, this.rootEl.clientWidth - popW - 8);
    const belowTop = rect.bottom - rootRect.top + 4;
    const topPx =
      belowTop + popH > this.rootEl.clientHeight - 8 && rect.top - rootRect.top > popH * 0.5
        ? Math.max(8, rect.top - rootRect.top - popH - 4)
        : Math.max(8, Math.min(this.rootEl.clientHeight - popH - 8, belowTop));
    pop.style.left = `${Math.max(8, Math.min(maxLeft, rect.left - rootRect.left))}px`;
    pop.style.top = `${Math.round(topPx)}px`;
    (initialFocusBtn ?? swatchBtns[0])?.focus({ preventScroll: true });
  }

  private applyPerimeterBordersToSelection(
    mode:
      | 'bottom'
      | 'top'
      | 'left'
      | 'right'
      | 'none'
      | 'all'
      | 'outer'
      | 'thick-outer'
      | 'double-bottom'
      | 'top-double-bottom',
  ): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    // An outline goes around the whole selection; borders of every cell skip the rows a filter hides.
    const everyCell = mode === 'none' || mode === 'all';
    const ic = this.inputController;
    const ranges = (everyCell ? ic?.editableRanges : ic?.allSelectedRanges) ?? [];
    if (ranges.length === 0) return;
    const now = Date.now();
    this.edit((b) =>
      b.batch(() => {
        for (const raw of ranges) {
          const r = normalizeRange(raw);
          if (mode === 'none') {
            b.setRangeStyle(
              sheetIdx,
              r,
              { borders: { top: null, right: null, bottom: null, left: null } },
              now,
            );
            continue;
          }
          if (mode === 'all') {
            b.setRangeStyle(
              sheetIdx,
              r,
              {
                borders: {
                  top: { style: 'thin' },
                  right: { style: 'thin' },
                  bottom: { style: 'thin' },
                  left: { style: 'thin' },
                },
              },
              now,
            );
            continue;
          }
          const topEdge = { startRow: r.startRow, endRow: r.startRow, startCol: r.startCol, endCol: r.endCol };
          const bottomEdge = { startRow: r.endRow, endRow: r.endRow, startCol: r.startCol, endCol: r.endCol };
          const leftEdge = { startRow: r.startRow, endRow: r.endRow, startCol: r.startCol, endCol: r.startCol };
          const rightEdge = { startRow: r.startRow, endRow: r.endRow, startCol: r.endCol, endCol: r.endCol };

          if (mode === 'bottom') {
            b.setRangeStyle(sheetIdx, bottomEdge, { borders: { bottom: { style: 'thin' } } }, now);
          } else if (mode === 'top') {
            b.setRangeStyle(sheetIdx, topEdge, { borders: { top: { style: 'thin' } } }, now);
          } else if (mode === 'left') {
            b.setRangeStyle(sheetIdx, leftEdge, { borders: { left: { style: 'thin' } } }, now);
          } else if (mode === 'right') {
            b.setRangeStyle(sheetIdx, rightEdge, { borders: { right: { style: 'thin' } } }, now);
          } else if (mode === 'double-bottom') {
            b.setRangeStyle(sheetIdx, bottomEdge, { borders: { bottom: { style: 'double' } } }, now);
          } else if (mode === 'top-double-bottom') {
            b.setRangeStyle(sheetIdx, topEdge, { borders: { top: { style: 'thin' } } }, now);
            b.setRangeStyle(sheetIdx, bottomEdge, { borders: { bottom: { style: 'double' } } }, now);
          } else {
            const st = mode === 'thick-outer' ? 'medium' : 'thin';
            b.setRangeStyle(sheetIdx, topEdge, { borders: { top: { style: st } } }, now);
            b.setRangeStyle(sheetIdx, bottomEdge, { borders: { bottom: { style: st } } }, now);
            b.setRangeStyle(sheetIdx, leftEdge, { borders: { left: { style: st } } }, now);
            b.setRangeStyle(sheetIdx, rightEdge, { borders: { right: { style: st } } }, now);
          }
        }
      }),
    );
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private showBordersMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    this.openMenu(
      [
        {
          icon: 'border-bottom',
          label: msg.borderBottom,
          run: () => this.applyPerimeterBordersToSelection('bottom'),
        },
        {
          icon: 'border-top',
          label: msg.borderTop,
          run: () => this.applyPerimeterBordersToSelection('top'),
        },
        {
          icon: 'border-left',
          label: msg.borderLeft,
          run: () => this.applyPerimeterBordersToSelection('left'),
        },
        {
          icon: 'border-right',
          label: msg.borderRight,
          run: () => this.applyPerimeterBordersToSelection('right'),
        },
        'separator',
        {
          icon: 'border-none',
          label: msg.borderNone,
          run: () => this.applyPerimeterBordersToSelection('none'),
        },
        {
          icon: 'borders',
          label: msg.borderAll,
          run: () => this.applyPerimeterBordersToSelection('all'),
        },
        {
          icon: 'border-outer',
          label: msg.borderOuter,
          run: () => this.applyPerimeterBordersToSelection('outer'),
        },
        {
          icon: 'border-thick-outer',
          label: msg.borderThickOuter,
          run: () => this.applyPerimeterBordersToSelection('thick-outer'),
        },
        'separator',
        {
          icon: 'border-double-bottom',
          label: msg.borderDoubleBottom,
          run: () => this.applyPerimeterBordersToSelection('double-bottom'),
        },
        {
          icon: 'border-top-double-bottom',
          label: msg.borderTopDoubleBottom,
          run: () => this.applyPerimeterBordersToSelection('top-double-bottom'),
        },
      ],
      anchorBtn,
    );
  }

  private showFreezeMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const ac = this.inputController?.currentActiveCell ?? { row: 1, col: 1 };
    this.showSimpleDropdown(anchorBtn, [
      [msg.freezeNone, () => this.edit((b) => b.setFreezePanes(sheetIdx, 0, 0))],
      [msg.freezeTopRow, () => this.edit((b) => b.setFreezePanes(sheetIdx, 1, 0))],
      [msg.freezeFirstCol, () => this.edit((b) => b.setFreezePanes(sheetIdx, 0, 1))],
      [msg.freezeAtCell, () => this.edit((b) => b.setFreezePanes(sheetIdx, ac.row, ac.col))],
    ]);
  }

  /** Emits a cancelable `rs-export`; unless the host handles it, the browser downloads the file. */
  private emitExport(format: ExportFormat, bytes: Uint8Array, extra: Record<string, unknown> = {}): void {
    const suggestedFileName = `workbook.${format}`;
    const event = new CustomEvent('rs-export', {
      detail: { format, bytes, suggestedFileName, ...extra },
      bubbles: true,
      cancelable: true,
    });
    if (this.dispatchEvent(event)) downloadFile(this.ownerDocument, bytes, format, suggestedFileName);
  }

  /** Emits a cancelable `rs-save-request`; unless the host handles it, the workbook is exported as `.xlsx`. */
  private requestSave(): void {
    if (!this.commitActiveEdit()) return;
    const event = new CustomEvent('rs-save-request', { bubbles: true, composed: true, cancelable: true });
    if (this.dispatchEvent(event)) void this.exportWorkbookBytes('xlsx');
  }

  private async exportWorkbookBytes(format: ExportFormat): Promise<void> {
    if (!this.commitActiveEdit()) return;
    try {
      if (format === 'xlsx') {
        const report = this.getUnsupportedContent();
        let saveAs = false;
        if (report.hasUnsupported) {
          const decision = await this.confirmOverwriteSave({ format: 'xlsx' });
          if (decision === 'cancel') return;
          saveAs = decision === 'save-as';
        }
        this.emitExport('xlsx', await this.saveXlsx(), { saveAs, unsupportedContent: report });
      } else {
        this.emitExport('csv', await this.saveCsv());
      }
    } catch (err) {
      this.reportUiError('data', err, 'exportError');
    }
  }

  private showExportMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    this.showSimpleDropdown(anchorBtn, [
      [msg.exportXlsx, () => this.exportWorkbookBytes('xlsx')],
      [msg.exportCsv, () => this.exportWorkbookBytes('csv')],
    ]);
  }

  private showAllSheetsMenu(anchorBtn: HTMLButtonElement): void {
    const visible = this.backend.listSheets().filter((s) => !s.hidden);
    const items: [string, () => void][] = visible.map((s) => [
      s.name,
      () => this.switchSheetOrPointMode(s.index),
    ]);
    this.showSimpleDropdown(anchorBtn, items);
  }

  private showSimpleDropdown(
    anchorBtn: HTMLButtonElement,
    items: readonly (readonly [string, () => void | Promise<void>])[],
  ): void {
    this.openMenu(
      items.map(([label, run]) => ({
        label,
        run: () => {
          void Promise.resolve(run()).catch((err) =>
            this.reportUiError('element', err, 'exportError'),
          );
        },
      })),
      anchorBtn,
    );
  }

  private edit<T>(run: (backend: SheetBackend) => T): T | undefined {
    return this.controller.edit(run);
  }

  private applyStyleToSelection(patch: CellStylePatch): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const ranges = this.inputController?.editableRanges ?? [];
    this.edit((b) =>
      b.batch(() => ranges.forEach((r) => b.setRangeStyle(sheetIdx, r, patch, Date.now()))),
    );
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private toggleStyleBool(
    flag: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap' | 'checkbox',
  ): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const next = !Boolean(snap.style[flag]);
    if (flag === 'checkbox' && next && this.selectionHoldsData(sheetIdx)) {
      this.showNotice(this.controller.messages.checkboxNeedsBlanks);
      return;
    }
    this.applyStyleToSelection({ [flag]: next });
  }

  /** Whether a selected cell holds something a checkbox would cover. */
  private selectionHoldsData(sheet: number): boolean {
    const last = this.backend.getLastUsedCell(sheet);
    return (this.inputController?.editableRanges ?? []).some((r) => {
      for (let row = r.startRow; row <= Math.min(r.endRow, last.row); row++) {
        for (let col = r.startCol; col <= Math.min(r.endCol, last.col); col++) {
          const { valueKind } = this.backend.getCellSnapshot(sheet, row, col);
          if (valueKind !== 'empty' && valueKind !== 'boolean') return true;
        }
      }
      return false;
    });
  }

  private executeMergeKeepingTopLeftOnly(sheetIdx: number, norm: CellRange): void {
    const now = Date.now();
    this.edit((b) =>
      b.batch(() => {
        let firstNonEmpty: { readonly row: number; readonly col: number; readonly input: string } | null = null;
        const last = b.getLastUsedCell(sheetIdx);
        for (let r = norm.startRow; r <= Math.min(norm.endRow, last.row) && !firstNonEmpty; r++) {
          for (let c = norm.startCol; c <= Math.min(norm.endCol, last.col); c++) {
            const snap = b.getCellSnapshot(sheetIdx, r, c);
            if (snap.valueKind !== 'empty' || snap.formula) {
              firstNonEmpty = { row: r, col: c, input: snap.formula ?? snap.editText };
              break;
            }
          }
        }
        if (firstNonEmpty && (firstNonEmpty.row !== norm.startRow || firstNonEmpty.col !== norm.startCol)) {
          b.setCellInput(sheetIdx, norm.startRow, norm.startCol, firstNonEmpty.input, now);
        }
        if (norm.endCol > norm.startCol) {
          b.clearRangeContents(
            sheetIdx,
            {
              startRow: norm.startRow,
              endRow: norm.startRow,
              startCol: norm.startCol + 1,
              endCol: norm.endCol,
            },
            now,
          );
        }
        if (norm.endRow > norm.startRow) {
          b.clearRangeContents(
            sheetIdx,
            {
              startRow: norm.startRow + 1,
              endRow: norm.endRow,
              startCol: norm.startCol,
              endCol: norm.endCol,
            },
            now,
          );
        }
        b.mergeRange(sheetIdx, norm);
      }),
    );
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private toggleMergeSelection(): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const pr = this.inputController?.currentPrimaryRange;
    if (!pr || this.readOnly) return;
    const norm = normalizeRange(pr);
    const hasExistingMerge = this.backend
      .listMergedRegions(sheetIdx)
      .some(
        (m) =>
          m.startRow <= norm.endRow &&
          m.endRow >= norm.startRow &&
          m.startCol <= norm.endCol &&
          m.endCol >= norm.startCol,
      );
    if (hasExistingMerge) {
      this.edit((b) => b.unmergeRange(sheetIdx, norm));
      this.syncToolbarActiveStates();
      this.renderer?.invalidate();
      return;
    }
    if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
      return;
    }
    const countInfo =
      typeof this.backend.countNonEmptyInRange === 'function'
        ? this.backend.countNonEmptyInRange(sheetIdx, norm)
        : (() => {
            let nonEmptyCount = 0;
            const tl = this.backend.getCellSnapshot(sheetIdx, norm.startRow, norm.startCol);
            const topLeftNonEmpty = tl.valueKind !== 'empty' || Boolean(tl.formula);
            for (let r = norm.startRow; r <= norm.endRow; r++) {
              for (let c = norm.startCol; c <= norm.endCol; c++) {
                const snap = this.backend.getCellSnapshot(sheetIdx, r, c);
                if (snap.valueKind !== 'empty' || snap.formula) {
                  nonEmptyCount += 1;
                  if (nonEmptyCount >= 2) {
                    return { nonEmptyCount, topLeftNonEmpty };
                  }
                }
              }
            }
            return { nonEmptyCount, topLeftNonEmpty };
          })();
    if (
      countInfo.nonEmptyCount >= 2 ||
      (countInfo.nonEmptyCount === 1 && !countInfo.topLeftNonEmpty)
    ) {
      const msg = this.controller.messages;
      this.openDialog({
        title: msg.confirmMergeTitle,
        okLabel: msg.applyOk,
        widthPx: 380,
        build: (form) => {
          form.note(msg.confirmMergeLoseDataBody).style.color = 'inherit';
        },
        submit: () => {
          this.executeMergeKeepingTopLeftOnly(sheetIdx, norm);
        },
      });
      return;
    }
    this.executeMergeKeepingTopLeftOnly(sheetIdx, norm);
  }

  private toggleAutoFilter(): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    if (this.backend.getAutoFilterRange(sheetIdx)) {
      this.edit((b) => b.setAutoFilterRange(sheetIdx, null));
    } else {
      const host = this.featureHost();
      const range = this.backend.getCurrentRegion ? filterRange(host) : host.selection;
      this.edit((b) => b.setAutoFilterRange(sheetIdx, range));
    }
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private insertQuickSum(): void {
    const ic = this.inputController;
    const ac = ic?.currentActiveCell;
    if (!ic || !ac || this.readOnly) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const isSubtotalCell = (r: number, c: number): boolean => {
      const f = (this.backend.getCellSnapshot(sheetIdx, r, c).formula ?? '').trim();
      return /^=\s*(?:_xlfn\.)?(?:SUM|SUBTOTAL|AGGREGATE)\s*\(/i.test(f);
    };
    const isSummableNum = (r: number, c: number): boolean =>
      !isSubtotalCell(r, c) && this.backend.getCellSnapshot(sheetIdx, r, c).valueKind === 'number';
    const isBlank = (r: number, c: number): boolean =>
      this.backend.getCellSnapshot(sheetIdx, r, c).valueKind === 'empty';

    const pr = ic.currentPrimaryRange;
    const merge = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col);
    const isSingleMerge =
      merge !== null &&
      pr !== null &&
      pr.startRow === merge.startRow &&
      pr.endRow === merge.endRow &&
      pr.startCol === merge.startCol &&
      pr.endCol === merge.endCol;
    const isMulti =
      !isSingleMerge &&
      pr !== null &&
      ic.currentScope === 'cells' &&
      (pr.endRow > pr.startRow || pr.endCol > pr.startCol);

    if (isMulti && pr) {
      this.fillMultiCellQuickSum(sheetIdx, pr, isBlank);
      return;
    }

    let rangeRef = '';
    if (ac.row > 0 && isSummableNum(ac.row - 1, ac.col)) {
      let top = ac.row - 1;
      while (top > 0 && isSummableNum(top - 1, ac.col)) top -= 1;
      const colL = colIndexToLetters(ac.col);
      rangeRef = `${colL}${top + 1}:${colL}${ac.row}`;
    } else if (ac.col > 0 && isSummableNum(ac.row, ac.col - 1)) {
      let left = ac.col - 1;
      while (left > 0 && isSummableNum(ac.row, left - 1)) left -= 1;
      const rowNum = ac.row + 1;
      rangeRef = `${colIndexToLetters(left)}${rowNum}:${colIndexToLetters(ac.col - 1)}${rowNum}`;
    }

    const draft = `=SUM(${rangeRef})`;
    const selStart = 5;
    const selEnd = 5 + rangeRef.length;
    ic.applyInlineEditText(draft, selEnd, 'enter');
    if (this.mirrorEl) {
      this.mirrorEl.selectionStart = selStart;
      this.mirrorEl.selectionEnd = selEnd;
      this.mirrorEl.setSelectionRange?.(selStart, selEnd);
    }
    this.hideAutocomplete();
    this.refreshFormulaAssist(draft, selEnd, true);
  }

  private fillMultiCellQuickSum(
    sheetIdx: number,
    pr: CellRange,
    isBlank: (r: number, c: number) => boolean,
  ): void {
    const ic = this.inputController;
    if (!ic) return;
    const now = Date.now();
    if (pr.endRow > pr.startRow) {
      const rowIsBlank = (r: number): boolean => {
        for (let c = pr.startCol; c <= pr.endCol; c++) {
          if (!isBlank(r, c)) return false;
        }
        return true;
      };
      const dataEndRow = rowIsBlank(pr.endRow) ? pr.endRow - 1 : pr.endRow;
      // Like Excel, the totals go to the first blank row below, never over existing cells.
      let sumRow = dataEndRow + 1;
      while (sumRow < EXCEL_MAX_ROWS && !rowIsBlank(sumRow)) sumRow += 1;
      if (sumRow >= EXCEL_MAX_ROWS || dataEndRow < pr.startRow) return;
      this.edit((b) =>
        b.batch(() => {
          for (let c = pr.startCol; c <= pr.endCol; c++) {
            const colL = colIndexToLetters(c);
            b.setCellInput(
              sheetIdx,
              sumRow,
              c,
              `=SUM(${colL}${pr.startRow + 1}:${colL}${dataEndRow + 1})`,
              now,
            );
          }
        }),
      );
      ic.selectRange(
        { startRow: sumRow, startCol: pr.startCol, endRow: sumRow, endCol: pr.endCol },
        { row: sumRow, col: pr.startCol },
        false,
      );
      this.syncDomChrome();
      this.renderer?.invalidate();
      return;
    }
    const dataEndCol = isBlank(pr.startRow, pr.endCol) ? pr.endCol - 1 : pr.endCol;
    let sumCol = dataEndCol + 1;
    while (sumCol < EXCEL_MAX_COLS && !isBlank(pr.startRow, sumCol)) sumCol += 1;
    if (sumCol >= EXCEL_MAX_COLS || dataEndCol < pr.startCol) return;
    const rowNum = pr.startRow + 1;
    const formula = `=SUM(${colIndexToLetters(pr.startCol)}${rowNum}:${colIndexToLetters(dataEndCol)}${rowNum})`;
    this.edit((b) => b.setCellInput(sheetIdx, pr.startRow, sumCol, formula, now));
    ic.selectCell(pr.startRow, sumCol, false);
    this.syncDomChrome();
    this.renderer?.invalidate();
  }

  private deleteShownRows(range: CellRange): void {
    this.edit((b) => deleteVisibleRows(b, b.getActiveSheetIndex(), range));
  }

  private runStructuralInsertOrDelete(isInsert: boolean): void {
    const ic = this.inputController;
    const pr = ic?.currentPrimaryRange;
    if (!ic || !pr || this.readOnly || ic.currentScope === 'all') return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const applyAxis = (axis: 'row' | 'col'): void => {
      const now = Date.now();
      if (axis === 'row' && !isInsert) {
        this.deleteShownRows(pr);
      } else {
        this.edit((b) => {
          if (axis === 'row') {
            b.insertRows(sheetIdx, pr.startRow, pr.endRow - pr.startRow + 1, now);
          } else {
            const count = pr.endCol - pr.startCol + 1;
            if (isInsert) b.insertCols(sheetIdx, pr.startCol, count, now);
            else b.deleteCols(sheetIdx, pr.startCol, count, now);
          }
        });
      }
      this.syncDomChrome();
      this.renderer?.invalidate();
    };
    if (ic.currentScope === 'whole-rows') {
      applyAxis('row');
      return;
    }
    if (ic.currentScope === 'whole-cols') {
      applyAxis('col');
      return;
    }
    const msg = this.controller.messages;
    const host = this.featureHost();
    const dialogTitle = isInsert
      ? host.say({ vi: 'Chèn', en: 'Insert', zh: '插入' })
      : host.say({ vi: 'Xóa', en: 'Delete', zh: '删除' });
    let choice!: { readonly value: string };
    this.openDialog({
      title: dialogTitle,
      okLabel: dialogTitle,
      widthPx: 300,
      build(form) {
        choice = form.choice(
          host.say({ vi: 'Phạm vi tác động', en: 'Scope', zh: '作用范围' }),
          [
            ['row', isInsert ? msg.insertRowAbove : msg.deleteRow],
            ['col', isInsert ? msg.insertColLeft : msg.deleteCol],
          ],
          'row',
        );
      },
      submit() {
        applyAxis(choice.value === 'col' ? 'col' : 'row');
      },
    });
  }

  private buildFormatCellsNumberOptions(
    st: ReturnType<SheetBackend['getCellSnapshot']>['style'],
    host: ReturnType<RSpreadsheetElement['featureHost']>,
  ): { readonly initFmtKey: string; readonly initCustomCode: string; readonly fmtOptions: [string, string][] } {
    const msg = this.controller.messages;
    const customLabel = host.say({
      vi: 'Tùy chỉnh (mã định dạng)',
      en: 'Custom (format code)',
      zh: '自定义（格式代码）',
    });
    const preset: [string, string][] = [
      ['general', msg.fmtGeneral],
      ['number', msg.fmtNumber],
      ['currency', msg.fmtCurrency],
      ['percent', msg.fmtPercent],
      ['date', msg.fmtDate],
      ['text', msg.fmtText],
      ['custom', customLabel],
    ];
    const code = st.numberFormatCode ?? '';
    if (st.checkbox) {
      const keepLabel = host.say({
        vi: 'Hộp kiểm (giữ nguyên)',
        en: 'Checkbox (keep current)',
        zh: '复选框（保持当前）',
      });
      return {
        initFmtKey: '__keep__',
        initCustomCode: code,
        fmtOptions: [['__keep__', keepLabel], ...preset],
      };
    }
    const hasNonPresetCode =
      code.length > 0 && code !== '#,##0.00' && code !== '0.00%' && code !== '@';
    if (hasNonPresetCode || (Boolean(st.numberFormat) && !preset.some(([k]) => k === st.numberFormat))) {
      return {
        initFmtKey: 'custom',
        initCustomCode: code || '#,##0.00',
        fmtOptions: preset,
      };
    }
    return {
      initFmtKey: st.numberFormat ?? 'general',
      initCustomCode: code || '#,##0.00',
      fmtOptions: preset,
    };
  }

  private formatCellSamplePreview(
    snap: ReturnType<SheetBackend['getCellSnapshot']>,
    fmtKey: string,
    customCode: string,
  ): string {
    const locale = this.controller.locale;
    const sampleNum =
      typeof snap.rawValue === 'number' && Number.isFinite(snap.rawValue)
        ? snap.rawValue
        : 1234.56;
    const baseText = snap.displayText || (typeof snap.rawValue === 'number' ? String(snap.rawValue) : '1234.56');
    if (fmtKey === '__keep__') return snap.displayText || 'TRUE';
    if (fmtKey === 'general') {
      return typeof snap.rawValue === 'number'
        ? formatNumberForLocale(snap.rawValue, locale, { useGrouping: false, maxFractionDigits: 6 })
        : baseText;
    }
    if (fmtKey === 'number') {
      return formatNumberForLocale(sampleNum, locale, {
        useGrouping: true,
        minFractionDigits: 2,
        maxFractionDigits: 2,
      });
    }
    if (fmtKey === 'currency') {
      const numStr = formatNumberForLocale(Math.round(sampleNum), locale, {
        useGrouping: true,
        maxFractionDigits: 0,
      });
      return this.isVietnamese ? `${numStr} ₫` : this.isChinese ? `¥${numStr}` : `$${numStr}`;
    }
    if (fmtKey === 'percent') {
      return `${formatNumberForLocale(sampleNum * 100, locale, {
        useGrouping: true,
        minFractionDigits: 1,
        maxFractionDigits: 2,
      })}%`;
    }
    if (fmtKey === 'date') {
      return this.isVietnamese ? '30/12/2026' : '2026-12-30';
    }
    if (fmtKey === 'text') {
      return snap.editText || baseText;
    }
    const code = customCode.trim();
    if (!code) return baseText;
    if (code === '@') return snap.editText || baseText;
    if (/yyyy/i.test(code) || /dd[/-]mm/i.test(code)) {
      return /dd\/mm\/yyyy/i.test(code) ? '30/12/2026' : '2026-12-30';
    }
    if (code.includes('%')) {
      const decMatch = /\.(0+)/.exec(code);
      const dec = decMatch ? decMatch[1]!.length : 0;
      return `${formatNumberForLocale(sampleNum * 100, locale, {
        useGrouping: code.includes(','),
        minFractionDigits: dec,
        maxFractionDigits: dec,
      })}%`;
    }
    const decMatch = /\.(0+|#+)/.exec(code);
    const minDec = decMatch ? (decMatch[1]!.match(/0/g)?.length ?? 0) : 0;
    const maxDec = decMatch ? decMatch[1]!.length : 0;
    return formatNumberForLocale(sampleNum, locale, {
      useGrouping: code.includes(','),
      minFractionDigits: minDec,
      maxFractionDigits: Math.max(minDec, maxDec),
    });
  }

  private openFormatCellsDialog(): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac || this.readOnly) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const st = snap.style;
    const msg = this.controller.messages;
    const host = this.featureHost();
    const { initFmtKey, initCustomCode, fmtOptions } = this.buildFormatCellsNumberOptions(st, host);
    const initAlign = st.hAlign ?? 'general';
    const initVAlign = st.vAlign ?? 'middle';
    const initWrap = Boolean(st.wrap);
    const initBold = Boolean(st.bold);
    const initItalic = Boolean(st.italic);
    const initUnder = Boolean(st.underline);
    const initStrike = Boolean(st.strike);

    let fmtSel!: HTMLSelectElement;
    let customCodeInput!: HTMLInputElement;
    let alignSel!: HTMLSelectElement;
    let vAlignSel!: HTMLSelectElement;
    let wrapCb!: HTMLInputElement;
    let boldCb!: HTMLInputElement;
    let italicCb!: HTMLInputElement;
    let underCb!: HTMLInputElement;
    let strikeCb!: HTMLInputElement;

    this.openDialog({
      title: host.say({ vi: 'Định dạng ô', en: 'Format Cells', zh: '设置单元格格式' }),
      widthPx: 400,
      build: (form) => {
        const sampleBox = document.createElement('div');
        sampleBox.className = 'rs-format-sample-box';
        const sampleLbl = document.createElement('span');
        sampleLbl.textContent = host.say({ vi: 'Mẫu xem trước', en: 'Sample', zh: '示例' });
        const sampleVal = document.createElement('span');
        sampleVal.className = 'rs-format-sample-val rs-tabular-nums';
        sampleBox.append(sampleLbl, sampleVal);
        form.body.appendChild(sampleBox);

        fmtSel = form.select(msg.numberFormat, fmtOptions, initFmtKey);
        const customGroup = form.group();
        customCodeInput = customGroup.form.text(
          host.say({
            vi: 'Mã định dạng tùy chỉnh',
            en: 'Custom format code',
            zh: '自定义格式代码',
          }),
          '#,##0.00',
        );
        customCodeInput.value = initCustomCode;
        customGroup.element.hidden = initFmtKey !== 'custom';

        const refreshSample = (): void => {
          customGroup.element.hidden = fmtSel.value !== 'custom';
          sampleVal.textContent = this.formatCellSamplePreview(
            snap,
            fmtSel.value,
            customCodeInput.value,
          );
        };
        fmtSel.addEventListener('change', refreshSample);
        customCodeInput.addEventListener('input', refreshSample);
        refreshSample();

        form.row((alignRow) => {
          alignSel = alignRow.select(
            host.say({ vi: 'Căn ngang', en: 'Horizontal alignment', zh: '水平对齐' }),
            [
              ['general', msg.fmtGeneral],
              ['left', msg.alignLeft],
              ['center', msg.alignCenter],
              ['right', msg.alignRight],
            ],
            initAlign,
          );
          vAlignSel = alignRow.select(
            host.say({ vi: 'Căn dọc', en: 'Vertical alignment', zh: '垂直对齐' }),
            [
              ['top', msg.vAlignTop],
              ['middle', msg.vAlignMiddle],
              ['bottom', msg.vAlignBottom],
            ],
            initVAlign,
          );
        });

        // Preserve exact checkbox indices [0..4] (`Wrap`, `Bold`, `Italic`, `Underline`, `Strikethrough`)
        wrapCb = form.check(msg.wrapText, initWrap);
        form.row((styleRow1) => {
          boldCb = styleRow1.check(stripTrailingShortcut(msg.bold), initBold);
          italicCb = styleRow1.check(stripTrailingShortcut(msg.italic), initItalic);
        });
        form.row((styleRow2) => {
          underCb = styleRow2.check(stripTrailingShortcut(msg.underline), initUnder);
          strikeCb = styleRow2.check(msg.strikethrough, initStrike);
        });
      },
      submit: () => {
        const patch: { -readonly [K in keyof CellStylePatch]?: CellStylePatch[K] } = {};
        if (fmtSel.value === 'custom') {
          const nextCode = customCodeInput.value.trim();
          if (fmtSel.value !== initFmtKey || (nextCode && nextCode !== (st.numberFormatCode ?? ''))) {
            if (nextCode) {
              patch.checkbox = false;
              patch.numberFormatCode = nextCode;
            }
          }
        } else if (fmtSel.value !== initFmtKey && fmtSel.value !== '__keep__') {
          patch.checkbox = false;
          patch.numberFormat = fmtSel.value as NonNullable<CellStylePatch['numberFormat']>;
        }
        if (alignSel.value !== initAlign) {
          patch.hAlign = alignSel.value as NonNullable<CellStylePatch['hAlign']>;
        }
        if (vAlignSel.value !== initVAlign) {
          patch.vAlign = vAlignSel.value as NonNullable<CellStylePatch['vAlign']>;
        }
        if (wrapCb.checked !== initWrap) patch.wrap = wrapCb.checked;
        if (boldCb.checked !== initBold) patch.bold = boldCb.checked;
        if (italicCb.checked !== initItalic) patch.italic = italicCb.checked;
        if (underCb.checked !== initUnder) patch.underline = underCb.checked;
        if (strikeCb.checked !== initStrike) patch.strike = strikeCb.checked;
        if (Object.keys(patch).length > 0) this.applyStyleToSelection(patch);
      },
    });
  }

  private buildUiSlotContext(): UiSlotActionContext {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const sheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    const ac = this.inputController?.currentActiveCell ?? { row: 0, col: 0 };
    const sel = this.inputController?.currentPrimaryRange ?? {
      startRow: ac.row,
      startCol: ac.col,
      endRow: ac.row,
      endCol: ac.col,
    };
    return {
      sheetId,
      activeCell: ac,
      selection: sel,
      themeMode: this.controller.effectiveThemeMode,
      localeId: this.controller.locale,
      executeCommand: (cmdId) => {
        if (cmdId === 'undo' || cmdId === 'redo') this.stepHistory(cmdId === 'redo');
        else if (cmdId === 'print') this.requestPrint();
        this.renderer?.invalidate();
      },
    };
  }
}

/** Constructed style sheets keep working under a CSP without `'unsafe-inline'`. */
function applyShadowCss(shadow: ShadowRoot, css: string): void {
  const view = shadow.ownerDocument.defaultView;
  if (view && 'adoptedStyleSheets' in shadow && 'replaceSync' in view.CSSStyleSheet.prototype) {
    const sheet = new view.CSSStyleSheet();
    sheet.replaceSync(css);
    shadow.adoptedStyleSheets = [...shadow.adoptedStyleSheets, sheet];
    return;
  }
  const style = shadow.ownerDocument.createElement('style');
  style.textContent = css;
  shadow.appendChild(style);
}

function setChildren(el: HTMLElement, ...nodes: (Node | string)[]): void {
  if (typeof el.replaceChildren === 'function') {
    el.replaceChildren(...nodes);
  } else {
    el.innerHTML = '';
    if (nodes.length > 0) el.append(...nodes);
  }
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, i) => byte === b[i]);
}

/**
 * Idempotently registers `<r-spreadsheet>` in `customElements` when running in a browser DOM.
 */
export function defineSpreadsheetElement(tagName = 'r-spreadsheet'): boolean {
  if (
    typeof customElements === 'undefined' ||
    typeof HTMLElement === 'undefined'
  ) {
    return false;
  }
  if (!customElements.get(tagName)) {
    customElements.define(tagName, RSpreadsheetElement);
    return true;
  }
  return false;
}

// Auto-register `<r-spreadsheet>` when imported in a browser environment.
defineSpreadsheetElement('r-spreadsheet');
