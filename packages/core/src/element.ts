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
  formatNumberForLocale,
  type ClipboardSerializedPayload,
  type SupportedLocaleId,
} from './clipboard.js';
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
import { CanvasViewportRenderer } from './canvas-renderer.js';
import { CellPrompt } from './cell-prompt.js';
import { filterRange } from './features/data-range.js';
import { showDialog, type DialogSpec } from './features/dialog.js';
import { conditionEntry, openCondition } from './features/filter.js';
import { FILL_OPTIONS } from './features/fill.js';
import { canFollow, findPlace, type Place } from './features/links.js';
import { quickSort } from './features/sort.js';
import { validationAlertDialog } from './features/validation-alert.js';
import {
  featureById,
  featuresFor,
  type Feature,
  type FeatureHost,
  type FeatureMenu,
} from './features/index.js';
import type { HyperlinkTarget } from './rules.js';
import {
  SpreadsheetInputController,
  neighbourSheet,
  toggleFormulaReferenceLock,
  type FillAction,
  type GridKeyEventLike,
  type InputSelectionAndEditSnapshot,
  type SelectionInfo,
} from './input-controller.js';
import {
  DEFAULT_PRINT_PAGE_SETUP,
  defaultPrintFooterTemplate,
  generatePrintDocumentHtml,
  paginateSheetForPrint,
  printVectorHtmlInIframe,
  type PrintFitMode,
  type PrintOrientation,
  type PrintPageSetup,
  type PrintPaperSize,
} from './print.js';
import {
  SWATCH_COLORS_FILL,
  SWATCH_COLORS_TEXT,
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
  type ChromeMessages,
} from './chrome.js';
import type { FormulaParameterHint } from './formula-catalog.js';
import {
  getFormulaRefColor,
  parseFormulaReferences,
  type FormulaRefHighlight,
  type FormulaRefToken,
} from './formula-refs.js';
import {
  renderSpreadsheetRibbon,
  syncLanCtaButtonDom,
  type HostActionId,
  type HostLanState,
  type PluginToolbarButtonSpec,
  type RibbonTabId,
  type ScrollableStripBinding,
} from './ribbon-builder.js';
import {
  resolveRibbonDensityTier,
} from './ribbon-overflow.js';
import {
  FONT_SIZE_STEPS,
  type HostFileMenuItem,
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

export type ThemePreference = 'light' | 'dark' | 'auto';
export type ElementDisplayMode = GridDisplayMode | 'viewer';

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
  private hasCustomFooterTemplate = false;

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
    this._locale = options.locale ?? 'vi-VN';
    this._printSetup = {
      ...DEFAULT_PRINT_PAGE_SETUP,
      footerTemplate: defaultPrintFooterTemplate(this._locale),
    };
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
    this._locale = localeId;
    if (!this.hasCustomFooterTemplate) {
      this._printSetup = {
        ...this._printSetup,
        footerTemplate: defaultPrintFooterTemplate(this._locale),
      };
    }
    this._backend.setLocale(localeId);
    this.onUiInvalidate?.();
  }

  updatePrintSetup(patch: Partial<PrintPageSetup>): PrintPageSetup {
    if (patch.footerTemplate !== undefined) {
      this.hasCustomFooterTemplate = true;
    }
    this._printSetup = {
      ...this._printSetup,
      ...patch,
      marginsMm: patch.marginsMm
        ? { ...this._printSetup.marginsMm, ...patch.marginsMm }
        : this._printSetup.marginsMm,
    };
    this.onUiInvalidate?.();
    return this._printSetup;
  }

  /** Generates paginated vector print HTML that ALWAYS ignores Dark Mode (`#FFFFFF` bg, `#22252A` ink). */
  generatePrintHtml(workbookTitle = 'RSpreadsheet', setupOverride?: Partial<PrintPageSetup>): string {
    const sheetIdx = this._backend.getActiveSheetIndex();
    const snap = this._backend.getPrintSheetSnapshot(sheetIdx, workbookTitle);
    const effectiveSetup = setupOverride
      ? { ...this._printSetup, ...setupOverride }
      : this._printSetup;
    return generatePrintDocumentHtml(snap, effectiveSetup, {
      activeUiTheme: this.effectiveThemeMode,
      locale: this._locale,
    });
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
  runSearch(query: string, matchCase = false): {
    readonly generation: number;
    readonly matches: readonly CellCoord[];
  } {
    const generation = ++this.searchGeneration;
    const sheetIdx = this._backend.getActiveSheetIndex();
    const matches = this._backend.findMatches(sheetIdx, query, matchCase);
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
        .catch(() => {});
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
      const { LanCollabClient } = await import('@rspreadsheet/collab');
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

/** Portable view snapshot of a document tab (active sheet, per-sheet scroll, zoom, selection & edit draft). */
export interface SpreadsheetViewState {
  readonly activeSheetIndex: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly zoom: number;
  readonly sheetScrolls: Readonly<Record<number, { readonly scrollX: number; readonly scrollY: number }>>;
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
  private cellPrompt: CellPrompt | null = null;
  private canvasEl: HTMLCanvasElement | null = null;
  private mirrorEl: HTMLTextAreaElement | null = null;
  private ariaLiveEl: HTMLDivElement | null = null;
  private ariaCellEl: HTMLDivElement | null = null;
  private tabsStripEl: HTMLDivElement | null = null;
  private allSheetsBtnEl: HTMLButtonElement | null = null;
  private addSheetBtnEl: HTMLButtonElement | null = null;
  private statusRightEl: HTMLDivElement | null = null;
  private statusStaleChipEl: HTMLSpanElement | null = null;
  private statusSyncChipEl: HTMLSpanElement | null = null;
  private statusPeerPillsEl: HTMLSpanElement | null = null;
  private statusAggGroupEl: HTMLSpanElement | null = null;
  private statusAggTextEl: HTMLSpanElement | null = null;
  private statusPluginWidgetsEl: HTMLSpanElement | null = null;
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
  private darkMediaQuery: MediaQueryList | null = null;
  private reducedMotionQuery: MediaQueryList | null = null;
  private readonly cleanupFns: (() => void)[] = [];
  private activeFormulaResizeCleanup: (() => void) | null = null;
  private activeTabDragCleanup: (() => void) | null = null;
  private activeCanvasDragCleanup: (() => void) | null = null;
  private cachedStageWidth = 0;
  private cachedStageHeight = 0;
  private animationsPaused = false;
  private focusCrosshairEnabled = false;
  private ribbonActiveTab: RibbonTabId = 'home';
  private ribbonCollapsedState = false;
  private hostLanState: HostLanState = { active: false, peers: 0 };
  private customHostFileMenuItems: readonly HostFileMenuItem[] = [];
  private lastRenderedHideAppActions = false;
  private lastRenderedHostActions = false;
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
  private lastParamHintKey = '';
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
  private pendingTabRefreshAfterRename = false;
  private chromeSyncQueued = false;
  private handlingFallbackCopy = false;
  private loadBytesGeneration = 0;
  private loadBytesIndicatorActive = false;
  private activeSaveWarningCancel: (() => void) | null = null;
  private readonly sheetScrollById = new Map<number, { scrollX: number; scrollY: number }>();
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

  private syncReadOnly(): void {
    this.controller.readOnly = this.hasAttribute('readonly') || this.isViewerMode;
    this.inputController?.setReadOnly(this.readOnly);
    if (this.formulaInputEl) this.formulaInputEl.readOnly = this.readOnly;
    for (const control of this.editControls) control.disabled = this.readOnly;
    if (this.readOnly) {
      this.closeFloatingMenus(false);
      if (this.activeTabRename) {
        this.activeTabRename = null;
        this.pendingTabRefreshAfterRename = false;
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
      this.pendingTabRefreshAfterRename = false;
    }

    this.controller.backend = next;

    this.sheetScrollById.clear();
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
    if (prevKind !== next.kind || this.toolbarCmdButtons.size === 0) {
      this.rebuildToolbarDom();
    }
    this.syncToolbarActiveStates();
    this.syncDomChrome();
    this.syncNote();
    this.cellPrompt?.update();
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
   * Commits any active inline cell or Formula Bar edit before saving/closing.
   * Returns `true` when idle or committed cleanly, `false` when Data Validation blocked commit.
   */
  commitActiveEdit(): boolean {
    if (!this.inputController?.isEditing) return true;
    if (
      this.formulaInputEl &&
      this.shadowRoot?.activeElement === this.formulaInputEl
    ) {
      this.inputController.setDraftFromFormulaBar(this.formulaInputEl.value);
    }
    this.hideAutocomplete();
    this.inputController.commitEdit();
    return !this.inputController.isEditing;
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

  get ariaActiveCellElement(): HTMLDivElement | null {
    return this.ariaCellEl;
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

  /** Whether Group 7 host-level app actions (Open, Save, Print, LAN Share, Theme) & internal Ctrl+P modal are hidden. */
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

  /** Whether host-delegated File / Save / Print / LAN actions remain visible in Tier 2 and emit `rs-host-action`. */
  get hostActions(): boolean {
    return this.hasAttribute('host-actions');
  }

  set hostActions(value: boolean) {
    if (value) this.setAttribute('host-actions', '');
    else this.removeAttribute('host-actions');
  }

  /** Currently selected Ribbon category tab (`home` | `insert` | `page-layout` | `formulas` | `data` | `view`). */
  get activeRibbonTab(): RibbonTabId {
    return this.ribbonActiveTab;
  }

  set activeRibbonTab(tab: RibbonTabId) {
    if (this.ribbonActiveTab === tab && !this.ribbonCollapsedState) return;
    const wasCollapsed = this.ribbonCollapsedState;
    this.ribbonActiveTab = tab;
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
    const next = Boolean(collapsed);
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

  /** Synchronizes external host LAN collaboration state onto Tier 2's primary LAN Share CTA without rebuilding the Ribbon. */
  setHostLanState(state: HostLanState): void {
    this.hostLanState = {
      active: Boolean(state.active),
      peers: typeof state.peers === 'number' && Number.isFinite(state.peers) ? state.peers : 0,
    };
    const lanBtn = this.toolbarCmdButtons.get('share-lan');
    if (lanBtn && lanBtn.classList.contains('rs-lan-cta-btn')) {
      syncLanCtaButtonDom(lanBtn, this.hostLanState, this.controller.messages);
    }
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
    this.activeTabDragCleanup?.();
    this.activeTabDragCleanup = null;
    this.activeCanvasDragCleanup?.();
    this.activeCanvasDragCleanup = null;
    this.lastTabsStructureKey = '';
    this.lastTabsActiveIdx = -1;
    this.lastTabsPeersKey = '';
    this.renderedTabButtons.length = 0;
    this.activeTabRename = null;
    this.pendingTabRefreshAfterRename = false;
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
        const loc: SupportedLocaleId = newValue && newValue.trim().length > 0 ? newValue.trim() : 'vi-VN';
        this.controller.setLocale(loc);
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
  /** Maximum raw input buffer size (`128 MiB`), matching WASM & Desktop SharedBuffer caps. */
  static readonly MAX_IMPORT_FILE_BYTES = 128 * 1024 * 1024;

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
    this.renderer?.renderNow();
  }

  async saveXlsx(): Promise<Uint8Array> {
    return this.backend.saveXlsx();
  }

  /** Exports flat hydrated `RSWB\x01` bytes (falling back to `saveXlsx()` if unsupported by custom backend). */
  async exportRswb(): Promise<Uint8Array> {
    if (typeof this.backend.exportRswb === 'function') {
      return this.backend.exportRswb();
    }
    return this.backend.saveXlsx();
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

  generatePrintHtml(setupOverride?: Partial<PrintPageSetup>): string {
    return this.controller.generatePrintHtml(
      this.getAttribute('title') || 'RSpreadsheet',
      setupOverride,
    );
  }

  openPrintPreview(): void {
    this.showPrintPreviewDialog();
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

  /**
   * Emits a cancelable `rs-print-request` event for outer hosts (e.g. Desktop shell).
   * Returns `true` when handled (either by a listener calling `preventDefault()` or by opening core's Print Preview),
   * or `false` when `hide-app-actions` suppresses core's internal dialog without a listener intercepting.
   */
  private requestPrint(triggerBtn?: HTMLElement): boolean {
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
    if (this.hideAppActions) {
      return false;
    }
    this.showPrintPreviewDialog(triggerBtn);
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
              this.isVietnamese
                ? `Tham chiếu "${rawText}" không hợp lệ.`
                : this.isChinese
                  ? `引用“${rawText}”无效。`
                  : `Reference "${rawText}" is not valid.`,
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
    formulaInput.addEventListener('click', () => {
      if (this.inputController?.isEditing || formulaInput.value.trimStart().startsWith('=')) {
        syncFormulaAssist();
      }
    });
    formulaInput.addEventListener('blur', () => {
      if (!this.inputController?.isEditing) {
        this.clearFormulaAssist();
        this.hideAutocomplete();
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

    const errorBannerRetryBtn = document.createElement('button');
    errorBannerRetryBtn.type = 'button';
    errorBannerRetryBtn.className = 'rs-btn';
    errorBannerRetryBtn.textContent = this.controller.messages.syncRetryRejected;
    errorBannerRetryBtn.addEventListener('click', () => {
      if (rejectedActionBusy) return;
      setRejectedActionsBusy(true);
      void this.controller
        .requeueRejectedCollabChanges()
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

    const errorBannerDiscardBtn = document.createElement('button');
    errorBannerDiscardBtn.type = 'button';
    errorBannerDiscardBtn.className = 'rs-btn';
    errorBannerDiscardBtn.textContent = this.controller.messages.syncDiscardRejected;
    errorBannerDiscardBtn.addEventListener('click', () => {
      if (rejectedActionBusy) return;
      setRejectedActionsBusy(true);
      void this.controller
        .discardRejectedCollabChanges()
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

    errorBannerActions.append(errorBannerRetryBtn, errorBannerDiscardBtn);

    const errorBannerClose = document.createElement('button');
    errorBannerClose.type = 'button';
    errorBannerClose.className = 'rs-btn rs-error-banner-close';
    errorBannerClose.title = this.controller.messages.close;
    errorBannerClose.setAttribute('aria-label', this.controller.messages.close);
    errorBannerClose.innerHTML = renderIconSvg('x', { size: 15 });
    errorBannerClose.addEventListener('click', () => {
      this.dismissErrorBanner();
      this.mirrorEl?.focus({ preventScroll: true });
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
    mirror.addEventListener('click', syncInlineAssist);
    this.mirrorEl = mirror;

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
        },
        onEditDraftChange: (draftText, isEditing, caretPos) => {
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
        onRequestPrint: () => this.requestPrint(),
        onRequestFilterPopup: (col, rect) => {
          if (this.readOnly) return;
          const pos = this.stageToRootCoords(rect.x, rect.y + 4);
          this.showFilterPopup(col, pos.x, pos.y);
        },
        onRequestContextMenu: (info) => {
          const pos = this.stageToRootCoords(info.clientX, info.clientY);
          this.showContextMenu(info.target, pos.x, pos.y, info.row, info.col);
        },
        onRequestCommand: (id) => {
          const feature = featureById(id);
          const host = this.featureHost();
          if (!feature || (this.readOnly && feature.edits)) return;
          if (feature.isSupported?.(this.backend) === false || feature.isEnabled?.(host) === false) return;
          feature.run(host);
        },
        onFilled: (fill) => this.showFillOptions(fill),
        onFormatPainterChange: () => this.syncToolbarActiveStates(),
        onSheetSwitched: () => {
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

  /** Switches sheets directly without committing while cross-sheet Point Mode can accept a reference. */
  private switchSheetOrPointMode(targetSheetIdx: number): void {
    const curSheetIdx = this.backend.getActiveSheetIndex();
    if (targetSheetIdx === curSheetIdx) return;
    const rememberAndApplySheetScroll = (fromIdx: number, toIdx: number): void => {
      const sheets = this.backend.listSheets();
      const vp = this.renderer?.viewport;
      const fromId = sheets[fromIdx]?.id;
      if (vp && typeof fromId === 'number') {
        this.sheetScrollById.set(fromId, { scrollX: vp.scrollX, scrollY: vp.scrollY });
      }
      const toId = sheets[toIdx]?.id;
      const saved = typeof toId === 'number' ? this.sheetScrollById.get(toId) : undefined;
      this.renderer?.setViewport(
        { scrollX: saved?.scrollX ?? 0, scrollY: saved?.scrollY ?? 0 },
        false,
      );
    };
    if (this.inputController?.canPointModeAcceptReference()) {
      rememberAndApplySheetScroll(curSheetIdx, targetSheetIdx);
      this.backend.setActiveSheetIndex(targetSheetIdx);
      this.syncDomChrome();
      this.inputController.repositionTextareaMirror();
      this.syncNote();
      const fbFocused = this.shadowRoot?.activeElement === this.formulaInputEl;
      const draft = fbFocused
        ? (this.formulaInputEl?.value ?? '')
        : (this.mirrorEl?.value ?? this.formulaInputEl?.value ?? '');
      const caret = fbFocused
        ? (this.formulaInputEl?.selectionStart ?? draft.length)
        : (this.mirrorEl?.selectionStart ?? draft.length);
      this.refreshFormulaAssist(draft, caret, true);
      this.renderer?.renderNow();
      return;
    }
    this.afterEdit(() => {
      rememberAndApplySheetScroll(this.backend.getActiveSheetIndex(), targetSheetIdx);
      this.backend.setActiveSheetIndex(targetSheetIdx);
      this.syncDomChrome();
      this.inputController?.repositionTextareaMirror();
      this.syncNote();
      this.renderer?.renderNow();
    });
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
    const label = this.isVietnamese ? 'Tùy chọn điền' : this.isChinese ? '填充选项' : 'Fill options';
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
          label: this.isVietnamese ? text.vi : this.isChinese ? (text.zh ?? text.en) : text.en,
          run: () => {
            this.edit((b) => b.undo(Date.now()));
            this.edit((b) => b.fillRange(fill.sheet, fill.source, fill.target, Date.now(), mode));
            this.showFillOptions(fill);
          },
        })),
        button,
      ),
    );
    const { right, bottom } = this.stageRect(fill.target);
    const clientWidth = this.cachedStageWidth || this.canvasStageEl.clientWidth;
    const clientHeight = this.cachedStageHeight || this.canvasStageEl.clientHeight;
    button.style.left = `${Math.min(clientWidth - 36, right + 6)}px`;
    button.style.top = `${Math.min(clientHeight - 36, bottom + 6)}px`;
    this.fillOptionsEl?.remove();
    this.fillOptionsEl = button;
    this.canvasStageEl.append(button);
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
    if (this.readOnly) {
      return this.isVietnamese
        ? 'Bấm để mở liên kết'
        : this.isChinese
          ? '点击打开链接'
          : 'Click to open the link';
    }
    return this.isVietnamese
      ? 'Ctrl + bấm để mở liên kết'
      : this.isChinese
        ? '按住 Ctrl 并点击打开链接'
        : 'Ctrl + click to open the link';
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
      const actualMib = Number.isFinite(actualBytes)
        ? (actualBytes / (1024 * 1024)).toFixed(1)
        : '>128';
      const maxMib = Math.round(maxBytes / (1024 * 1024)).toString();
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
                if (!m) return 1536 * 1024 * 1024;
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
    return detail === fallbackGuidance ? detail : `${fallbackGuidance} (${detail})`;
  }

  /** Translates structured `[WASM_*]` engine diagnostics into `vi-VN`, `en-US`, or `zh-CN`. */
  private localizeEngineMessage(message: string): string {
    return localizeWasmEngineErrorMessage(message, this.controller.locale);
  }

  private get isVietnamese(): boolean {
    return this.controller.locale.toLowerCase().startsWith('vi');
  }

  private get isChinese(): boolean {
    return this.controller.locale.toLowerCase().startsWith('zh');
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

    canvas.addEventListener('pointerdown', (e) => {
      this.closeFloatingMenus();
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
          const supportsPointer = typeof PointerEvent !== 'undefined';
          if (supportsPointer) {
            window.addEventListener('pointermove', onWinMove);
            window.addEventListener('pointerup', onWinEnd);
            window.addEventListener('pointercancel', onWinEnd);
          } else {
            window.addEventListener('mousemove', onWinMove);
            window.addEventListener('mouseup', onWinEnd);
          }
          this.activeCanvasDragCleanup = () => {
            if (supportsPointer) {
              window.removeEventListener('pointermove', onWinMove);
              window.removeEventListener('pointerup', onWinEnd);
              window.removeEventListener('pointercancel', onWinEnd);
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
    canvas.addEventListener('pointerup', onPointerEnd);
    canvas.addEventListener('pointercancel', onPointerEnd);
    canvas.addEventListener('lostpointercapture', (e) => {
      if (!primaryDragging) {
        this.inputController?.handlePointerUp();
        return;
      }
      onPointerEnd(e);
    });

    stage.addEventListener(
      'wheel',
      (e) => {
        if (!this.renderer) return;
        if (e.ctrlKey || e.metaKey) {
          e.preventDefault();
          if (e.deltaY !== 0) {
            const curPct = Math.round((this.renderer.viewport.zoom ?? 1) * 100);
            const deltaPct = e.deltaY < 0 ? 10 : -10;
            this.setZoomPercent(Math.round((curPct + deltaPct) / 10) * 10);
          }
          return;
        }
        const vp = this.renderer.viewport;
        const zoom = vp.zoom ?? 1;
        // Firefox reports lines for a mouse wheel, everyone else pixels.
        const unit = e.deltaMode === 1 ? 24 : e.deltaMode === 2 ? vp.viewportHeight : 1;
        const sheetIdx = this.backend.getActiveSheetIndex();
        let metrics = this.backend.getSheetMetrics(sheetIdx);
        const sideways = e.shiftKey && e.deltaX === 0;
        const dx = ((sideways ? e.deltaY : e.deltaX) * unit) / zoom;
        const dy = ((sideways ? 0 : e.deltaY) * unit) / zoom;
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
        // At the edge of the sheet the wheel scrolls the page around the grid.
        if (scrollX === vp.scrollX && scrollY === vp.scrollY && !e.ctrlKey) return;
        e.preventDefault();
        this.renderer.setViewport({ scrollX, scrollY });
        this.inputController?.repositionTextareaMirror();
        this.fillOptionsEl?.remove();
        this.hoveredCell = null;
        this.syncNote();
      },
      { passive: false },
    );

    // Dismiss open dropdowns / context menus when clicking outside overlayLayerEl (e.g. toolbar, formula bar, footer)
    this.rootEl?.addEventListener('pointerdown', (e: PointerEvent) => {
      if (!this.overlayLayerEl || this.overlayLayerEl.childElementCount === 0) return;
      const target = e.target as Node | null;
      if (!target) return;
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
      const tag = (e.target as Element | null)?.tagName;
      returnToGrid(tag === 'SELECT');
    });

    // Root-level sheet switch shortcut (`Ctrl+PageUp/Down` & `Alt+PageUp/Down`) works from any non-modal focus inside `<r-spreadsheet>`
    this.rootEl?.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.defaultPrevented) return;
      const ctrl = Boolean(e.ctrlKey || e.metaKey);
      const alt = Boolean(e.altKey);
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

  private syncRibbonResponsiveLayout(fallbackWidthPx?: number): void {
    if (!this.toolbarEl) return;
    const rectW = this.toolbarEl.getBoundingClientRect?.().width ?? 0;
    const width = Math.round(rectW > 0 ? rectW : (fallbackWidthPx ?? this.cachedStageWidth));
    if (width > 0) {
      const nextDensity = resolveRibbonDensityTier(width);
      if (this.toolbarEl.dataset['ribbonDensity'] !== nextDensity) {
        this.toolbarEl.dataset['ribbonDensity'] = nextDensity;
      }
      const nextNarrow = width < 640 ? 'true' : 'false';
      if (this.toolbarEl.dataset['ribbonNarrow'] !== nextNarrow) {
        this.toolbarEl.dataset['ribbonNarrow'] = nextNarrow;
      }
    }
    this.ribbonOverflowHandle?.sync();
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
    if (locAttr) {
      this.controller.setLocale(locAttr);
    }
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
    this.labelFormulaBar();
    this.nameBoxEl?.setAttribute('aria-label', msg.nameBoxLabel);
    this.mirrorEl?.setAttribute('aria-label', msg.cellEditorLabel);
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
    btn.innerHTML = renderIconSvg(isDark ? 'sun' : 'moon', { size: 16, strokeWidth: 1.5 });
    btn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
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
        this.requestPrint(triggerBtn);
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

  private showRibbonFileMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    if (this.hostActions) {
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
          label: msg.saveFile,
          run: () => this.handleHostOrFallbackAction('save-file', anchorBtn),
        },
        {
          icon: 'download',
          label: msg.saveAsFile,
          run: () => this.handleHostOrFallbackAction('save-as', anchorBtn),
        },
        'separator',
        {
          icon: 'print',
          label: msg.printPdf,
          run: () => this.handleHostOrFallbackAction('print', anchorBtn),
        },
        {
          icon: 'share-lan',
          label: msg.shareLan,
          run: () => this.handleHostOrFallbackAction('share-lan', anchorBtn),
        },
      ];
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

    this.openMenu(
      [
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
          label: msg.printPdf,
          run: () => this.requestPrint(anchorBtn),
        },
        {
          icon: 'share-lan',
          label: msg.shareLan,
          disabled: this.readOnly,
          run: () => this.showLanShareDialog(anchorBtn),
        },
      ],
      anchorBtn,
    );
  }

  private runFeatureCommand(featureId: string): void {
    const feature = featureById(featureId);
    if (!feature) return;
    const host = this.featureHost();
    if ((this.readOnly && feature.edits) || feature.isSupported?.(this.backend) === false) return;
    if (feature.isEnabled?.(host) === false) return;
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
            const ranges = this.inputController?.allSelectedRanges ?? [];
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
            const ranges = this.inputController?.allSelectedRanges ?? [];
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

  private rebuildToolbarDom(): void {
    if (!this.toolbarEl) return;
    const msg = this.controller.messages;
    const compact = this.hasAttribute('compact-toolbar');
    if (this.rootEl) {
      this.rootEl.dataset['ribbonCollapsed'] = !compact && this.ribbonCollapsedState ? 'true' : 'false';
    }
    this.lastRenderedHideAppActions = this.hideAppActions;
    this.lastRenderedHostActions = this.hostActions;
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
      messages: msg,
      readOnly: this.readOnly,
      compact,
      ribbonCollapsed: this.ribbonCollapsedState,
      hideAppActions: this.hideAppActions,
      hostActions: this.hostActions,
      activeTab: this.ribbonActiveTab,
      themeMode: this.controller.effectiveThemeMode,
      fillSwatchColor: this.fillSwatchColor,
      textSwatchColor: this.textSwatchColor,
      hostLanState: this.hostLanState,
      printSetup: this.controller.printSetup,
      zoomPercent: Math.round((this.renderer?.viewport.zoom ?? 1) * 100),
      toolbarCmdButtons: this.toolbarCmdButtons,
      toolbarCmdSelects: this.toolbarCmdSelects,
      editControls: this.editControls,
      pluginItems: pluginSpecs,
      onSelectRibbonTab: (tab) => {
        const wasCollapsed = this.ribbonCollapsedState;
        this.ribbonActiveTab = tab;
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
      onUndo: () => this.edit((b) => b.undo(Date.now())),
      onRedo: () => this.edit((b) => b.redo(Date.now())),
      onCopy: (isCut) => {
        const payload = this.inputController?.copySelection(isCut);
        if (payload) this.writeClipboardPayload(payload);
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
      onOpenFillColorMenu: (btn) =>
        this.showColorSwatchPopover(btn, SWATCH_COLORS_FILL, this.fillSwatchColor, (c) => {
          if (c) {
            this.fillSwatchColor = c;
            const bar = btn.querySelector<HTMLElement>('.rs-swatch-bar');
            if (bar) bar.style.background = c;
          }
          this.applyStyleToSelection({ bgColor: c });
        }),
      onOpenTextColorMenu: (btn) =>
        this.showColorSwatchPopover(btn, SWATCH_COLORS_TEXT, this.textSwatchColor, (c) => {
          if (c) {
            this.textSwatchColor = c;
            const bar = btn.querySelector<HTMLElement>('.rs-swatch-bar');
            if (bar) bar.style.background = c;
          }
          this.applyStyleToSelection({ fgColor: c });
        }),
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
        this.edit((b) => b.deleteRows(b.getActiveSheetIndex(), r.startRow, r.endRow - r.startRow + 1, Date.now()));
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
        this.controller.updatePrintSetup(patch);
        this.syncToolbarActiveStates();
      },
      onSetZoomPercent: (pct) => this.setZoomPercent(pct),
      onTogglePrintGridlines: () => {
        this.controller.updatePrintSetup({ showGridlines: !this.controller.printSetup.showGridlines });
        this.syncToolbarActiveStates();
      },
      onOpenFind: (replaceMode) => this.showFindReplaceBar(replaceMode),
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
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const viewFlags = this.backend.getSheetViewFlags?.(sheetIdx);

    const setPressed = (cmd: string, active: boolean): void => {
      const btn = this.toolbarCmdButtons.get(cmd);
      if (!btn) return;
      const next = active ? 'true' : 'false';
      if (btn.getAttribute('aria-pressed') !== next) {
        btn.setAttribute('aria-pressed', next);
      }
    };

    const vAlign = snap.style.vAlign ?? 'middle';
    setPressed('bold', Boolean(snap.style.bold));
    setPressed('italic', Boolean(snap.style.italic));
    setPressed('underline', Boolean(snap.style.underline));
    setPressed('strike', Boolean(snap.style.strike));
    setPressed('wrap', Boolean(snap.style.wrap));
    setPressed('checkbox', Boolean(snap.style.checkbox));
    setPressed('valign-top', vAlign === 'top');
    setPressed('valign-middle', vAlign === 'middle');
    setPressed('valign-bottom', vAlign === 'bottom');
    setPressed('align-left', snap.style.hAlign === 'left');
    setPressed('align-center', snap.style.hAlign === 'center');
    setPressed('align-right', snap.style.hAlign === 'right');
    setPressed('merge', this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col) !== null);
    setPressed('format-painter', this.inputController?.isPaintingFormat ?? false);
    setPressed('filter', this.backend.getAutoFilterRange(sheetIdx) !== null);
    setPressed('toggle-gridlines', viewFlags?.showGridlines ?? true);
    setPressed('print-gridlines', this.controller.printSetup.showGridlines);
    setPressed('toggle-show-formulas', viewFlags?.showFormulas ?? false);
    setPressed('toggle-focus-crosshair', this.focusCrosshairEnabled);

    const show = (cmd: string, value: string): void => {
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
        option.value = option.textContent = value;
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
    syncZoomSelectValue(
      this.toolbarCmdSelects.get('ribbon-zoom'),
      Math.round((this.renderer?.viewport.zoom ?? 1) * 100),
    );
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

  private renderSheetTabs(): void {
    if (!this.tabsStripEl) return;
    const strip = this.tabsStripEl;

    // Never blow away `strip.innerHTML` while the user is actively typing
    // an inline sheet tab rename when remote Presence or OpDelta arrives!
    if (
      this.activeTabRename &&
      strip.contains(this.activeTabRename.inputEl)
    ) {
      this.pendingTabRefreshAfterRename = true;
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
      this.renderedTabButtons.length === visibleSheets.length &&
      this.renderedTabButtons.every((btn) => btn.parentElement === strip)
    ) {
      if (activeIdx !== this.lastTabsActiveIdx) {
        const hasSelectedVisible = visibleSheets.some((s) => s.index === activeIdx);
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
      }
      if (peersKey !== this.lastTabsPeersKey) {
        this.updateSheetTabPeersInPlace();
        this.lastTabsPeersKey = peersKey;
      }
      return;
    }

    // Keep persistent all-sheets and `+` buttons so repeated rapid clicks never hit a detached node.
    if (!this.allSheetsBtnEl) {
      const listBtn = document.createElement('button');
      listBtn.type = 'button';
      listBtn.className = 'rs-btn';
      listBtn.innerHTML = renderIconSvg('table', { size: 15 });
      listBtn.addEventListener('click', () => this.showAllSheetsMenu(listBtn));
      this.allSheetsBtnEl = listBtn;
    }
    const listBtn = this.allSheetsBtnEl;
    listBtn.title = msg.allSheets;
    listBtn.setAttribute('aria-label', msg.allSheets);
    if (listBtn.parentElement !== strip) {
      strip.prepend(listBtn);
    }

    if (!this.addSheetBtnEl) {
      const addBtn = document.createElement('button');
      addBtn.type = 'button';
      addBtn.className = 'rs-btn';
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

    for (const child of Array.from(strip.children)) {
      if (child !== listBtn && child !== addBtn) {
        child.remove();
      }
    }

    if (this.readOnly) {
      addBtn.remove();
    } else if (addBtn.parentElement !== strip) {
      strip.appendChild(addBtn);
    }

    const hasSelectedVisible = visibleSheets.some((s) => s.index === activeIdx);
    const insertBeforeNode = addBtn.parentElement === strip ? addBtn : null;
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

      if (insertBeforeNode) {
        strip.insertBefore(tab, insertBeforeNode);
      } else {
        strip.appendChild(tab);
      }
      nextTabButtons.push(tab);
    });

    this.renderedTabButtons = nextTabButtons;
    this.lastTabsStructureKey = structureKey;
    this.lastTabsActiveIdx = activeIdx;
    this.lastTabsPeersKey = peersKey;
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
    this.pendingTabRefreshAfterRename = false;
    tabEl.replaceWith(input);
    input.focus();
    input.select();

    let finished = false;
    const finish = (commit: boolean): void => {
      if (finished) return;
      finished = true;
      this.activeTabRename = null;
      const hadPending = this.pendingTabRefreshAfterRename;
      this.pendingTabRefreshAfterRename = false;

      if (commit && input.value.trim().length > 0) {
        const sheets = this.backend.listSheets();
        const resolvedIdx = sheets.findIndex((s) => s.id === sheetId);
        const targetIdx = resolvedIdx >= 0 ? resolvedIdx : sheetIdx;
        this.edit((b) => b.renameSheet(targetIdx, input.value.trim()));
      }
      if (hadPending || true) {
        this.lastTabsStructureKey = '';
        this.renderSheetTabs();
      }
      this.renderer?.invalidate();
    };

    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        finish(true);
        this.mirrorEl?.focus({ preventScroll: true });
      } else if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        finish(false);
        this.mirrorEl?.focus({ preventScroll: true });
      }
    });
    input.addEventListener('blur', () => finish(true));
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

    box.append(staleChip, syncChip, peerPills, aggGroup, pluginWidgets, zDiv, zoomSel);
  }

  private updateStatusBar(): void {
    if (!this.statusRightEl) return;
    this.ensureStatusBarDom();
    const msg = this.controller.messages;
    const locale = this.controller.locale;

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

    // 1. LAN Collaboration Sync Chip + Active Viewer Badges (updated in-place!)
    const syncState = this.controller.syncState;
    const unsyncedRejected = this.controller.unsyncedRejectedCount;
    const baseSyncText =
      syncState === 'connected'
        ? msg.syncConnected
        : syncState === 'connecting' || syncState === 'reconnecting'
          ? msg.syncConnecting
          : syncState === 'error'
            ? msg.syncError
            : msg.syncOffline;
    const syncText =
      unsyncedRejected > 0
        ? `${baseSyncText} · ${msg.syncUnsyncedChip.replace('{0}', String(unsyncedRejected))}`
        : baseSyncText;
    const effectiveChipState = unsyncedRejected > 0 ? 'error' : syncState;
    if (this.statusSyncChipEl) {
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

    // 2. Full Selection Aggregates (`Đếm | Đếm số | Tổng | TB | Min | Max`, click-to-copy, in-place!)
    // Skip WASM/backend aggregate scan on 1x1 single-cell selections since `count > 1` is impossible.
    const statItems: { readonly id: string; readonly label: string; readonly value: string }[] = [];
    const ranges = this.inputController?.allSelectedRanges ?? [];
    const hasMultiCellSelection =
      ranges.length > 1 ||
      (ranges.length === 1 &&
        (ranges[0]!.startRow !== ranges[0]!.endRow || ranges[0]!.startCol !== ranges[0]!.endCol));
    if (hasMultiCellSelection) {
      const agg = this.backend.getSelectionAggregates(this.backend.getActiveSheetIndex(), ranges);
      if (agg.count > 1) {
        const fmtAgg = (n: number): string =>
          formatNumberForLocale(n, locale, { useGrouping: true, maxFractionDigits: 2 });
        statItems.push({ id: 'count', label: msg.statusCount, value: String(agg.count) });
        if (agg.numericCount > 0) {
          statItems.push({
            id: 'numericCount',
            label: msg.statusNumericCount,
            value: String(agg.numericCount),
          });
        }
        if (agg.sum !== null) {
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
    }
    const nextAggKey = statItems.map((s) => `${s.id}:${s.label}:${s.value}`).join('|');
    if (this.statusAggGroupEl && this.statusAggTextEl) {
      const shouldHide = statItems.length === 0;
      if (this.statusAggGroupEl.hidden !== shouldHide) {
        this.statusAggGroupEl.hidden = shouldHide;
      }
      if (!shouldHide && this.lastStatusAggText !== nextAggKey) {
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
        }
      }
      this.lastStatusAggText = nextAggKey;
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

    // 4. Persistent Zoom Control (never torn down -> preserves focus & open dropdown during edits/collab!)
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
        `<div class="rs-ac-head"><span class="rs-ac-name">${escapeText(entry.syntax)}</span>` +
        `<span class="rs-ac-cat">${escapeText(entry.category)}</span></div>` +
        `<div class="rs-ac-desc">${escapeText(entry.summary)}</div>`;
      row.addEventListener('mousedown', (e) => {
        e.preventDefault();
        this.acceptAutocompleteEntry(entry);
      });
      box.appendChild(row);
    });
    box.hidden = false;
    this.positionFormulaPopups();
  }

  private hideAutocomplete(): void {
    if (this.autocompleteEl) {
      this.autocompleteEl.hidden = true;
      this.autocompleteEl.style.top = '';
      this.autocompleteEl.innerHTML = '';
    }
    this.acEntries = [];
  }

  /** Anchors `.rs-param-hint` & `.rs-autocomplete` cleanly below `.rs-formula-refs-bar` when visible. */
  private positionFormulaPopups(): void {
    const refsEl = this.formulaRefsBarEl;
    let topCss = '';
    if (refsEl && !refsEl.hidden) {
      const wrapRect = this.formulaInputEl?.parentElement?.getBoundingClientRect?.();
      const refsRect = refsEl.getBoundingClientRect?.();
      const offsetPx =
        wrapRect && refsRect && refsRect.height > 0 && wrapRect.bottom > 0
          ? Math.ceil(refsRect.bottom - wrapRect.bottom) + 6
          : (refsEl.offsetHeight || 28) + 14;
      topCss = `calc(100% + ${Math.max(12, offsetPx)}px)`;
    }
    if (this.paramHintEl && this.paramHintEl.style.top !== topCss) {
      this.paramHintEl.style.top = topCss;
    }
    if (this.autocompleteEl && this.autocompleteEl.style.top !== topCss) {
      this.autocompleteEl.style.top = topCss;
    }
  }

  /** Handles `ArrowUp`/`ArrowDown`/`Tab` in inline cell editor when formula autocomplete is open. */
  private handleInlineEditKeyDown(ev: GridKeyEventLike): boolean {
    if (this.autocompleteEl?.hidden || this.acEntries.length === 0) return false;
    if (ev.ctrlKey || ev.metaKey || ev.altKey) return false;
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault?.();
      const delta = ev.key === 'ArrowDown' ? 1 : -1;
      this.acSelectedIndex =
        (this.acSelectedIndex + delta + this.acEntries.length) % this.acEntries.length;
      const rows = this.autocompleteEl?.querySelectorAll('.rs-ac-item');
      rows?.forEach((el, idx) => {
        const selected = idx === this.acSelectedIndex;
        el.setAttribute('aria-selected', selected ? 'true' : 'false');
        if (selected && typeof (el as HTMLElement).scrollIntoView === 'function') {
          (el as HTMLElement).scrollIntoView({ block: 'nearest' });
        }
      });
      return true;
    }
    if (ev.key === 'Tab' && !ev.shiftKey) {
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

    const inserted = `${entry.name}(`;
    const nextText =
      activeInput.value.slice(0, extracted.tokenStart) + inserted + activeInput.value.slice(caret);
    const nextPos = extracted.tokenStart + inserted.length;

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
          const sigEl = document.createElement('div');
          sigEl.className = 'rs-param-sig';
          sigEl.append(`${hint.name}(`);
          hint.params.forEach((param, idx) => {
            if (idx > 0) sigEl.append(', ');
            if (idx === hint.activeParamIndex) {
              const active = document.createElement('strong');
              active.className = 'rs-param-active';
              active.textContent = param;
              sigEl.append(active);
            } else {
              sigEl.append(param);
            }
          });
          sigEl.append(')');

          const descEl = document.createElement('div');
          descEl.className = 'rs-param-desc';
          descEl.textContent = hint.summary;

          setChildren(this.paramHintEl, sigEl, descEl);
          this.paramHintEl.hidden = false;
        } else {
          this.paramHintEl.hidden = true;
          setChildren(this.paramHintEl);
        }
      }
    }

    if (refsBarChanged || hintChanged) {
      this.positionFormulaPopups();
    }
  }

  private clearFormulaAssist(): void {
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
      setChildren(this.paramHintEl);
    }
    if (this.autocompleteEl) {
      this.autocompleteEl.style.top = '';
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
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        const delta = e.key === 'ArrowDown' ? 1 : -1;
        this.acSelectedIndex =
          (this.acSelectedIndex + delta + this.acEntries.length) % this.acEntries.length;
        const rows = this.autocompleteEl?.querySelectorAll('.rs-ac-item');
        rows?.forEach((el, idx) =>
          el.setAttribute('aria-selected', idx === this.acSelectedIndex ? 'true' : 'false'),
        );
        return;
      }
      if (e.key === 'Tab') {
        e.preventDefault();
        const chosen = this.acEntries[this.acSelectedIndex];
        if (chosen) this.acceptAutocompleteEntry(chosen);
        return;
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
  }

  /* --------------------------------------------------------------------------
   * Popups & Modals (Filter Popup 296px, Context Menu 32px/item, Print Preview, LAN Share)
   * -------------------------------------------------------------------------- */

  private closeFloatingMenus(restoreFocus = false): void {
    const cancelWarning = this.activeSaveWarningCancel;
    this.activeSaveWarningCancel = null;
    cancelWarning?.();
    if (this.overlayLayerEl) {
      this.overlayLayerEl.innerHTML = '';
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
      if (active === first || !active || !container.contains(active)) {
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
    const FILTER_LIST_LIMIT = 250;
    let currentFiltered = allValues;

    const popup = document.createElement('div');
    popup.className = 'rs-filter-popup';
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
      btn.innerHTML = `<span class="rs-menu-item-left">${renderIconSvg(icon, { size: 16 })}<span>${escapeText(label)}</span></span>`;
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
      leftSpan.innerHTML = `${renderIconSvg('fill-color', { size: 16 })}<span>${escapeText(msg.filterByColor)}</span>`;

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
            `<span class="rs-menu-item-left"><span class="rs-filter-color-none-icon" aria-hidden="true"></span><span>${escapeText(msg.filterNoFill)}</span></span>` +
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
            `<span class="rs-menu-item-left"><span class="rs-filter-color-dot" aria-hidden="true">A</span><span>${escapeText(msg.filterAutoFont)}</span></span>` +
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
      renderChecklist('');
      searchInput.focus();
    });
    searchWrap.append(searchInput, clearBtn);
    popup.appendChild(searchWrap);

    const truncatedNote = document.createElement('div');
    truncatedNote.className = 'rs-filter-truncated';
    truncatedNote.setAttribute('role', 'status');
    truncatedNote.hidden = true;
    popup.appendChild(truncatedNote);

    // Checklist (28px rows, 16x16 checkboxes, right-aligned tabular-nums counts)
    const listEl = document.createElement('div');
    listEl.className = 'rs-filter-list';

    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'rs-btn rs-btn-primary';
    okBtn.textContent = msg.applyOk;

    const renderChecklist = (filterQuery: string): void => {
      listEl.innerHTML = '';
      const q = filterQuery.trim().toLowerCase();
      const filtered = allValues.filter((entry) => {
        const label = entry.displayText || msg.blankValue;
        return q.length === 0 || label.toLowerCase().includes(q);
      });
      currentFiltered = filtered;
      okBtn.disabled = q.length > 0 && filtered.length === 0;

      if (filtered.length > FILTER_LIST_LIMIT) {
        truncatedNote.textContent = msg.filterTruncated
          .replace('{0}', String(FILTER_LIST_LIMIT))
          .replace('{1}', String(filtered.length));
        truncatedNote.hidden = false;
      } else {
        truncatedNote.hidden = true;
        truncatedNote.textContent = '';
      }

      if (filtered.length === 0) {
        okBtn.disabled = true;
        const empty = document.createElement('div');
        empty.style.padding = '12px 4px';
        empty.style.color = 'var(--rs-text-muted)';
        empty.textContent = msg.noFilterMatch;
        listEl.appendChild(empty);
        return;
      }

      // Select All toggle
      const allRow = document.createElement('label');
      allRow.className = 'rs-filter-row';
      const allCb = document.createElement('input');
      allCb.type = 'checkbox';
      allCb.className = 'rs-filter-checkbox';
      const itemCheckboxes: HTMLInputElement[] = [];

      const syncSelectionControls = (): void => {
        let checkedCount = 0;
        for (const f of filtered) {
          if (selectedSet.has(f.displayText)) checkedCount += 1;
        }
        allCb.checked = filtered.length > 0 && checkedCount === filtered.length;
        allCb.indeterminate = checkedCount > 0 && checkedCount < filtered.length;
        okBtn.disabled = checkedCount === 0;
      };

      allCb.addEventListener('change', () => {
        for (const f of filtered) {
          if (allCb.checked) selectedSet.add(f.displayText);
          else selectedSet.delete(f.displayText);
        }
        for (const itemCb of itemCheckboxes) {
          itemCb.checked = allCb.checked;
        }
        syncSelectionControls();
      });
      const allLeft = document.createElement('span');
      allLeft.className = 'rs-filter-row-left';
      const allTxt = document.createElement('span');
      allTxt.style.fontWeight = '600';
      allTxt.textContent = msg.selectAll;
      allLeft.append(allCb, allTxt);
      allRow.appendChild(allLeft);
      listEl.appendChild(allRow);

      for (const entry of filtered.slice(0, FILTER_LIST_LIMIT)) {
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
        itemCheckboxes.push(cb);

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
        listEl.appendChild(row);
      }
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
      const effective =
        q.length > 0
          ? new Set(
              currentFiltered
                .filter((entry) => selectedSet.has(entry.displayText))
                .map((entry) => entry.displayText),
            )
          : selectedSet;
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

    const items: MenuEntry[] = [
      { icon: 'copy', label: msg.copy, shortcut: 'Ctrl+C', run: () => this.inputController?.copySelection(false) },
    ];
    if (!this.readOnly) items.push(...this.editMenuItems(target, this.backend.getActiveSheetIndex(), row, col));

    const host = this.featureHost();
    const features = featuresFor({ context: target }, this.backend, this.readOnly);
    for (const group of features) {
      const usable = group.map((f) => this.featureItem(f, host)).filter((item) => !item.disabled);
      if (usable.length > 0) items.push('separator', ...usable);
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
        `<span class="rs-menu-item-left">${safeRenderIcon(item.icon, 16)}<span>${escapeText(item.label)}</span></span>` +
        `<span class="rs-menu-item-left">${item.shortcut ? `<span class="rs-menu-shortcut">${escapeText(item.shortcut)}</span>` : ''}${checkMark}</span>`;
      btn.addEventListener('click', () => {
        this.closeFloatingMenus();
        this.mirrorEl?.focus({ preventScroll: true });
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
    menu.style.left = `${Math.max(8, Math.min(this.rootEl.clientWidth - menu.offsetWidth - 8, point.x))}px`;
    menu.style.top = `${top}px`;
    menu.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
  }

  private editMenuItems(target: ContextMenuTarget, sheetIdx: number, row: number, col: number): MenuEntry[] {
    const msg = this.controller.messages;
    const item = (icon: IconName, label: string, run: () => void, shortcut?: string, danger?: boolean): MenuItem => ({
      icon, label, run, shortcut, danger,
    });
    const items: MenuEntry[] = [
      item('cut', msg.cut, () => this.inputController?.copySelection(true), 'Ctrl+X'),
      item('paste', msg.paste, () => void this.pasteFromMenu(), 'Ctrl+V'),
      'separator',
    ];
    const selected = this.inputController?.allSelectedRanges.at(-1);
    if (target === 'col-header') {
      const first = selected?.startCol ?? col;
      const count = selected ? selected.endCol - first + 1 : 1;
      items.push(
        item('insert-col', msg.insertColLeft, () => this.edit((b) => b.insertCols(sheetIdx, first, count, Date.now()))),
        item('delete', msg.deleteCol, () => this.edit((b) => b.deleteCols(sheetIdx, first, count, Date.now())), '', true),
      );
    } else if (target === 'row-header') {
      const first = selected?.startRow ?? row;
      const count = selected ? selected.endRow - first + 1 : 1;
      items.push(
        item('insert-row', msg.insertRowAbove, () => this.edit((b) => b.insertRows(sheetIdx, first, count, Date.now()))),
        item('delete', msg.deleteRow, () => this.edit((b) => b.deleteRows(sheetIdx, first, count, Date.now())), '', true),
      );
    } else {
      items.push(
        item('insert-row', msg.insertRowAbove, () => this.edit((b) => b.insertRows(sheetIdx, row, 1, Date.now()))),
        item('insert-col', msg.insertColLeft, () => this.edit((b) => b.insertCols(sheetIdx, col, 1, Date.now()))),
        item('merge', msg.mergeCells, () => this.toggleMergeSelection()),
        item('check', msg.toggleCheckbox, () => this.toggleStyleBool('checkbox')),
        'separator',
        item('delete', msg.clearContents, () => {
          const ranges = this.inputController?.allSelectedRanges ?? [];
          this.edit((b) => b.batch(() => ranges.forEach((r) => b.clearRangeContents(sheetIdx, r, Date.now()))));
        }, 'Del', true),
      );
    }
    return items;
  }

  /** The system clipboard where the page may read it, otherwise notifies when HTTP blocks read. */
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
    const host = this.featureHost();
    const features = featuresFor({ context: 'sheet-tab' }, this.backend, false).flat();
    this.openMenu(
      [
        {
          icon: 'settings',
          label: msg.renameSheet,
          run: () => {
            const current = this.tabsStripEl?.querySelector<HTMLButtonElement>(
              `.rs-sheet-tab[data-sheet-idx="${sheetIdx}"]`,
            );
            if (current) this.beginInlineTabRename(current, sheetIdx, sheet.id, sheet.name);
          },
        },
        ...features.map((f) => this.featureItem(f, host, sheetIdx)),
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
      ],
      tab,
    );
  }

  private showFindReplaceBar(replaceMode: boolean): void {
    if (!this.rootEl) return;
    this.findBarEl?.remove();
    const msg = this.controller.messages;

    const bar = document.createElement('div');
    bar.className = 'rs-find-bar';

    const findInput = document.createElement('input');
    findInput.type = 'text';
    findInput.className = 'rs-input';
    findInput.placeholder = msg.findPlaceholder;
    findInput.setAttribute('aria-label', msg.findPlaceholder);

    const countBadge = document.createElement('span');
    countBadge.className = 'rs-tabular-nums';
    countBadge.style.color = 'var(--rs-text-muted)';
    countBadge.textContent = '0 / 0';

    const runFind = (): void => {
      const { matches } = this.controller.runSearch(findInput.value);
      this.findMatches = matches;
      this.findIndex = matches.length > 0 ? 0 : -1;
      countBadge.textContent =
        matches.length > 0 ? `1 / ${matches.length}` : '0 / 0';
      if (matches[0]) {
        this.inputController?.selectCell(matches[0].row, matches[0].col);
      }
      this.renderer?.invalidateOverlay();
    };

    const closeFindBar = (): void => {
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
      }
    });

    findInput.addEventListener('input', runFind);
    findInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && this.findMatches.length > 0) {
        e.preventDefault();
        this.findIndex = (this.findIndex + (e.shiftKey ? -1 : 1) + this.findMatches.length) % this.findMatches.length;
        const m = this.findMatches[this.findIndex]!;
        countBadge.textContent = `${this.findIndex + 1} / ${this.findMatches.length}`;
        this.backend.setFindHighlights({ matches: this.findMatches, currentIndex: this.findIndex });
        this.inputController?.selectCell(m.row, m.col);
        this.renderer?.invalidateOverlay();
      }
    });

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'rs-btn';
    closeBtn.title = msg.close;
    closeBtn.setAttribute('aria-label', msg.close);
    closeBtn.innerHTML = renderIconSvg('x', { size: 15 });
    closeBtn.addEventListener('click', closeFindBar);

    bar.append(findInput, countBadge);

    if (replaceMode && !this.readOnly) {
      const repInput = document.createElement('input');
      repInput.type = 'text';
      repInput.className = 'rs-input';
      repInput.dataset['replaceOnly'] = 'true';
      repInput.placeholder = msg.replacePlaceholder;
      repInput.setAttribute('aria-label', msg.replacePlaceholder);

      const repAllBtn = document.createElement('button');
      repAllBtn.type = 'button';
      repAllBtn.className = 'rs-btn rs-btn-secondary';
      repAllBtn.dataset['replaceOnly'] = 'true';
      repAllBtn.textContent = msg.replaceAll;
      repAllBtn.addEventListener('click', () => {
        this.edit((b) =>
          b.replaceMatches(b.getActiveSheetIndex(), findInput.value, repInput.value, true),
        );
        runFind();
      });
      bar.append(repInput, repAllBtn);
    }

    bar.appendChild(closeBtn);
    this.findBarEl = bar;
    (this.workspaceEl ?? this.rootEl).appendChild(bar);
    findInput.focus();
  }

  private showPrintPreviewDialog(triggerBtn?: HTMLElement): void {
    if (!this.overlayLayerEl) return;
    const savedTrigger = triggerBtn ?? this.lastPopupTrigger;
    this.closeFloatingMenus();
    this.lastPopupTrigger = savedTrigger;
    const msg = this.controller.messages;

    const scrim = document.createElement('div');
    scrim.className = 'rs-modal-scrim';

    const dialog = document.createElement('div');
    dialog.className = 'rs-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', msg.printTitle);

    const head = document.createElement('div');
    head.className = 'rs-dialog-head';
    const titleSpan = document.createElement('span');
    titleSpan.textContent = msg.printTitle;
    const xBtn = document.createElement('button');
    xBtn.type = 'button';
    xBtn.className = 'rs-btn';
    xBtn.title = msg.close;
    xBtn.setAttribute('aria-label', msg.close);
    xBtn.innerHTML = renderIconSvg('x', { size: 16 });
    xBtn.addEventListener('click', () => this.closeFloatingMenus(true));
    head.append(titleSpan, xBtn);

    const body = document.createElement('div');
    body.className = 'rs-dialog-body';

    const controls = document.createElement('div');
    controls.className = 'rs-print-controls';

    const makeSelectField = (
      label: string,
      opts: readonly [string, string][],
      initial: string,
      onChange: (val: string) => void,
    ): HTMLLabelElement => {
      const wrap = document.createElement('label');
      wrap.className = 'rs-field';
      const span = document.createElement('span');
      span.textContent = label;
      const sel = document.createElement('select');
      sel.className = 'rs-select';
      for (const [v, t] of opts) {
        const o = document.createElement('option');
        o.value = v;
        o.textContent = t;
        if (v === initial) o.selected = true;
        sel.appendChild(o);
      }
      sel.addEventListener('change', () => onChange(sel.value));
      wrap.append(span, sel);
      return wrap;
    };

    const previewPane = document.createElement('div');
    previewPane.className = 'rs-print-preview-pane';
    const pageMeta = document.createElement('div');
    pageMeta.className = 'rs-tabular-nums';
    pageMeta.style.color = '#4A4F56';
    pageMeta.style.fontWeight = '600';

    const previewFrame = document.createElement('iframe');
    previewFrame.className = 'rs-print-preview-frame';
    previewFrame.title = msg.printTitle;
    previewFrame.tabIndex = -1;
    previewFrame.setAttribute('sandbox', 'allow-same-origin');
    previewPane.append(pageMeta, previewFrame);

    const refreshPreview = (): void => {
      const snap = this.backend.getPrintSheetSnapshot(
        this.backend.getActiveSheetIndex(),
        this.getAttribute('title') || 'RSpreadsheet',
      );
      const pag = paginateSheetForPrint(snap, this.controller.printSetup);
      pageMeta.textContent = msg.pageIndicator
        .replace('{0}', '1')
        .replace('{1}', String(pag.pages.length));
      previewFrame.srcdoc = this.generatePrintHtml();
    };

    controls.append(
      makeSelectField(
        msg.paperSize,
        [
          ['A4', 'A4 (210 × 297 mm)'],
          ['Letter', 'Letter (8.5 × 11 in)'],
          ['A3', 'A3 (297 × 420 mm)'],
        ],
        this.controller.printSetup.paperSize,
        (v) => {
          this.controller.updatePrintSetup({ paperSize: v as PrintPaperSize });
          refreshPreview();
        },
      ),
      makeSelectField(
        msg.orientation,
        [
          ['portrait', msg.portrait],
          ['landscape', msg.landscape],
        ],
        this.controller.printSetup.orientation,
        (v) => {
          this.controller.updatePrintSetup({ orientation: v as PrintOrientation });
          refreshPreview();
        },
      ),
      makeSelectField(
        msg.fitMode,
        [
          ['fit-columns', msg.fitColumns],
          ['fit-sheet', msg.fitSheet],
          ['actual', msg.actualSize],
        ],
        this.controller.printSetup.fitMode,
        (v) => {
          this.controller.updatePrintSetup({ fitMode: v as PrintFitMode });
          refreshPreview();
        },
      ),
      makeSelectField(
        msg.repeatRows,
        [
          ['0', '0'],
          ['1', '1 (1:1)'],
          ['2', '2 (1:2)'],
        ],
        String(this.controller.printSetup.repeatHeaderRows),
        (v) => {
          this.controller.updatePrintSetup({ repeatHeaderRows: Number(v) });
          refreshPreview();
        },
      ),
    );

    const gridLabel = document.createElement('label');
    gridLabel.className = 'rs-filter-row';
    const gridCb = document.createElement('input');
    gridCb.type = 'checkbox';
    gridCb.className = 'rs-filter-checkbox';
    gridCb.checked = this.controller.printSetup.showGridlines;
    gridCb.addEventListener('change', () => {
      this.controller.updatePrintSetup({ showGridlines: gridCb.checked });
      refreshPreview();
    });
    const gridTxt = document.createElement('span');
    gridTxt.textContent = msg.showGridlines;
    const gridLeft = document.createElement('span');
    gridLeft.className = 'rs-filter-row-left';
    gridLeft.append(gridCb, gridTxt);
    gridLabel.appendChild(gridLeft);
    controls.appendChild(gridLabel);

    body.append(controls, previewPane);

    const foot = document.createElement('div');
    foot.className = 'rs-dialog-foot';
    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'rs-btn rs-btn-secondary';
    cancelBtn.textContent = msg.cancel;
    cancelBtn.addEventListener('click', () => this.closeFloatingMenus(true));

    const printBtn = document.createElement('button');
    printBtn.type = 'button';
    printBtn.className = 'rs-btn rs-btn-primary';
    printBtn.textContent = msg.printNow;
    printBtn.addEventListener('click', () => {
      const html = this.generatePrintHtml();
      this.closeFloatingMenus(true);
      printVectorHtmlInIframe(html);
    });
    foot.append(cancelBtn, printBtn);

    dialog.append(head, body, foot);
    dialog.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') {
        e.preventDefault();
        this.closeFloatingMenus(true);
      } else if (e.key === 'Tab') {
        this.trapFocusOnTab(dialog, e);
      }
    });
    scrim.appendChild(dialog);
    this.overlayLayerEl.appendChild(scrim);
    refreshPreview();
    printBtn.focus();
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
      say: (text) =>
        element.isVietnamese ? text.vi : element.isChinese ? (text.zh ?? text.en) : text.en,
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
      paste: (options) => element.pasteFromMenu(options),
      openDialog: (spec) => element.openDialog(spec),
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
      this.backend.setActiveSheetIndex(sheet);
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
      this.isVietnamese
        ? `Không mở được liên kết "${shown}".`
        : this.isChinese
          ? `无法打开链接“${shown}”。`
          : `The link "${shown}" cannot be opened.`,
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

  private showColorSwatchPopover(
    anchorBtn: HTMLButtonElement,
    colors: readonly string[],
    activeColor: string,
    onPick: (color: string | null) => void,
  ): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    this.lastPopupTrigger = anchorBtn;

    const rect = anchorBtn.getBoundingClientRect();
    const rootRect = this.rootEl.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.className = 'rs-swatch-popover';
    pop.setAttribute('role', 'dialog');
    const maxLeft = Math.max(8, this.rootEl.clientWidth - 172);
    pop.style.left = `${Math.max(8, Math.min(maxLeft, rect.left - rootRect.left))}px`;
    pop.style.top = `${Math.max(8, rect.bottom - rootRect.top + 4)}px`;

    const swatchBtns: HTMLButtonElement[] = [];
    let initialFocusBtn: HTMLButtonElement | null = null;

    for (const c of colors) {
      const sw = document.createElement('button');
      sw.type = 'button';
      sw.className = 'rs-swatch-cell';
      sw.style.background = c;
      sw.title = c;
      sw.setAttribute('aria-label', c);
      if (c.toLowerCase() === activeColor.toLowerCase()) {
        initialFocusBtn = sw;
      }
      sw.addEventListener('click', () => {
        this.closeFloatingMenus(true);
        onPick(c);
      });
      pop.appendChild(sw);
      swatchBtns.push(sw);
    }

    const resetBtn = document.createElement('button');
    resetBtn.type = 'button';
    resetBtn.className = 'rs-btn';
    resetBtn.style.gridColumn = '1 / -1';
    resetBtn.textContent = this.controller.messages.clearColor;
    resetBtn.addEventListener('click', () => {
      this.closeFloatingMenus(true);
      onPick(null);
    });
    pop.appendChild(resetBtn);
    swatchBtns.push(resetBtn);

    const colsPerRow = 5;
    pop.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.closeFloatingMenus(true);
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
          curIdx === swatchBtns.length - 1
            ? 0
            : Math.min(swatchBtns.length - 1, curIdx + colsPerRow);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        nextIdx =
          curIdx === swatchBtns.length - 1
            ? Math.max(0, colors.length - colsPerRow)
            : curIdx - colsPerRow >= 0
              ? curIdx - colsPerRow
              : swatchBtns.length - 1;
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
    (initialFocusBtn ?? swatchBtns[0])?.focus({ preventScroll: true });
  }

  private showBordersMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    this.showSimpleDropdown(anchorBtn, [
      [
        msg.borderAll,
        () =>
          this.applyStyleToSelection({
            borders: {
              top: { style: 'thin' },
              right: { style: 'thin' },
              bottom: { style: 'thin' },
              left: { style: 'thin' },
            },
          }),
      ],
      [
        msg.borderBottom,
        () => this.applyStyleToSelection({ borders: { bottom: { style: 'medium' } } }),
      ],
      [
        msg.borderNone,
        () =>
          this.applyStyleToSelection({
            borders: { top: null, right: null, bottom: null, left: null },
          }),
      ],
    ]);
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

  private async exportWorkbookBytes(format: 'xlsx' | 'csv'): Promise<void> {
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
        const bytes = await this.saveXlsx();
        this.dispatchEvent(
          new CustomEvent('rs-export', {
            detail: { format: 'xlsx', bytes, saveAs, unsupportedContent: report },
            bubbles: true,
          }),
        );
      } else {
        const bytes = await this.saveCsv();
        this.dispatchEvent(
          new CustomEvent('rs-export', { detail: { format: 'csv', bytes }, bubbles: true }),
        );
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
    const ranges = this.inputController?.allSelectedRanges ?? [];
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
    this.applyStyleToSelection({ [flag]: next });
  }

  private toggleMergeSelection(): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const pr = this.inputController?.currentPrimaryRange;
    if (!pr) return;
    this.edit((b) => b.unmergeRange(sheetIdx, pr) || b.mergeRange(sheetIdx, pr));
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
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
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const startRow = Math.max(0, ac.row - 5);
    if (ac.row > 0) {
      const topAddr = `${indexToCol(ac.col)}${startRow + 1}`;
      const botAddr = `${indexToCol(ac.col)}${ac.row}`;
      const formula = `=SUM(${topAddr}:${botAddr})`;
      const wrote = this.inputController
        ? this.inputController.writeValidatedCell(sheetIdx, ac, formula, {
            onCommitted: () => {
              this.renderer?.invalidate();
              this.syncDomChrome();
            },
          })
        : false;
      if (wrote) {
        this.renderer?.invalidate();
        this.syncDomChrome();
      }
    }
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
        if (cmdId === 'undo') this.edit((b) => b.undo(Date.now()));
        else if (cmdId === 'redo') this.edit((b) => b.redo(Date.now()));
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
    shadow.adoptedStyleSheets = [sheet];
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

function indexToCol(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.trunc((n - 1) / 26);
  }
  return out;
}

function escapeText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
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
