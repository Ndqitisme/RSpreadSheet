/**
 * @rspreadsheet/core — Self-Contained Soft-UI `<r-spreadsheet>` Web Component & Headless Controller
 *
 * - Consumes `@rspreadsheet/theme` (`resolveThemeTokens`, `toRustThemeArgs`, `getPeerPresenceColor`,
 *   `renderIconSvg`), `@rspreadsheet/plugin-sdk` (`PluginRegistry`), and optional `@rspreadsheet/collab`
 *   (`SyncAdapterSession` / `LanCollabClient`).
 * - Supports `theme="light"|"dark"|"auto"`, `mode="sheet"|"table"`, `locale="vi-VN"|"en-US"`,
 *   `compact-toolbar`, and `readonly`.
 * - Safe to import in headless Node.js (`node --test`, SSR) where `HTMLElement` / `customElements` do not exist.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  getPeerPresenceColor,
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
  type SyncPeerPresence,
  type SyncSessionConfig,
  type UiSlotActionContext,
} from '@rspreadsheet/plugin-sdk';
import {
  formatNumberForLocale,
  parseClipboardData,
  parseRangeAddress,
  type SupportedLocaleId,
} from './clipboard.js';
import {
  StandaloneLightBackend,
  type BackendSheetChangeNotification,
  type CellStylePatch,
  type GridDisplayMode,
  type SheetBackend,
} from './backend.js';
import { CanvasViewportRenderer } from './canvas-renderer.js';
import {
  SpreadsheetInputController,
  toggleFormulaReferenceLock,
} from './input-controller.js';
import {
  DEFAULT_PRINT_PAGE_SETUP,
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
  getChromeMessages,
  queryFormulaAutocomplete,
  safeRenderIcon,
  type ChromeMessages,
} from './chrome.js';

export type ThemePreference = 'light' | 'dark' | 'auto';

export interface RSpreadsheetControllerOptions {
  readonly backend?: SheetBackend;
  readonly plugins?: PluginRegistry;
  readonly theme?: ThemePreference;
  readonly mode?: GridDisplayMode;
  readonly locale?: SupportedLocaleId;
  readonly systemPrefersDark?: boolean;
  readonly onUiInvalidate?: () => void;
  readonly onSheetChange?: (event: BackendSheetChangeNotification) => void;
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
  private backendSheetUnsub: (() => void) | null = null;
  private _syncState: SyncConnectionState = 'disconnected';
  private _activePeers: readonly SyncPeerPresence[] = [];
  private _localPeerId = 1;
  private _localColorSlot = 0;
  private _localDisplayName = 'User';

  private searchGeneration = 0;
  private readonly onUiInvalidate?: () => void;
  private readonly onSheetChange?: (event: BackendSheetChangeNotification) => void;

  constructor(options: RSpreadsheetControllerOptions = {}) {
    this._locale = options.locale ?? 'vi-VN';
    this._mode = options.mode ?? 'sheet';
    this._themePref = options.theme ?? 'light';
    this._systemDark = Boolean(options.systemPrefersDark);

    this.plugins =
      options.plugins ??
      new PluginRegistry({
        getLocaleId: () => this._locale,
        getThemeMode: () => this.effectiveThemeMode,
      });

    this._backend =
      options.backend ??
      new StandaloneLightBackend({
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
    if (options.onSheetChange) {
      this.onSheetChange = options.onSheetChange;
    }
    this.bindBackendSheetSubscription(this._backend);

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

  private bindBackendSheetSubscription(target: SheetBackend): void {
    this.backendSheetUnsub?.();
    this.backendSheetUnsub =
      target.subscribeSheetChanges?.((ev) => {
        this.onUiInvalidate?.();
        this.onSheetChange?.(ev);
      }) ?? null;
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
    this.bindBackendSheetSubscription(next);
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

  get activePeers(): readonly SyncPeerPresence[] {
    return this._activePeers;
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
    this._backend.setLocale(localeId);
    this.onUiInvalidate?.();
  }

  updatePrintSetup(patch: Partial<PrintPageSetup>): PrintPageSetup {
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
    });
  }

  getFormulaSuggestions(formulaText: string, caretPos: number): readonly FunctionAutocompleteEntry[] {
    const extracted = extractFormulaFunctionPrefix(formulaText, caretPos);
    if (!extracted) return [];
    return queryFormulaAutocomplete(extracted.prefix, this._locale, this.plugins, 10);
  }

  /** Generation-guarded search (blocks stale async/rapid search overwrites — GD5). */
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
    } = {},
  ): () => void {
    this.detachCollabSession();
    this.collabSession = session;
    this.ownsCollabSession = Boolean(options.ownsSession);
    this._localDisplayName = options.displayName ?? 'User';
    this._syncState = session.state;

    let lastSentSv = this._backend.collabStateVector();

    const unsub = session.subscribe({
      onStateChange: (state) => {
        this._syncState = state;
        if (state === 'disconnected') {
          this._activePeers = [];
          this._backend.setPeerPresences([]);
        }
        this.onUiInvalidate?.();
      },
      onWelcome: (info) => {
        this._localPeerId = info.assignedPeerId;
        this._localColorSlot = info.colorSlot;
        this._activePeers = info.activePeers;
        this._backend.setPeerPresences(info.activePeers);
        if (info.missingDelta && info.missingDelta.byteLength > 0) {
          this._backend.collabImportDelta(info.missingDelta, Date.now());
          lastSentSv = this._backend.collabStateVector();
          options.onRemoteMutation?.();
        }
        this.onUiInvalidate?.();
      },
      onDelta: (envelope) => {
        const applied = this._backend.collabImportDelta(envelope.delta, envelope.receivedAtMs);
        lastSentSv = this._backend.collabStateVector();
        if (applied > 0) {
          options.onRemoteMutation?.();
        }
        this.onUiInvalidate?.();
      },
      onPresence: (peers) => {
        this._activePeers = peers;
        this._backend.setPeerPresences(peers);
        this.onUiInvalidate?.();
      },
    });

    const ownedByController = this.ownsCollabSession;
    this.collabUnsub = () => {
      unsub();
      if (ownedByController) {
        const disposable = session as SyncAdapterSession & {
          dispose?: () => Promise<void> | void;
        };
        void Promise.resolve(
          disposable.dispose ? disposable.dispose() : session.disconnect(),
        ).catch(() => {});
      }
      if (this.collabSession === session) {
        this.collabSession = null;
      }
    };

    // Expose local mutation broadcaster (never leaks UnhandledRejection when socket drops mid-edit)
    this.broadcastLocalChanges = async () => {
      if (!this.collabSession) return;
      const delta = this._backend.collabExportDelta(lastSentSv);
      if (delta.byteLength > 0) {
        try {
          await this.collabSession.sendDelta(delta);
          lastSentSv = this._backend.collabStateVector();
        } catch {
          this._syncState = 'error';
          this.onUiInvalidate?.();
        }
      } else {
        lastSentSv = this._backend.collabStateVector();
      }
    };

    return () => this.detachCollabSession();
  }

  broadcastLocalChanges: () => Promise<void> = async () => {};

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
      try {
        const pkgName = '@rspreadsheet/collab';
        const mod = (await import(pkgName)) as {
          readonly LanCollabClient?: new (
            cfg: SyncSessionConfig,
            opts?: { readonly handshakeTimeoutMs?: number },
          ) => SyncAdapterSession;
        };
        if (typeof mod.LanCollabClient === 'function') {
          session = new mod.LanCollabClient(config, { handshakeTimeoutMs: 4_000 });
        }
      } catch {
        // Handled cleanly by null check / caller error reporting
      }
    }
    if (!session) return null;

    this.attachCollabSession(session, {
      displayName: config.displayName,
      ownsSession: true,
      ...(onRemoteMutation ? { onRemoteMutation } : {}),
    });

    // Fail fast if the initial handshake drops into 'reconnecting' / 'error' before ever reaching 'connected'
    // (prevents infinite background retry hang when user enters an unreachable LAN endpoint — B8).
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
          initialFailure = new Error(syncErr.message || this.messages.lanConnectError);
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

  detachCollabSession(): void {
    if (this.collabUnsub) {
      const fn = this.collabUnsub;
      this.collabUnsub = null;
      fn();
    }
    this.collabSession = null;
    this.ownsCollabSession = false;
    this._syncState = 'disconnected';
    this._activePeers = [];
    this._backend.setPeerPresences([]);
    this.onUiInvalidate?.();
  }
}

/* ============================================================================
 * `<r-spreadsheet>` Self-Contained Custom Element
 * ============================================================================ */

const SafeHTMLElement: typeof HTMLElement =
  typeof HTMLElement !== 'undefined'
    ? HTMLElement
    : (class {} as unknown as typeof HTMLElement);

export class RSpreadsheetElement extends SafeHTMLElement {
  static get observedAttributes(): readonly string[] {
    return ['theme', 'mode', 'locale', 'compact-toolbar', 'readonly'];
  }

  readonly controller: RSpreadsheetController;
  private renderer: CanvasViewportRenderer | null = null;
  private inputController: SpreadsheetInputController | null = null;

  private rootEl: HTMLDivElement | null = null;
  private toolbarEl: HTMLDivElement | null = null;
  private errorBannerEl: HTMLDivElement | null = null;
  private errorBannerTextEl: HTMLSpanElement | null = null;
  private nameBoxEl: HTMLInputElement | null = null;
  private formulaInputEl: HTMLTextAreaElement | null = null;
  private autocompleteEl: HTMLDivElement | null = null;
  private findBarEl: HTMLDivElement | null = null;
  private workspaceEl: HTMLDivElement | null = null;
  private canvasStageEl: HTMLDivElement | null = null;
  private canvasEl: HTMLCanvasElement | null = null;
  private mirrorEl: HTMLTextAreaElement | null = null;
  private ariaLiveEl: HTMLDivElement | null = null;
  private ariaCellEl: HTMLDivElement | null = null;
  private tabsStripEl: HTMLDivElement | null = null;
  private statusRightEl: HTMLDivElement | null = null;
  private overlayLayerEl: HTMLDivElement | null = null;
  private fileInputEl: HTMLInputElement | null = null;

  private resizeObserver: ResizeObserver | null = null;
  private darkMediaQuery: MediaQueryList | null = null;
  private reducedMotionQuery: MediaQueryList | null = null;
  private readonly cleanupFns: (() => void)[] = [];

  private fillSwatchColor = '#FEF3C7';
  private textSwatchColor = '#1D6AD0';
  private acEntries: readonly FunctionAutocompleteEntry[] = [];
  private acSelectedIndex = 0;
  private findMatches: readonly CellCoord[] = [];
  private findIndex = -1;
  private lastPopupTrigger: HTMLElement | null = null;
  private hasExternalBackendObserverProxy = false;
  private resizeRafId: number | null = null;
  private activeTabRename: {
    readonly sheetId: number;
    readonly sheetIdx: number;
    readonly inputEl: HTMLInputElement;
  } | null = null;
  private pendingTabRefreshAfterRename = false;

  constructor() {
    super();
    const prefersDark =
      typeof window !== 'undefined' && typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-color-scheme: dark)').matches
        : false;

    this.controller = new RSpreadsheetController({
      systemPrefersDark: prefersDark,
      onUiInvalidate: () => this.syncDomChrome(),
      onSheetChange: (ev) => {
        this.syncDomChrome();
        this.inputController?.repositionTextareaMirror();
        this.renderer?.invalidate();
        if (
          !this.hasExternalBackendObserverProxy &&
          typeof CustomEvent !== 'undefined'
        ) {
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

  get backend(): SheetBackend {
    return this.controller.backend;
  }

  set backend(next: SheetBackend) {
    const prev = this.controller.backend;
    this.hasExternalBackendObserverProxy =
      next !== prev &&
      next.instanceId !== undefined &&
      next.instanceId === prev.instanceId;
    this.controller.backend = next;
    this.renderer?.setBackend(next);
    this.inputController?.setBackend(next);
    this.syncDomChrome();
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

  get ariaLiveElement(): HTMLDivElement | null {
    return this.ariaLiveEl;
  }

  get ariaActiveCellElement(): HTMLDivElement | null {
    return this.ariaCellEl;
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
    if (this.resizeRafId !== null && typeof cancelAnimationFrame === 'function') {
      cancelAnimationFrame(this.resizeRafId);
      this.resizeRafId = null;
    }
    for (const fn of this.cleanupFns) {
      fn();
    }
    this.cleanupFns.length = 0;
    this.activeTabRename = null;
    this.pendingTabRefreshAfterRename = false;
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
        this.inputController?.repositionTextareaMirror();
        this.renderer?.renderNow();
        break;
      }
      case 'locale': {
        const loc: SupportedLocaleId = newValue && newValue.trim().length > 0 ? newValue.trim() : 'vi-VN';
        this.controller.setLocale(loc);
        this.rebuildToolbarDom();
        this.syncDomChrome();
        this.renderer?.renderNow();
        break;
      }
      case 'compact-toolbar': {
        if (this.rootEl) {
          this.rootEl.dataset['compact'] = this.hasAttribute('compact-toolbar') ? 'true' : 'false';
        }
        break;
      }
      case 'readonly': {
        this.inputController?.setReadOnly(this.hasAttribute('readonly'));
        break;
      }
    }
  }

  /* --------------------------------------------------------------------------
   * Public Web Component Methods
   * -------------------------------------------------------------------------- */

  async loadBytes(bytes: Uint8Array, recalculate = false): Promise<void> {
    await this.backend.loadBytes(bytes, recalculate);
    this.syncDomChrome();
    this.renderer?.renderNow();
  }

  async saveXlsx(): Promise<Uint8Array> {
    return this.backend.saveXlsx();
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

  /* --------------------------------------------------------------------------
   * Shadow DOM Construction
   * -------------------------------------------------------------------------- */

  private buildShadowDom(): void {
    const shadow = this.attachShadow({ mode: 'open' });

    const styleEl = document.createElement('style');
    styleEl.textContent = buildSpreadsheetShadowCss();
    shadow.appendChild(styleEl);

    const root = document.createElement('div');
    root.className = 'rs-root';
    root.dataset['rsRoot'] = 'true';
    root.dataset['rsTheme'] = this.controller.effectiveThemeMode;
    root.dataset['compact'] = this.hasAttribute('compact-toolbar') ? 'true' : 'false';
    this.rootEl = root;

    // 1. Toolbar
    const toolbar = document.createElement('div');
    toolbar.className = 'rs-toolbar';
    toolbar.setAttribute('role', 'toolbar');
    this.toolbarEl = toolbar;
    root.appendChild(toolbar);

    // 2. Formula Bar (Name Box + fx + resizable Formula Input + Autocomplete)
    const formulaBar = document.createElement('div');
    formulaBar.className = 'rs-formula-bar';

    const nameBox = document.createElement('input');
    nameBox.type = 'text';
    nameBox.className = 'rs-name-box';
    nameBox.value = 'A1';
    nameBox.setAttribute('aria-label', this.controller.messages.nameBoxLabel);
    nameBox.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        const parsed = parseRangeAddress(nameBox.value);
        if (parsed) {
          this.inputController?.selectRange(parsed);
          this.mirrorEl?.focus({ preventScroll: true });
        }
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.mirrorEl?.focus({ preventScroll: true });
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
    formulaInput.placeholder = this.controller.messages.formulaPlaceholder;
    formulaInput.addEventListener('input', () => {
      this.inputController?.setDraftFromFormulaBar(formulaInput.value);
      this.refreshAutocomplete(formulaInput.value, formulaInput.selectionStart ?? formulaInput.value.length);
    });
    formulaInput.addEventListener('keydown', (e) => this.handleFormulaBarKeyDown(e));
    this.formulaInputEl = formulaInput;

    const acBox = document.createElement('div');
    acBox.className = 'rs-autocomplete';
    acBox.setAttribute('role', 'listbox');
    acBox.hidden = true;
    this.autocompleteEl = acBox;

    formulaWrap.append(formulaInput, acBox);

    // 1–3 line drag resizer on bottom edge of formula bar (docs/DESIGN.md §4.2)
    const formulaResizer = document.createElement('div');
    formulaResizer.className = 'rs-formula-resizer';
    formulaResizer.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      const startY = e.clientY;
      const startH = formulaInput.offsetHeight || 32;
      const onMove = (me: PointerEvent): void => {
        const nextH = Math.min(76, Math.max(32, startH + (me.clientY - startY)));
        formulaInput.style.height = `${nextH}px`;
      };
      const onUp = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
    });

    formulaBar.append(nameBox, fxBadge, formulaWrap, formulaResizer);
    root.appendChild(formulaBar);

    // 2b. Accessible Inline Alert Banner for File I/O, Plugin, and LAN Sync Errors (B8)
    const errorBanner = document.createElement('div');
    errorBanner.className = 'rs-error-banner';
    errorBanner.setAttribute('role', 'alert');
    errorBanner.hidden = true;

    const errorBannerText = document.createElement('span');
    errorBannerText.className = 'rs-error-banner-text';

    const errorBannerClose = document.createElement('button');
    errorBannerClose.type = 'button';
    errorBannerClose.className = 'rs-btn';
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
    mirror.setAttribute('autocomplete', 'off');
    mirror.setAttribute('autocorrect', 'off');
    mirror.setAttribute('autocapitalize', 'off');
    mirror.setAttribute('spellcheck', 'false');
    mirror.setAttribute('aria-label', 'Spreadsheet Cell Editor');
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

    // Hidden file input for CSV / XLS / XLSX import
    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.accept = '.csv,.tsv,.xls,.xlsx';
    fileInput.hidden = true;
    fileInput.addEventListener('change', async () => {
      const file = fileInput.files?.[0];
      fileInput.value = '';
      if (!file) return;
      try {
        const buf = new Uint8Array(await file.arrayBuffer());
        await this.loadBytes(buf, false);
        this.dismissErrorBanner();
      } catch (err) {
        this.reportUiError('data', err, this.controller.messages.importError);
      }
    });
    this.fileInputEl = fileInput;
    root.appendChild(fileInput);

    shadow.appendChild(root);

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

    this.inputController?.dispose();
    this.inputController = new SpreadsheetInputController({
      backend: this.backend,
      renderer: this.renderer,
      textarea: mirror as unknown as ConstructorParameters<
        typeof SpreadsheetInputController
      >[0]['textarea'],
      ariaLiveRegion: this.ariaLiveEl,
      ariaActiveCellNode: this.ariaCellEl,
      readOnly: this.hasAttribute('readonly'),
      callbacks: {
        onSelectionChange: (info) => {
          if (this.nameBoxEl) {
            this.nameBoxEl.value = info.addressLabel;
          }
          if (this.formulaInputEl && !this.inputController?.isEditing) {
            const ac = info.activeCell;
            if (ac) {
              const snap = this.backend.getCellSnapshot(
                this.backend.getActiveSheetIndex(),
                ac.row,
                ac.col,
              );
              this.formulaInputEl.value = snap.formula ?? snap.editText;
            } else {
              this.formulaInputEl.value = '';
            }
          }
          this.controller.broadcastLocalPresence(info.activeCell, info.primaryRange);
          this.updateStatusBar();
          this.syncToolbarActiveStates();
        },
        onEditDraftChange: (draftText, isEditing) => {
          if (!this.formulaInputEl) return;
          if (isEditing) {
            if (this.shadowRoot?.activeElement !== this.formulaInputEl) {
              this.formulaInputEl.value = draftText;
              this.refreshAutocomplete(draftText, draftText.length);
            }
          } else {
            this.hideAutocomplete();
            const ac = this.inputController?.currentActiveCell;
            if (ac) {
              const snap = this.backend.getCellSnapshot(
                this.backend.getActiveSheetIndex(),
                ac.row,
                ac.col,
              );
              this.formulaInputEl.value = snap.formula ?? snap.editText;
            }
          }
        },
        onDataMutated: () => {
          void this.controller.broadcastLocalChanges();
          this.updateStatusBar();
        },
        onClipboardWrite: (payload) => {
          if (typeof navigator !== 'undefined' && navigator.clipboard) {
            try {
              if (typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
                const item = new ClipboardItem({
                  'text/html': new Blob([payload.html], { type: 'text/html' }),
                  'text/plain': new Blob([payload.plainText], { type: 'text/plain' }),
                });
                void navigator.clipboard.write([item]).catch(() => {});
              } else {
                void navigator.clipboard.writeText(payload.plainText).catch(() => {});
              }
            } catch {
              // Ignore browser clipboard permission denials; internalClipboard still works seamlessly
            }
          }
        },
        onRequestFind: (replaceMode) => this.showFindReplaceBar(replaceMode),
        onRequestPrint: () => this.showPrintPreviewDialog(),
        onRequestFilterPopup: (col, rect) => {
          const pos = this.stageToRootCoords(rect.x, rect.y + 4);
          this.showFilterPopup(col, pos.x, pos.y);
        },
        onRequestContextMenu: (info) => {
          const pos = this.stageToRootCoords(info.clientX, info.clientY);
          this.showContextMenu(info.target, pos.x, pos.y, info.row, info.col);
        },
        onSheetSwitched: () => {
          this.syncDomChrome();
        },
      },
    });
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
    if (this.errorBannerEl) {
      this.errorBannerEl.hidden = true;
    }
    if (this.errorBannerTextEl) {
      this.errorBannerTextEl.textContent = '';
    }
  }

  private formatUiErrorMessage(err: unknown, fallbackGuidance: string): string {
    const detail =
      err instanceof Error && err.message.trim().length > 0
        ? err.message.trim()
        : typeof err === 'string' && err.trim().length > 0
          ? err.trim()
          : '';
    if (!detail) {
      return fallbackGuidance;
    }
    return detail === fallbackGuidance ? detail : `${fallbackGuidance} (${detail})`;
  }

  private reportUiError(
    source: 'data' | 'plugin' | 'collab' | 'element',
    err: unknown,
    fallbackGuidance: string,
    showBanner = true,
  ): string {
    const message = this.formatUiErrorMessage(err, fallbackGuidance);
    const code =
      err && typeof err === 'object' && 'code' in err
        ? (err as { code?: string | number }).code
        : undefined;

    if (showBanner && this.errorBannerEl && this.errorBannerTextEl) {
      if (this.errorBannerCloseLabelNeedsSync()) {
        const btn = this.errorBannerEl.querySelector<HTMLButtonElement>('button');
        if (btn) {
          btn.title = this.controller.messages.close;
          btn.setAttribute('aria-label', this.controller.messages.close);
        }
      }
      this.errorBannerTextEl.textContent = message;
      this.errorBannerEl.hidden = false;
    }

    if (typeof CustomEvent !== 'undefined') {
      this.dispatchEvent(
        new CustomEvent('rs-error', {
          detail: {
            source,
            ...(code !== undefined ? { code } : {}),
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
    const btn = this.errorBannerEl?.querySelector<HTMLButtonElement>('button');
    return Boolean(btn && btn.title !== this.controller.messages.close);
  }

  private bindCanvasPointerAndWheel(canvas: HTMLCanvasElement, stage: HTMLDivElement): void {
    canvas.addEventListener('contextmenu', (e) => e.preventDefault());
    canvas.addEventListener('mousedown', (e) => {
      if (e.button === 0) {
        e.preventDefault();
      }
    });
    canvas.addEventListener('pointerdown', (e) => {
      this.closeFloatingMenus();
      if (e.button === 0) {
        e.preventDefault();
        try {
          canvas.setPointerCapture(e.pointerId);
        } catch {
          // Synthetic events may not carry active pointerId
        }
      }
      this.inputController?.handlePointerDown(e);
    });
    canvas.addEventListener('pointermove', (e) => {
      this.inputController?.handlePointerMove(e);
    });
    canvas.addEventListener('pointerup', (e) => {
      try {
        if (canvas.hasPointerCapture(e.pointerId)) {
          canvas.releasePointerCapture(e.pointerId);
        }
      } catch {
        // Ignore
      }
      this.inputController?.handlePointerUp();
    });

    stage.addEventListener(
      'wheel',
      (e) => {
        if (!this.renderer) return;
        e.preventDefault();
        const vp = this.renderer.viewport;
        const sheetIdx = this.backend.getActiveSheetIndex();
        const metrics = this.backend.getSheetMetrics(sheetIdx);
        const dx = e.shiftKey && e.deltaX === 0 ? e.deltaY : e.deltaX;
        const dy = e.shiftKey && e.deltaX === 0 ? 0 : e.deltaY;
        const maxScrollX = Math.max(0, metrics.totalContentWidthPx - vp.viewportWidth + 120);
        const maxScrollY = Math.max(0, metrics.totalContentHeightPx - vp.viewportHeight + 60);

        this.renderer.setViewport({
          scrollX: Math.min(maxScrollX, Math.max(0, vp.scrollX + dx)),
          scrollY: Math.min(maxScrollY, Math.max(0, vp.scrollY + dy)),
        });
        this.inputController?.repositionTextareaMirror();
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
        if (target instanceof HTMLElement && target.classList.contains('rs-modal-scrim')) {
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
        const sheets = this.backend.listSheets();
        if (sheets.length > 1) {
          this.inputController?.commitEdit();
          const curIdx = this.backend.getActiveSheetIndex();
          const nextIdx =
            e.key === 'PageDown'
              ? Math.min(sheets.length - 1, curIdx + 1)
              : Math.max(0, curIdx - 1);
          if (nextIdx !== curIdx) {
            this.backend.setActiveSheetIndex(nextIdx);
            this.syncDomChrome();
            this.inputController?.repositionTextareaMirror();
            this.renderer?.renderNow();
          }
        }
      }
    });

    // Native system paste handler (reads Excel HTML + TSV directly from OS clipboard!)
    this.rootEl?.addEventListener('paste', (e: ClipboardEvent) => {
      if (
        this.inputController?.isEditing ||
        this.shadowRoot?.activeElement === this.formulaInputEl
      ) {
        return;
      }
      const dt = e.clipboardData;
      if (!dt) return;
      const html = dt.getData('text/html');
      const plainText = dt.getData('text/plain');
      if (html || plainText) {
        e.preventDefault();
        this.inputController?.pasteClipboardData({ html, plainText });
      }
    });
  }

  private setupMediaAndResizeObservers(): void {
    if (typeof window === 'undefined') return;

    if (this.canvasStageEl && this.renderer) {
      const initialRect = this.canvasStageEl.getBoundingClientRect();
      if (initialRect.width > 0 && initialRect.height > 0) {
        const w = Math.max(100, Math.round(initialRect.width));
        const h = Math.max(100, Math.round(initialRect.height));
        const dpr = window.devicePixelRatio || 1;
        this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, false);
      }
    }

    if (typeof ResizeObserver !== 'undefined' && this.canvasStageEl) {
      this.resizeObserver = new ResizeObserver((entries) => {
        const entry = entries[0];
        if (!entry || !this.renderer) return;
        const w = Math.max(100, Math.round(entry.contentRect.width));
        const h = Math.max(100, Math.round(entry.contentRect.height));
        const dpr = window.devicePixelRatio || 1;
        const cur = this.renderer.viewport;
        if (cur.viewportWidth === w && cur.viewportHeight === h && cur.dpr === dpr) {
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
          });
        } else {
          this.renderer.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, true);
          this.inputController?.repositionTextareaMirror();
        }
      });
      this.resizeObserver.observe(this.canvasStageEl);
    }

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
    }
  }

  private applyAttributesFromHost(): void {
    const themeAttr = this.getAttribute('theme');
    if (themeAttr === 'dark' || themeAttr === 'auto' || themeAttr === 'light') {
      this.controller.setThemePreference(themeAttr);
    }
    const modeAttr = this.getAttribute('mode');
    if (modeAttr === 'table' || modeAttr === 'sheet') {
      this.controller.setMode(modeAttr);
    }
    const locAttr = this.getAttribute('locale');
    if (locAttr) {
      this.controller.setLocale(locAttr);
    }
    this.applyThemeLive();
  }

  /** Updates Shadow DOM theme, active cell editor, open popups, and Canvas synchronously without destroying focus (GD8). */
  private applyThemeLive(): void {
    if (this.rootEl) {
      this.rootEl.dataset['rsTheme'] = this.controller.effectiveThemeMode;
    }
    this.renderer?.setTheme(this.controller.themeTokens);
    this.inputController?.repositionTextareaMirror();
    this.updateThemeToggleButtonDom();
  }

  private updateThemeToggleButtonDom(): void {
    const btn = this.toolbarEl?.querySelector<HTMLButtonElement>('[data-cmd="toggle-theme"]');
    if (!btn) return;
    const isDark = this.controller.effectiveThemeMode === 'dark';
    btn.innerHTML = renderIconSvg(isDark ? 'sun' : 'moon', { size: 16, strokeWidth: 1.5 });
    btn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
  }

  /* --------------------------------------------------------------------------
   * Mac-Style Formatting Toolbar Construction
   * -------------------------------------------------------------------------- */

  private rebuildToolbarDom(): void {
    if (!this.toolbarEl) return;
    const msg = this.controller.messages;
    const tb = this.toolbarEl;
    tb.innerHTML = '';

    const makeIconBtn = (
      icon: IconName,
      title: string,
      onClick: (btn: HTMLButtonElement) => void,
      dataId?: string,
    ): HTMLButtonElement => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-btn';
      btn.title = title;
      btn.setAttribute('aria-label', title);
      if (dataId) btn.dataset['cmd'] = dataId;
      btn.innerHTML = renderIconSvg(icon, { size: 16, strokeWidth: 1.5 });
      btn.addEventListener('click', () => onClick(btn));
      return btn;
    };

    const addSep = (): void => {
      const s = document.createElement('span');
      s.className = 'rs-tb-sep';
      s.setAttribute('aria-hidden', 'true');
      tb.appendChild(s);
    };

    // Group 1: Undo / Redo
    const gHistory = document.createElement('div');
    gHistory.className = 'rs-tb-group';
    gHistory.append(
      makeIconBtn('undo', msg.undo, () => {
        if (this.backend.undo(Date.now())) {
          this.renderer?.invalidate();
          this.syncDomChrome();
        }
      }),
      makeIconBtn('redo', msg.redo, () => {
        if (this.backend.redo(Date.now())) {
          this.renderer?.invalidate();
          this.syncDomChrome();
        }
      }),
    );
    tb.appendChild(gHistory);
    addSep();

    // Group 2: Font Family & Size
    const gFont = document.createElement('div');
    gFont.className = 'rs-tb-group';

    const fontSel = document.createElement('select');
    fontSel.className = 'rs-select';
    fontSel.title = msg.fontFamily;
    fontSel.setAttribute('aria-label', msg.fontFamily);
    for (const f of ['Inter', 'Be Vietnam Pro', 'JetBrains Mono', 'Segoe UI']) {
      const opt = document.createElement('option');
      opt.value = f;
      opt.textContent = f;
      fontSel.appendChild(opt);
    }
    fontSel.addEventListener('change', () => this.applyStyleToSelection({ fontFamily: fontSel.value }));

    const sizeSel = document.createElement('select');
    sizeSel.className = 'rs-select rs-tabular-nums';
    sizeSel.title = msg.fontSize;
    sizeSel.setAttribute('aria-label', msg.fontSize);
    for (const sz of [10, 11, 12, 13, 14, 16, 18, 20, 24]) {
      const opt = document.createElement('option');
      opt.value = String(sz);
      opt.textContent = String(sz);
      if (sz === 11) opt.selected = true;
      sizeSel.appendChild(opt);
    }
    sizeSel.addEventListener('change', () =>
      this.applyStyleToSelection({ fontSizePt: Number(sizeSel.value) }),
    );

    gFont.append(fontSel, sizeSel);
    tb.appendChild(gFont);
    addSep();

    // Group 3: B / I / U / S
    const gStyle = document.createElement('div');
    gStyle.className = 'rs-tb-group';
    gStyle.append(
      makeIconBtn('bold', msg.bold, () => this.toggleStyleBool('bold'), 'bold'),
      makeIconBtn('italic', msg.italic, () => this.toggleStyleBool('italic'), 'italic'),
      makeIconBtn('underline', msg.underline, () => this.toggleStyleBool('underline'), 'underline'),
      makeIconBtn('strikethrough', msg.strikethrough, () => this.toggleStyleBool('strike'), 'strike'),
    );
    tb.appendChild(gStyle);
    addSep();

    // Group 4: Align, Wrap, Merge, Borders, Fill/Text Color
    const gLayout = document.createElement('div');
    gLayout.className = 'rs-tb-group';
    gLayout.append(
      makeIconBtn('align-left', msg.alignLeft, () => this.applyStyleToSelection({ hAlign: 'left' }), 'align-left'),
      makeIconBtn('align-center', msg.alignCenter, () => this.applyStyleToSelection({ hAlign: 'center' }), 'align-center'),
      makeIconBtn('align-right', msg.alignRight, () => this.applyStyleToSelection({ hAlign: 'right' }), 'align-right'),
      makeIconBtn('wrap', msg.wrapText, () => this.toggleStyleBool('wrap'), 'wrap'),
      makeIconBtn('merge', msg.mergeCells, () => this.toggleMergeSelection(), 'merge'),
      makeIconBtn('borders', msg.borders, (btn) => this.showBordersMenu(btn)),
    );

    const makeSwatchBtn = (
      icon: IconName,
      title: string,
      getColor: () => string,
      onOpen: (btn: HTMLButtonElement) => void,
    ): HTMLButtonElement => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-btn rs-btn-swatch';
      btn.title = title;
      btn.setAttribute('aria-label', title);
      btn.innerHTML =
        renderIconSvg(icon, { size: 14, strokeWidth: 1.5 }) +
        `<span class="rs-swatch-bar" style="background:${getColor()}"></span>`;
      btn.addEventListener('click', () => onOpen(btn));
      return btn;
    };

    gLayout.append(
      makeSwatchBtn('fill-color', msg.fillColor, () => this.fillSwatchColor, (btn) =>
        this.showColorSwatchPopover(btn, SWATCH_COLORS_FILL, this.fillSwatchColor, (c) => {
          if (c) {
            this.fillSwatchColor = c;
            const bar = btn.querySelector<HTMLElement>('.rs-swatch-bar');
            if (bar) bar.style.background = c;
          }
          this.applyStyleToSelection({ bgColor: c });
        }),
      ),
      makeSwatchBtn('text-color', msg.textColor, () => this.textSwatchColor, (btn) =>
        this.showColorSwatchPopover(btn, SWATCH_COLORS_TEXT, this.textSwatchColor, (c) => {
          if (c) {
            this.textSwatchColor = c;
            const bar = btn.querySelector<HTMLElement>('.rs-swatch-bar');
            if (bar) bar.style.background = c;
          }
          this.applyStyleToSelection({ fgColor: c });
        }),
      ),
    );
    tb.appendChild(gLayout);
    addSep();

    // Group 5: Number Format (`vi-VN` / `%` / `₫` / Date / Text / Checkbox)
    const fmtSel = document.createElement('select');
    fmtSel.className = 'rs-select';
    fmtSel.title = msg.numberFormat;
    fmtSel.setAttribute('aria-label', msg.numberFormat);
    const fmtOptions: readonly [string, string][] = [
      ['general', msg.fmtGeneral],
      ['number', msg.fmtNumber],
      ['percent', msg.fmtPercent],
      ['currency', msg.fmtCurrency],
      ['date', msg.fmtDate],
      ['text', msg.fmtText],
      ['checkbox', msg.fmtCheckbox],
    ];
    for (const [val, label] of fmtOptions) {
      const opt = document.createElement('option');
      opt.value = val;
      opt.textContent = label;
      fmtSel.appendChild(opt);
    }
    fmtSel.addEventListener('change', () => {
      if (fmtSel.value === 'checkbox') {
        this.applyStyleToSelection({ checkbox: true });
      } else {
        this.applyStyleToSelection({
          checkbox: false,
          numberFormat: fmtSel.value as NonNullable<CellStylePatch['numberFormat']>,
        });
      }
    });
    tb.appendChild(fmtSel);
    addSep();

    // Group 6: Freeze, Filter, Sort, Quick SUM, Find
    const gData = document.createElement('div');
    gData.className = 'rs-tb-group';
    gData.append(
      makeIconBtn('freeze', msg.freezePanes, (btn) => this.showFreezeMenu(btn)),
      makeIconBtn('filter', msg.filter, () => this.toggleAutoFilter(), 'filter'),
      makeIconBtn('sort-asc', msg.sortAsc, () => this.sortActiveColumn('asc')),
      makeIconBtn('sort-desc', msg.sortDesc, () => this.sortActiveColumn('desc')),
      makeIconBtn('sum', msg.quickSum, () => this.insertQuickSum()),
      makeIconBtn('search', msg.findReplace, () => this.showFindReplaceBar(false)),
    );
    tb.appendChild(gData);
    addSep();

    // Group 7: Import, Export, Print/PDF, LAN Share, Theme Toggle
    const gApp = document.createElement('div');
    gApp.className = 'rs-tb-group';
    const isDark = this.controller.effectiveThemeMode === 'dark';
    const themeBtn = makeIconBtn(
      isDark ? 'sun' : 'moon',
      msg.toggleTheme,
      () => {
        const next = this.controller.effectiveThemeMode === 'dark' ? 'light' : 'dark';
        this.setTheme(next);
      },
      'toggle-theme',
    );
    themeBtn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
    gApp.append(
      makeIconBtn('upload', msg.importFile, () => this.fileInputEl?.click()),
      makeIconBtn('download', msg.exportXlsx, (btn) => this.showExportMenu(btn)),
      makeIconBtn('print', msg.printPdf, (btn) => {
        this.lastPopupTrigger = btn;
        this.showPrintPreviewDialog(btn);
      }),
      makeIconBtn('share-lan', msg.shareLan, (btn) => {
        this.lastPopupTrigger = btn;
        this.showLanShareDialog(btn);
      }),
      themeBtn,
    );
    tb.appendChild(gApp);

    // Group 8: Dynamic PluginRegistry ToolbarSlotItems
    const pluginItems = this.plugins.getToolbarItems();
    if (pluginItems.length > 0) {
      addSep();
      const gPlugins = document.createElement('div');
      gPlugins.className = 'rs-tb-group';
      for (const item of pluginItems) {
        const ctx = this.buildUiSlotContext();
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rs-btn';
        btn.title = item.tooltip ?? item.label;
        btn.setAttribute('aria-label', item.label);
        if (item.isDisabled?.(ctx)) btn.disabled = true;
        if (item.isActive?.(ctx)) btn.setAttribute('aria-pressed', 'true');
        btn.innerHTML = item.icon
          ? `${safeRenderIcon(item.icon, 15)}<span>${escapeText(item.label)}</span>`
          : `<span>${escapeText(item.label)}</span>`;
        btn.addEventListener('click', () => {
          void Promise.resolve(
            this.plugins.executeToolbarItem(item.id, this.buildUiSlotContext()),
          ).catch((err) => {
            this.reportUiError('plugin', err, this.controller.messages.pluginActionError);
          });
        });
        gPlugins.appendChild(btn);
      }
      tb.appendChild(gPlugins);
    }

    this.syncToolbarActiveStates();
  }

  private syncToolbarActiveStates(): void {
    if (!this.toolbarEl) return;
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);

    const setPressed = (cmd: string, active: boolean): void => {
      const btn = this.toolbarEl?.querySelector<HTMLButtonElement>(`[data-cmd="${cmd}"]`);
      if (btn) btn.setAttribute('aria-pressed', active ? 'true' : 'false');
    };

    setPressed('bold', Boolean(snap.style.bold));
    setPressed('italic', Boolean(snap.style.italic));
    setPressed('underline', Boolean(snap.style.underline));
    setPressed('strike', Boolean(snap.style.strike));
    setPressed('wrap', Boolean(snap.style.wrap));
    setPressed('align-left', snap.style.hAlign === 'left');
    setPressed('align-center', snap.style.hAlign === 'center');
    setPressed('align-right', snap.style.hAlign === 'right');
    setPressed('merge', this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col) !== null);
    setPressed('filter', this.backend.getAutoFilterRange(sheetIdx) !== null);
  }

  /* --------------------------------------------------------------------------
   * Sheet Tab Bar & Status Bar Footer
   * -------------------------------------------------------------------------- */

  private syncDomChrome(): void {
    this.renderSheetTabs();
    this.updateStatusBar();
    this.syncToolbarActiveStates();
  }

  private renderSheetTabs(): void {
    if (!this.tabsStripEl) return;
    const strip = this.tabsStripEl;

    // GD6 protection: NEVER blow away `strip.innerHTML` while the user is actively typing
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

    strip.innerHTML = '';

    // All-sheets dropdown button (28x28px desktop / 44x44px mobile — docs/DESIGN.md §4.2)
    const listBtn = document.createElement('button');
    listBtn.type = 'button';
    listBtn.className = 'rs-btn';
    listBtn.title = msg.allSheets;
    listBtn.setAttribute('aria-label', msg.allSheets);
    listBtn.innerHTML = renderIconSvg('table', { size: 15 });
    listBtn.addEventListener('click', () => this.showAllSheetsMenu(listBtn));
    strip.appendChild(listBtn);

    for (const s of sheets) {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'rs-sheet-tab';
      tab.dataset['sheetId'] = String(s.id);
      tab.dataset['sheetIdx'] = String(s.index);
      tab.setAttribute('role', 'tab');
      tab.setAttribute('aria-selected', s.index === activeIdx ? 'true' : 'false');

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
        if (s.index !== this.backend.getActiveSheetIndex()) {
          this.inputController?.commitEdit();
          this.backend.setActiveSheetIndex(s.index);
          this.syncDomChrome();
          this.renderer?.renderNow();
        }
      });

      tab.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
          e.preventDefault();
          const tabBtns = Array.from(strip.querySelectorAll<HTMLButtonElement>('.rs-sheet-tab'));
          const curPos = tabBtns.indexOf(tab);
          if (curPos >= 0 && tabBtns.length > 0) {
            const delta = e.key === 'ArrowRight' ? 1 : -1;
            const nextBtn = tabBtns[(curPos + delta + tabBtns.length) % tabBtns.length];
            nextBtn?.focus();
          }
        } else if (e.key === 'F2') {
          e.preventDefault();
          this.beginInlineTabRename(tab, s.index, s.id, s.name);
        } else if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) {
          e.preventDefault();
          const rect = tab.getBoundingClientRect();
          const rootRect = this.rootEl?.getBoundingClientRect() ?? rect;
          this.lastPopupTrigger = tab;
          this.showSheetTabContextMenu(
            s.index,
            rect.left - rootRect.left,
            Math.max(40, rect.top - rootRect.top - 80),
          );
        }
      });

      tab.addEventListener('dblclick', () => this.beginInlineTabRename(tab, s.index, s.id, s.name));
      tab.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        const rect = tab.getBoundingClientRect();
        const rootRect = this.rootEl?.getBoundingClientRect() ?? rect;
        this.lastPopupTrigger = tab;
        this.showSheetTabContextMenu(
          s.index,
          rect.left - rootRect.left,
          Math.max(40, rect.top - rootRect.top - 80),
        );
      });

      strip.appendChild(tab);
    }

    // `+` Add Sheet button (28x28px desktop / 44x44px mobile)
    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = 'rs-btn';
    addBtn.title = msg.addSheet;
    addBtn.setAttribute('aria-label', msg.addSheet);
    addBtn.innerHTML = renderIconSvg('plus', { size: 15 });
    addBtn.addEventListener('click', () => {
      this.backend.addSheet();
      this.syncDomChrome();
      this.renderer?.renderNow();
    });
    strip.appendChild(addBtn);
  }

  private populateSheetTabPeerDots(
    container: HTMLElement,
    sheetId: number,
    sheetIdx: number,
    peers: readonly SyncPeerPresence[],
  ): void {
    container.innerHTML = '';
    const sheetPeers = peers.filter(
      (p) => p.activeSheetId === sheetId || p.activeSheetId === sheetIdx,
    );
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
        this.backend.renameSheet(targetIdx, input.value.trim());
      }
      if (hadPending || true) {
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
        finish(false);
        this.mirrorEl?.focus({ preventScroll: true });
      }
    });
    input.addEventListener('blur', () => finish(true));
  }

  private updateStatusBar(): void {
    if (!this.statusRightEl) return;
    const box = this.statusRightEl;
    const msg = this.controller.messages;
    const locale = this.controller.locale;
    box.innerHTML = '';

    // 1. LAN Collaboration Sync Chip + Active Viewer Badges
    const syncState = this.controller.syncState;
    const syncChip = document.createElement('span');
    syncChip.className = 'rs-sync-chip';
    syncChip.dataset['state'] = syncState;
    syncChip.textContent =
      syncState === 'connected'
        ? msg.syncConnected
        : syncState === 'connecting' || syncState === 'reconnecting'
          ? msg.syncConnecting
          : syncState === 'error'
            ? msg.syncError
            : msg.syncOffline;
    box.appendChild(syncChip);

    for (const peer of this.controller.activePeers.slice(0, 3)) {
      const pColor = getPeerPresenceColor(peer.colorSlot);
      const pill = document.createElement('span');
      pill.className = 'rs-sync-chip';
      pill.style.background = pColor.tagFill;
      pill.style.color = pColor.tagText;
      pill.textContent = peer.displayName;
      box.appendChild(pill);
    }

    // 2. Selection Aggregates (`Đếm | Tổng | Trung bình` in tabular-nums, grouped with its divider)
    const ranges = this.inputController?.allSelectedRanges ?? [];
    if (ranges.length > 0) {
      const agg = this.backend.getSelectionAggregates(this.backend.getActiveSheetIndex(), ranges);
      if (agg.count > 1) {
        const aggGroup = document.createElement('span');
        aggGroup.className = 'rs-agg-group';

        const div = document.createElement('span');
        div.className = 'rs-status-divider';
        aggGroup.appendChild(div);

        const aggEl = document.createElement('span');
        aggEl.className = 'rs-tabular-nums rs-agg-text';
        const parts: string[] = [`${msg.statusCount}: ${agg.count}`];
        if (agg.sum !== null && agg.average !== null) {
          parts.push(
            `${msg.statusSum}: ${formatNumberForLocale(agg.sum, locale, { useGrouping: true, maxFractionDigits: 2 })}`,
          );
          parts.push(
            `${msg.statusAvg}: ${formatNumberForLocale(agg.average, locale, { useGrouping: true, maxFractionDigits: 2 })}`,
          );
        }
        aggEl.textContent = parts.join('  |  ');
        aggGroup.appendChild(aggEl);
        box.appendChild(aggGroup);
      }
    }

    // 3. PluginRegistry Status Bar Widgets
    for (const w of this.plugins.renderStatusBarWidgets(this.buildUiSlotContext())) {
      const wSpan = document.createElement('span');
      if (w.state.tabularNums) wSpan.className = 'rs-tabular-nums';
      if (w.state.tooltip) wSpan.title = w.state.tooltip;
      wSpan.textContent = w.state.text;
      box.appendChild(wSpan);
    }

    // 4. Zoom Control (50%..200% in tabular-nums)
    const zDiv = document.createElement('span');
    zDiv.className = 'rs-status-divider';
    box.appendChild(zDiv);

    const zoomSel = document.createElement('select');
    zoomSel.className = 'rs-select rs-zoom-select rs-tabular-nums';
    zoomSel.setAttribute('aria-label', 'Zoom');
    const curZoomPct = Math.round((this.renderer?.viewport.zoom ?? 1) * 100);
    for (const pct of [50, 75, 100, 125, 150, 200]) {
      const opt = document.createElement('option');
      opt.value = String(pct);
      opt.textContent = `${pct}%`;
      if (pct === curZoomPct) opt.selected = true;
      zoomSel.appendChild(opt);
    }
    zoomSel.addEventListener('change', () => {
      const z = Number(zoomSel.value) / 100;
      this.renderer?.setViewport({ zoom: z }, true);
      this.inputController?.repositionTextareaMirror();
    });
    box.appendChild(zoomSel);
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
  }

  private hideAutocomplete(): void {
    if (this.autocompleteEl) {
      this.autocompleteEl.hidden = true;
      this.autocompleteEl.innerHTML = '';
    }
    this.acEntries = [];
  }

  private acceptAutocompleteEntry(entry: FunctionAutocompleteEntry): void {
    const input = this.formulaInputEl;
    if (!input) return;
    const caret = input.selectionStart ?? input.value.length;
    const extracted = extractFormulaFunctionPrefix(input.value, caret);
    if (!extracted) return;

    const inserted = `${entry.name}(`;
    const nextText =
      input.value.slice(0, extracted.tokenStart) + inserted + input.value.slice(caret);
    const nextPos = extracted.tokenStart + inserted.length;

    input.value = nextText;
    input.setSelectionRange(nextPos, nextPos);
    this.inputController?.setDraftFromFormulaBar(nextText);
    this.hideAutocomplete();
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

    if (e.key === 'F4' && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      const res = toggleFormulaReferenceLock(
        this.formulaInputEl.value,
        this.formulaInputEl.selectionStart ?? 0,
        this.formulaInputEl.selectionEnd ?? 0,
      );
      if (res.changed) {
        this.formulaInputEl.value = res.text;
        this.formulaInputEl.setSelectionRange(res.selectionStart, res.selectionEnd);
        this.inputController?.setDraftFromFormulaBar(res.text);
      }
      return;
    }

    if (e.key === 'Enter' && !e.altKey) {
      e.preventDefault();
      this.hideAutocomplete();
      this.inputController?.setDraftFromFormulaBar(this.formulaInputEl.value);
      this.inputController?.commitEdit();
      this.mirrorEl?.focus({ preventScroll: true });
      return;
    }

    if (e.key === 'Escape') {
      e.preventDefault();
      this.hideAutocomplete();
      this.inputController?.cancelEdit();
      this.mirrorEl?.focus({ preventScroll: true });
    }
  }

  /* --------------------------------------------------------------------------
   * Popups & Modals (Filter Popup 296px, Context Menu 32px/item, Print Preview, LAN Share)
   * -------------------------------------------------------------------------- */

  private closeFloatingMenus(restoreFocus = false): void {
    if (this.overlayLayerEl) {
      this.overlayLayerEl.innerHTML = '';
    }
    const trigger = this.lastPopupTrigger;
    this.lastPopupTrigger = null;
    if (restoreFocus) {
      if (trigger && trigger.isConnected) {
        trigger.focus({ preventScroll: true });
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
        this.closeFloatingMenus(true);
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

  private showFilterPopup(col: number, rootXPx: number, rootYPx: number): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    const msg = this.controller.messages;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const allValues = this.backend.getColumnDistinctValues(sheetIdx, col);
    const selectedSet = new Set(
      allValues.filter((v) => v.selected).map((v) => v.displayText),
    );

    const popup = document.createElement('div');
    popup.className = 'rs-filter-popup';
    popup.setAttribute('role', 'dialog');
    const maxLeft = Math.max(8, this.rootEl.clientWidth - 304);
    const maxTop = Math.max(8, this.rootEl.clientHeight - 360);
    popup.style.left = `${Math.max(8, Math.min(maxLeft, rootXPx))}px`;
    popup.style.top = `${Math.max(8, Math.min(maxTop, rootYPx))}px`;

    // Top Sort & Clear Actions (32px items)
    const top = document.createElement('div');
    top.className = 'rs-filter-top';

    const addAction = (icon: IconName, label: string, fn: () => void): void => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-menu-item';
      btn.innerHTML = `<span class="rs-menu-item-left">${renderIconSvg(icon, { size: 16 })}<span>${escapeText(label)}</span></span>`;
      btn.addEventListener('click', fn);
      top.appendChild(btn);
    };

    addAction('sort-asc', msg.sortAsc, () => {
      this.backend.sortColumn(sheetIdx, col, 'asc');
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    addAction('sort-desc', msg.sortDesc, () => {
      this.backend.sortColumn(sheetIdx, col, 'desc');
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    addAction('x', msg.clearFilter, () => {
      this.backend.applyColumnFilter(sheetIdx, col, null);
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    });
    popup.appendChild(top);

    // Search input (32px rounded 6px + 20x20 clear button)
    const searchWrap = document.createElement('div');
    searchWrap.className = 'rs-filter-search-wrap';
    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.className = 'rs-input rs-filter-search';
    searchInput.placeholder = msg.filterSearchPlaceholder;

    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.className = 'rs-btn rs-filter-clear-btn';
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

    // Checklist (28px rows, 16x16 checkboxes, right-aligned tabular-nums counts)
    const listEl = document.createElement('div');
    listEl.className = 'rs-filter-list';

    const renderChecklist = (filterQuery: string): void => {
      listEl.innerHTML = '';
      const q = filterQuery.trim().toLowerCase();
      const filtered = allValues.filter((entry) => {
        const label = entry.displayText || msg.blankValue;
        return q.length === 0 || label.toLowerCase().includes(q);
      });

      if (filtered.length === 0) {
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
      allCb.checked = filtered.every((f) => selectedSet.has(f.displayText));
      allCb.addEventListener('change', () => {
        for (const f of filtered) {
          if (allCb.checked) selectedSet.add(f.displayText);
          else selectedSet.delete(f.displayText);
        }
        renderChecklist(searchInput.value);
      });
      const allLeft = document.createElement('span');
      allLeft.className = 'rs-filter-row-left';
      const allTxt = document.createElement('span');
      allTxt.style.fontWeight = '600';
      allTxt.textContent = msg.selectAll;
      allLeft.append(allCb, allTxt);
      allRow.appendChild(allLeft);
      listEl.appendChild(allRow);

      for (const entry of filtered.slice(0, 250)) {
        const row = document.createElement('label');
        row.className = 'rs-filter-row';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.className = 'rs-filter-checkbox';
        cb.checked = selectedSet.has(entry.displayText);
        cb.addEventListener('change', () => {
          if (cb.checked) selectedSet.add(entry.displayText);
          else selectedSet.delete(entry.displayText);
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
        listEl.appendChild(row);
      }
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
      const nextFilter = selectedSet.size === allValues.length ? null : selectedSet;
      this.backend.applyColumnFilter(sheetIdx, col, nextFilter);
      this.closeFloatingMenus(true);
      this.renderer?.invalidate();
    };

    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'rs-btn rs-btn-primary';
    okBtn.textContent = msg.applyOk;
    okBtn.addEventListener('click', applyFilterSelection);

    foot.append(cancelBtn, okBtn);
    popup.appendChild(foot);

    popup.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.closeFloatingMenus(true);
        return;
      }
      if (e.key === 'Enter') {
        const active = this.shadowRoot?.activeElement;
        if (
          active === searchInput ||
          (active instanceof HTMLInputElement && active.type === 'checkbox')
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
        );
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
    searchInput.focus();
  }

  private showContextMenu(
    target: ContextMenuTarget,
    xPx: number,
    yPx: number,
    row: number,
    col: number,
  ): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    const msg = this.controller.messages;
    const sheetIdx = this.backend.getActiveSheetIndex();

    const menu = document.createElement('div');
    menu.className = 'rs-context-menu';
    menu.setAttribute('role', 'menu');
    const maxLeft = Math.max(8, this.rootEl.clientWidth - 204);
    const maxTop = Math.max(8, this.rootEl.clientHeight - 248);
    menu.style.left = `${Math.max(8, Math.min(maxLeft, xPx))}px`;
    menu.style.top = `${Math.max(8, Math.min(maxTop, yPx))}px`;

    const addItem = (
      icon: IconName,
      label: string,
      shortcut: string,
      onClick: () => void,
      danger = false,
    ): void => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-menu-item';
      btn.setAttribute('role', 'menuitem');
      if (danger) btn.dataset['danger'] = 'true';
      btn.innerHTML =
        `<span class="rs-menu-item-left">${renderIconSvg(icon, { size: 16 })}<span>${escapeText(label)}</span></span>` +
        (shortcut ? `<span class="rs-menu-shortcut">${escapeText(shortcut)}</span>` : '');
      btn.addEventListener('click', () => {
        this.closeFloatingMenus();
        onClick();
        this.mirrorEl?.focus({ preventScroll: true });
      });
      menu.appendChild(btn);
    };

    const addSep = (): void => {
      const s = document.createElement('div');
      s.className = 'rs-menu-sep';
      menu.appendChild(s);
    };

    addItem('format-painter', msg.copy, 'Ctrl+C', () => this.inputController?.copySelection(false));
    addItem('format-painter', msg.cut, 'Ctrl+X', () => this.inputController?.copySelection(true));
    addItem('download', msg.paste, 'Ctrl+V', () => {
      const clip = this.inputController?.lastInternalClipboard;
      if (clip) {
        this.inputController?.pasteClipboardData({ html: clip.html, plainText: clip.plainText });
      }
    });
    addSep();

    if (target === 'col-header') {
      addItem('insert-col', msg.insertColLeft, '', () => {
        this.backend.insertCols(sheetIdx, col, 1, Date.now());
        this.renderer?.invalidate();
      });
      addItem('delete', msg.deleteCol, '', () => {
        this.backend.deleteCols(sheetIdx, col, 1, Date.now());
        this.renderer?.invalidate();
      }, true);
    } else if (target === 'row-header') {
      addItem('insert-row', msg.insertRowAbove, '', () => {
        this.backend.insertRows(sheetIdx, row, 1, Date.now());
        this.renderer?.invalidate();
      });
      addItem('delete', msg.deleteRow, '', () => {
        this.backend.deleteRows(sheetIdx, row, 1, Date.now());
        this.renderer?.invalidate();
      }, true);
    } else {
      addItem('insert-row', msg.insertRowAbove, '', () => {
        this.backend.insertRows(sheetIdx, row, 1, Date.now());
        this.renderer?.invalidate();
      });
      addItem('insert-col', msg.insertColLeft, '', () => {
        this.backend.insertCols(sheetIdx, col, 1, Date.now());
        this.renderer?.invalidate();
      });
      addItem('merge', msg.mergeCells, '', () => this.toggleMergeSelection());
      addItem('check', msg.toggleCheckbox, '', () => this.toggleStyleBool('checkbox'));
      addSep();
      addItem('delete', msg.clearContents, 'Del', () => {
        for (const r of this.inputController?.allSelectedRanges ?? []) {
          this.backend.clearRangeContents(sheetIdx, r, Date.now());
        }
        this.renderer?.invalidate();
      }, true);
    }

    // PluginRegistry ContextMenuSlotItems
    const pluginItems = this.plugins.getContextMenuItems(target);
    if (pluginItems.length > 0) {
      addSep();
      const ctx = this.buildUiSlotContext();
      for (const item of pluginItems) {
        if (item.isVisible && !item.isVisible(ctx)) continue;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rs-menu-item';
        if (item.danger) btn.dataset['danger'] = 'true';
        if (item.isDisabled?.(ctx)) btn.disabled = true;
        btn.innerHTML =
          `<span class="rs-menu-item-left">${safeRenderIcon(item.icon, 16)}<span>${escapeText(item.label)}</span></span>` +
          (item.shortcut ? `<span class="rs-menu-shortcut">${escapeText(item.shortcut)}</span>` : '');
        btn.addEventListener('click', () => {
          this.closeFloatingMenus();
          void Promise.resolve(
            this.plugins.executeContextMenuItem(item.id, this.buildUiSlotContext()),
          ).catch((err) => {
            this.reportUiError('plugin', err, this.controller.messages.pluginActionError);
          });
          this.mirrorEl?.focus({ preventScroll: true });
        });
        menu.appendChild(btn);
      }
    }

    this.attachMenuKeyboardNav(menu);
    this.overlayLayerEl.appendChild(menu);
    menu.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
  }

  private showSheetTabContextMenu(sheetIdx: number, xPx: number, yPx: number): void {
    if (!this.overlayLayerEl) return;
    const savedTrigger = this.lastPopupTrigger;
    this.closeFloatingMenus();
    this.lastPopupTrigger = savedTrigger;
    const msg = this.controller.messages;
    const sheets = this.backend.listSheets();
    const targetSheet = sheets[sheetIdx];
    if (!targetSheet) return;

    const menu = document.createElement('div');
    menu.className = 'rs-context-menu';
    menu.setAttribute('role', 'menu');
    menu.style.left = `${Math.max(8, xPx)}px`;
    menu.style.top = `${Math.max(40, yPx)}px`;

    const renameBtn = document.createElement('button');
    renameBtn.type = 'button';
    renameBtn.className = 'rs-menu-item';
    renameBtn.setAttribute('role', 'menuitem');
    renameBtn.innerHTML = `<span class="rs-menu-item-left">${renderIconSvg('settings', { size: 16 })}<span>${escapeText(msg.renameSheet)}</span></span>`;
    renameBtn.addEventListener('click', () => {
      this.closeFloatingMenus();
      const tabBtns = this.tabsStripEl?.querySelectorAll<HTMLButtonElement>('.rs-sheet-tab');
      const tabBtn = tabBtns?.[sheetIdx];
      if (tabBtn) this.beginInlineTabRename(tabBtn, sheetIdx, targetSheet.id, targetSheet.name);
    });

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'rs-menu-item';
    delBtn.setAttribute('role', 'menuitem');
    delBtn.dataset['danger'] = 'true';
    delBtn.disabled = sheets.length <= 1;
    delBtn.innerHTML = `<span class="rs-menu-item-left">${renderIconSvg('delete', { size: 16 })}<span>${escapeText(msg.deleteSheet)}</span></span>`;
    delBtn.addEventListener('click', () => {
      this.closeFloatingMenus();
      // Permanent sheet deletion asks explicit confirmation (quy-chuan.md §4)
      if (typeof window === 'undefined' || window.confirm(msg.confirmDeleteSheet)) {
        this.backend.deleteSheet(sheetIdx);
        this.syncDomChrome();
        this.renderer?.renderNow();
      }
      this.mirrorEl?.focus({ preventScroll: true });
    });

    menu.append(renameBtn, delBtn);
    this.attachMenuKeyboardNav(menu);
    this.overlayLayerEl.appendChild(menu);
    renameBtn.focus({ preventScroll: true });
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
      this.renderer?.invalidate();
    };

    findInput.addEventListener('input', runFind);
    findInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && this.findMatches.length > 0) {
        e.preventDefault();
        this.findIndex = (this.findIndex + (e.shiftKey ? -1 : 1) + this.findMatches.length) % this.findMatches.length;
        const m = this.findMatches[this.findIndex]!;
        countBadge.textContent = `${this.findIndex + 1} / ${this.findMatches.length}`;
        this.backend.setFindHighlights({ matches: this.findMatches, currentIndex: this.findIndex });
        this.inputController?.selectCell(m.row, m.col);
        this.renderer?.invalidate();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.backend.setFindHighlights({ matches: [], currentIndex: -1 });
        bar.remove();
        this.findBarEl = null;
        this.renderer?.invalidate();
        this.mirrorEl?.focus({ preventScroll: true });
      }
    });

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'rs-btn';
    closeBtn.innerHTML = renderIconSvg('x', { size: 15 });
    closeBtn.addEventListener('click', () => {
      this.backend.setFindHighlights({ matches: [], currentIndex: -1 });
      bar.remove();
      this.findBarEl = null;
      this.renderer?.invalidate();
      this.mirrorEl?.focus({ preventScroll: true });
    });

    bar.append(findInput, countBadge);

    if (replaceMode) {
      const repInput = document.createElement('input');
      repInput.type = 'text';
      repInput.className = 'rs-input';
      repInput.placeholder = msg.replacePlaceholder;

      const repAllBtn = document.createElement('button');
      repAllBtn.type = 'button';
      repAllBtn.className = 'rs-btn rs-btn-secondary';
      repAllBtn.textContent = msg.replaceAll;
      repAllBtn.addEventListener('click', () => {
        this.backend.replaceMatches(
          this.backend.getActiveSheetIndex(),
          findInput.value,
          repInput.value,
          true,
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

    const head = document.createElement('div');
    head.className = 'rs-dialog-head';
    const titleSpan = document.createElement('span');
    titleSpan.textContent = msg.printTitle;
    const xBtn = document.createElement('button');
    xBtn.type = 'button';
    xBtn.className = 'rs-btn';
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
      if (e.key === 'Escape') {
        e.preventDefault();
        this.closeFloatingMenus(true);
      }
    });
    scrim.appendChild(dialog);
    this.overlayLayerEl.appendChild(scrim);
    refreshPreview();
    printBtn.focus();
  }

  private showLanShareDialog(triggerBtn?: HTMLElement): void {
    if (!this.overlayLayerEl) return;
    const savedTrigger = triggerBtn ?? this.lastPopupTrigger;
    this.closeFloatingMenus();
    this.lastPopupTrigger = savedTrigger;
    const msg = this.controller.messages;

    const scrim = document.createElement('div');
    scrim.className = 'rs-modal-scrim';

    const dialog = document.createElement('div');
    dialog.className = 'rs-dialog';
    dialog.style.width = 'min(420px, 100%)';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');

    const head = document.createElement('div');
    head.className = 'rs-dialog-head';
    const t = document.createElement('span');
    t.textContent = msg.lanTitle;
    const closeX = document.createElement('button');
    closeX.type = 'button';
    closeX.className = 'rs-btn';
    closeX.title = msg.close;
    closeX.setAttribute('aria-label', msg.close);
    closeX.innerHTML = renderIconSvg('x', { size: 16 });
    closeX.addEventListener('click', () => this.closeFloatingMenus(true));
    head.append(t, closeX);

    const body = document.createElement('div');
    body.className = 'rs-dialog-body';
    body.style.flexDirection = 'column';

    const makeInput = (label: string, val: string, maxLength?: number): HTMLInputElement => {
      const wrap = document.createElement('label');
      wrap.className = 'rs-field';
      const s = document.createElement('span');
      s.textContent = label;
      const inp = document.createElement('input');
      inp.type = 'text';
      inp.className = 'rs-input';
      inp.value = val;
      if (maxLength) inp.maxLength = maxLength;
      wrap.append(s, inp);
      body.appendChild(wrap);
      return inp;
    };

    const urlInp = makeInput(msg.lanEndpoint, 'ws://127.0.0.1:7878/ws');
    const roomInp = makeInput(msg.lanRoom, 'sheet-lan-01');
    const pinInp = makeInput(msg.lanPin, '123456', 6);
    const nameInp = makeInput(msg.lanDisplayName, 'User 1');

    const errorBox = document.createElement('div');
    errorBox.className = 'rs-dialog-error';
    errorBox.setAttribute('role', 'alert');
    errorBox.hidden = true;
    body.appendChild(errorBox);

    const foot = document.createElement('div');
    foot.className = 'rs-dialog-foot';

    const discBtn = document.createElement('button');
    discBtn.type = 'button';
    discBtn.className = 'rs-btn rs-btn-secondary';
    discBtn.textContent = msg.lanDisconnect;
    discBtn.addEventListener('click', () => {
      this.controller.detachCollabSession();
      this.closeFloatingMenus(true);
    });

    const connBtn = document.createElement('button');
    connBtn.type = 'button';
    connBtn.className = 'rs-btn rs-btn-primary';
    connBtn.textContent = msg.lanConnect;

    const executeLanConnect = async (): Promise<void> => {
      if (connBtn.disabled) return;
      connBtn.disabled = true;
      errorBox.hidden = true;
      errorBox.textContent = '';

      try {
        const endpointUrl = urlInp.value.trim();
        const roomId = roomInp.value.trim();
        if (!endpointUrl || !roomId) {
          throw new Error(msg.lanConnectError);
        }
        const adapters = this.plugins.listSyncAdapters();
        const proto = adapters[0]?.protocolId ?? 'rsws-lan';
        const session = await this.controller.connectViaRegisteredSyncPlugin(
          proto,
          {
            endpointUrl,
            roomId,
            displayName: nameInp.value.trim() || 'User',
            auth: { kind: 'pin', token: pinInp.value.trim() },
          },
          () => this.inputController?.notifyRemoteDeltaApplied(),
        );
        if (!session) {
          throw new Error(msg.lanAdapterMissing);
        }
        this.dismissErrorBanner();
        this.closeFloatingMenus(true);
      } catch (err) {
        // B8: Keep dialog open, preserve user inputs, display exact error + recovery guidance!
        const errText = this.reportUiError('collab', err, msg.lanConnectError, false);
        errorBox.textContent = errText;
        errorBox.hidden = false;
        connBtn.disabled = false;
        connBtn.focus({ preventScroll: true });
      }
    };

    connBtn.addEventListener('click', () => {
      void executeLanConnect();
    });

    dialog.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.closeFloatingMenus(true);
      } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement) {
        e.preventDefault();
        void executeLanConnect();
      }
    });

    foot.append(discBtn, connBtn);
    dialog.append(head, body, foot);
    scrim.appendChild(dialog);
    this.overlayLayerEl.appendChild(scrim);
    pinInp.focus();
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
      [msg.freezeNone, () => this.backend.setFreezePanes(sheetIdx, 0, 0)],
      [msg.freezeTopRow, () => this.backend.setFreezePanes(sheetIdx, 1, 0)],
      [msg.freezeFirstCol, () => this.backend.setFreezePanes(sheetIdx, 0, 1)],
      [msg.freezeAtCell, () => this.backend.setFreezePanes(sheetIdx, ac.row, ac.col)],
    ]);
  }

  private showExportMenu(anchorBtn: HTMLButtonElement): void {
    const msg = this.controller.messages;
    this.showSimpleDropdown(anchorBtn, [
      [
        msg.exportXlsx,
        async () => {
          try {
            const bytes = await this.saveXlsx();
            this.dispatchEvent(
              new CustomEvent('rs-export', { detail: { format: 'xlsx', bytes }, bubbles: true }),
            );
          } catch (err) {
            this.reportUiError('data', err, msg.exportError);
          }
        },
      ],
      [
        msg.exportCsv,
        async () => {
          try {
            const bytes = await this.saveCsv();
            this.dispatchEvent(
              new CustomEvent('rs-export', { detail: { format: 'csv', bytes }, bubbles: true }),
            );
          } catch (err) {
            this.reportUiError('data', err, msg.exportError);
          }
        },
      ],
    ]);
  }

  private showAllSheetsMenu(anchorBtn: HTMLButtonElement): void {
    const items: [string, () => void][] = this.backend.listSheets().map((s) => [
      s.name,
      () => {
        this.backend.setActiveSheetIndex(s.index);
        this.syncDomChrome();
        this.renderer?.renderNow();
      },
    ]);
    this.showSimpleDropdown(anchorBtn, items);
  }

  private showSimpleDropdown(
    anchorBtn: HTMLButtonElement,
    items: readonly (readonly [string, () => void | Promise<void>])[],
  ): void {
    if (!this.overlayLayerEl || !this.rootEl) return;
    this.closeFloatingMenus();
    this.lastPopupTrigger = anchorBtn;

    const rect = anchorBtn.getBoundingClientRect();
    const rootRect = this.rootEl.getBoundingClientRect();
    const menu = document.createElement('div');
    menu.className = 'rs-context-menu';
    menu.setAttribute('role', 'menu');
    menu.style.left = `${Math.max(8, Math.min(this.rootEl.clientWidth - 200, rect.left - rootRect.left))}px`;
    menu.style.top = `${Math.max(36, Math.min(this.rootEl.clientHeight - 160, rect.bottom - rootRect.top + 4))}px`;

    for (const [label, fn] of items) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-menu-item';
      btn.setAttribute('role', 'menuitem');
      btn.textContent = label;
      btn.addEventListener('click', () => {
        this.closeFloatingMenus();
        void Promise.resolve(fn()).catch((err) => {
          this.reportUiError('element', err, this.controller.messages.exportError);
        });
        this.mirrorEl?.focus({ preventScroll: true });
        this.renderer?.invalidate();
      });
      menu.appendChild(btn);
    }

    this.attachMenuKeyboardNav(menu);
    this.overlayLayerEl.appendChild(menu);
    menu.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
  }

  private applyStyleToSelection(patch: CellStylePatch): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    for (const r of this.inputController?.allSelectedRanges ?? []) {
      this.backend.setRangeStyle(sheetIdx, r, patch, Date.now());
    }
    void this.controller.broadcastLocalChanges();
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
    if (!this.backend.unmergeRange(sheetIdx, pr)) {
      this.backend.mergeRange(sheetIdx, pr);
    }
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private toggleAutoFilter(): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    if (this.backend.getAutoFilterRange(sheetIdx)) {
      this.backend.setAutoFilterRange(sheetIdx, null);
    } else {
      const pr = this.inputController?.currentPrimaryRange ?? {
        startRow: 0,
        startCol: 0,
        endRow: 50,
        endCol: 10,
      };
      this.backend.setAutoFilterRange(sheetIdx, pr);
    }
    this.syncToolbarActiveStates();
    this.renderer?.invalidate();
  }

  private sortActiveColumn(dir: 'asc' | 'desc'): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    this.backend.sortColumn(this.backend.getActiveSheetIndex(), ac.col, dir);
    this.renderer?.invalidate();
  }

  private insertQuickSum(): void {
    const ac = this.inputController?.currentActiveCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const startRow = Math.max(0, ac.row - 5);
    const colLetters = parseClipboardData({ plainText: '' }); // noop reference safety
    void colLetters;
    if (ac.row > 0) {
      const topAddr = `${indexToCol(ac.col)}${startRow + 1}`;
      const botAddr = `${indexToCol(ac.col)}${ac.row}`;
      this.backend.setCellInput(sheetIdx, ac.row, ac.col, `=SUM(${topAddr}:${botAddr})`, Date.now());
      this.renderer?.invalidate();
      this.syncDomChrome();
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
        if (cmdId === 'undo') this.backend.undo(Date.now());
        else if (cmdId === 'redo') this.backend.redo(Date.now());
        else if (cmdId === 'print') this.showPrintPreviewDialog();
        this.renderer?.invalidate();
      },
    };
  }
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
