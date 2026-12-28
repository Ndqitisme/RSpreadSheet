/**
 * @rspreadsheet/plugin-sdk — Strict TypeScript Contracts for 5 Extension Points
 * Licensed under MIT OR Apache-2.0.
 */

export type PluginKind =
  | 'custom-function'
  | 'cell-decorator'
  | 'ui-slot'
  | 'locale-theme'
  | 'sync-adapter';

export type PluginLogLevel = 'debug' | 'info' | 'warn' | 'error';

export type ThemeMode = 'light' | 'dark';

/** Built-in BCP-47 locale identifiers supported by RSpreadsheet (`'vi-VN'` default, `'en-US'`, `'zh-CN'`). */
export type BuiltinLocaleId = 'vi-VN' | 'en-US' | 'zh-CN';

export interface PluginManifest {
  /** Unique reverse-domain or kebab-case identifier (e.g. "acme.erp-functions"). */
  readonly id: string;
  /** Human-readable plugin name. */
  readonly name: string;
  /** Strict SemVer 2.0.0 version of this plugin (e.g. "1.2.0"). */
  readonly version: string;
  /** Compatible `@rspreadsheet/plugin-sdk` API SemVer range (e.g. "^1.0.0"). */
  readonly apiVersion: string;
  readonly description?: string;
  readonly author?: string;
  readonly license?: string;
}

export interface PluginHostContext {
  readonly sdkApiVersion: string;
  getLocaleId(): string;
  getThemeMode(): ThemeMode;
  log(level: PluginLogLevel, message: string, details?: unknown): void;
  emitHostEvent?(eventName: string, payload?: unknown): void;
}

export interface PluginLifecycle {
  /**
   * Optional synchronous hook invoked once right after conflict checks pass.
   * Returning a Promise/thenable is rejected by `PluginRegistry.register()` with
   * `ACTIVATION_FAILED` and rolled back atomically.
   */
  activate?(ctx: PluginHostContext): void;
  /** Optional cleanup hook invoked when the plugin is unregistered. */
  deactivate?(): void | Promise<void>;
}

export interface BasePlugin extends PluginManifest, PluginLifecycle {
  readonly kind: PluginKind;
}

/* ============================================================================
 * 1. CustomFunctionPlugin — Sync & Async Spreadsheet Functions + Autocomplete
 * ============================================================================ */

export type CellErrorCode =
  | '#NULL!'
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#NUM!'
  | '#N/A'
  | '#SPILL!'
  | '#CALC!';

export interface CellErrorValue {
  readonly error: CellErrorCode;
  readonly message?: string;
}

export type CellScalarValue = null | boolean | number | string | CellErrorValue;

export type CellMatrixValue = readonly (readonly CellScalarValue[])[];

export type CustomFunctionValue = CellScalarValue | CellMatrixValue;

export interface CustomFunctionParam {
  readonly name: string;
  readonly description: string;
  readonly optional?: boolean;
  readonly variadic?: boolean;
  readonly type?: 'number' | 'string' | 'boolean' | 'range' | 'any';
}

export interface CustomFunctionLocaleDoc {
  readonly summary: string;
  readonly description?: string;
  readonly paramDescriptions?: readonly string[];
}

export interface CustomFunctionEvalContext {
  readonly sheetId: number;
  readonly row: number;
  readonly col: number;
  readonly localeId: string;
  readonly signal?: AbortSignal;
}

export interface CustomFunctionSpec {
  /** Case-insensitive spreadsheet function name (e.g. "ERP_PRICE", "FX_RATE"). */
  readonly name: string;
  readonly category?: string;
  /** Concise single-line summary shown in the Formula Bar autocomplete list. */
  readonly summary: string;
  readonly description?: string;
  /** Signature preview (e.g. "ERP_PRICE(sku, [currency])"). */
  readonly syntax: string;
  readonly examples?: readonly string[];
  readonly parameters: readonly CustomFunctionParam[];
  readonly returnType?: 'number' | 'string' | 'boolean' | 'matrix' | 'any';
  /** True when output can change without input edits (e.g. live clock/rates). */
  readonly volatile?: boolean;
  /** True when `evaluate` returns a Promise (host shows non-blocking loading state). */
  readonly isAsync?: boolean;
  /** Optional localized autocomplete documentation keyed by BCP-47 locale ID (e.g. "vi-VN", "en-US", "zh-CN"). */
  readonly i18n?: Readonly<Record<string, CustomFunctionLocaleDoc>>;
  evaluate(
    args: readonly CustomFunctionValue[],
    ctx: CustomFunctionEvalContext,
  ): CustomFunctionValue | Promise<CustomFunctionValue>;
}

export interface FunctionAutocompleteEntry {
  readonly pluginId: string;
  readonly name: string;
  readonly category: string;
  readonly summary: string;
  readonly description?: string;
  readonly syntax: string;
  readonly examples: readonly string[];
  readonly parameters: readonly CustomFunctionParam[];
  readonly isAsync: boolean;
  readonly volatile: boolean;
}

export interface CustomFunctionPlugin extends BasePlugin {
  readonly kind: 'custom-function';
  readonly functions: readonly CustomFunctionSpec[];
}

/* ============================================================================
 * 2. CellDecoratorPlugin — View-only cell look & decoration (ICellLookProvider)
 * ============================================================================ */

export interface CellFontStyleFlags {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
}

/**
 * Render-only look override for a cell (never mutates stored cell styles, values,
 * exported .xlsx files, or Undo history — mirrors ReoGrid `ICellLookProvider`).
 */
export interface CellLook {
  /** Replaces cell background when defined (CSS hex/rgba or packed 0xAARRGGBB). */
  readonly backColor?: string | number;
  /** Replaces cell foreground text color when defined. */
  readonly textColor?: string | number;
  /** Additional font styles merged onto the cell's base style. */
  readonly addFontStyles?: CellFontStyleFlags;
  /** When true, `paintDecoration` is called over background and under selection & text. */
  readonly hasDecoration?: boolean;
  /** Pixels at 100% zoom reserved at the cell's left for an icon/badge. */
  readonly textIndentLeft?: number;
  /** When true, suppresses rendering cell text (e.g. icon-only or bar-only conditional format). */
  readonly hideText?: boolean;
  /** Optional opaque payload carried from `getLook` to `paintDecoration`. */
  readonly decorationTag?: unknown;
}

export interface CellRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly dpr: number;
}

export interface CellLookContext {
  readonly sheetId: number;
  readonly row: number;
  readonly col: number;
  readonly value: CellScalarValue;
  readonly formattedText: string;
  readonly themeMode: ThemeMode;
  readonly isSelected: boolean;
  readonly isActive: boolean;
}

/** Structural subset of CanvasRenderingContext2D for portable canvas decoration. */
export interface DecoratorCanvasContext {
  fillStyle: string | CanvasGradient | CanvasPattern;
  strokeStyle: string | CanvasGradient | CanvasPattern;
  lineWidth: number;
  globalAlpha: number;
  save(): void;
  restore(): void;
  beginPath(): void;
  closePath(): void;
  moveTo(x: number, y: number): void;
  lineTo(x: number, y: number): void;
  rect(x: number, y: number, w: number, h: number): void;
  arc(
    x: number,
    y: number,
    radius: number,
    startAngle: number,
    endAngle: number,
    counterclockwise?: boolean,
  ): void;
  fill(): void;
  stroke(): void;
  fillRect(x: number, y: number, w: number, h: number): void;
  strokeRect(x: number, y: number, w: number, h: number): void;
  clip(): void;
}

export interface CellDecoratorPlugin extends BasePlugin {
  readonly kind: 'cell-decorator';
  /** Execution order (lower runs first; higher overrides earlier looks). Default: 0. */
  readonly priority?: number;
  /** Called per visible cell; must be fast, pure, and non-mutating. */
  getLook(ctx: CellLookContext): CellLook | null | undefined;
  /**
   * Paints data bars, icon sets, or indicators inside `cellRect`, clipped to visible cell bounds,
   * over the cell background and under selection tint and text. Called only when `look.hasDecoration`.
   */
  paintDecoration?(
    canvas: DecoratorCanvasContext,
    cellRect: CellRect,
    ctx: CellLookContext,
    look: CellLook,
  ): void;
}

/* ============================================================================
 * 3. UiSlotPlugin — Toolbar, Context Menu, Side Panels & Status Bar Widgets
 * ============================================================================ */

export interface CellCoord {
  readonly row: number;
  readonly col: number;
}

export interface CellRange {
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

export interface UiSlotActionContext {
  readonly sheetId: number;
  readonly activeCell: CellCoord;
  readonly selection: CellRange;
  readonly themeMode: ThemeMode;
  readonly localeId: string;
  executeCommand(commandId: string, payload?: unknown): void | Promise<void>;
}

export interface ToolbarSlotItem {
  readonly id: string;
  readonly label: string;
  readonly icon?: string;
  readonly group: string;
  readonly order?: number;
  readonly tooltip?: string;
  readonly shortcut?: string;
  isActive?(ctx: UiSlotActionContext): boolean;
  isDisabled?(ctx: UiSlotActionContext): boolean;
  onExecute(ctx: UiSlotActionContext): void | Promise<void>;
}

export type ContextMenuTarget = 'cell' | 'row-header' | 'col-header' | 'sheet-tab';

export interface ContextMenuSlotItem {
  readonly id: string;
  readonly label: string;
  readonly icon?: string;
  readonly target: ContextMenuTarget;
  readonly group?: string;
  readonly order?: number;
  readonly shortcut?: string;
  readonly danger?: boolean;
  isVisible?(ctx: UiSlotActionContext): boolean;
  isDisabled?(ctx: UiSlotActionContext): boolean;
  onExecute(ctx: UiSlotActionContext): void | Promise<void>;
}

export interface SidePanelSlot {
  readonly id: string;
  readonly title: string;
  readonly icon?: string;
  readonly position: 'left' | 'right';
  readonly defaultWidthPx?: number;
  /** Mounts panel content into `container` and returns a teardown callback. */
  mount(container: unknown, ctx: UiSlotActionContext): () => void;
}

export interface StatusBarWidgetState {
  readonly text: string;
  readonly tooltip?: string;
  readonly icon?: string;
  readonly tone?: 'neutral' | 'success' | 'warning' | 'error';
  readonly tabularNums?: boolean;
}

export interface StatusBarSlotWidget {
  readonly id: string;
  readonly align: 'left' | 'right';
  readonly order?: number;
  render(ctx: UiSlotActionContext): StatusBarWidgetState | null;
  onClick?(ctx: UiSlotActionContext): void | Promise<void>;
}

export interface UiSlotPlugin extends BasePlugin {
  readonly kind: 'ui-slot';
  readonly toolbarItems?: readonly ToolbarSlotItem[];
  readonly contextMenuItems?: readonly ContextMenuSlotItem[];
  readonly sidePanels?: readonly SidePanelSlot[];
  readonly statusBarWidgets?: readonly StatusBarSlotWidget[];
}

/* ============================================================================
 * 4. LocaleThemePlugin — Custom Locale / Number Formats + Theme Overrides
 * ============================================================================ */

export interface CustomNumberFormatRule {
  readonly id: string;
  readonly label: string;
  /** Excel SSF format string (e.g. `#,##0 ₫`, `dd/mm/yyyy`). */
  readonly formatCode: string;
  readonly category: 'number' | 'currency' | 'percent' | 'date' | 'time' | 'custom';
}

export interface LocaleSpec {
  /** BCP-47 locale tag (e.g. "vi-VN", "en-US", "zh-CN", "ja-JP"). */
  readonly id: string;
  readonly displayName: string;
  readonly decimalSeparator: '.' | ',';
  readonly groupSeparator: ',' | '.' | ' ' | '\u00A0' | '';
  readonly listSeparator: ',' | ';';
  readonly currencySymbol: string;
  readonly currencyPosition: 'prefix' | 'suffix';
  readonly dateOrder: 'dmy' | 'mdy' | 'ymd';
  readonly dateSeparator: '/' | '-' | '.';
  readonly customFormats?: readonly CustomNumberFormatRule[];
  readonly messages?: Readonly<Record<string, string>>;
}

export interface ThemeOverrideSpec {
  readonly id: string;
  readonly displayName: string;
  readonly baseMode: ThemeMode;
  /** Partial override compatible with `@rspreadsheet/theme` `CanvasThemeTokens`. */
  readonly canvasTokens?: Readonly<Record<string, string>>;
  /** Optional `--rs-*` CSS custom property overrides. */
  readonly cssVariables?: Readonly<Record<string, string>>;
}

export interface LocaleThemePlugin extends BasePlugin {
  readonly kind: 'locale-theme';
  readonly locales?: readonly LocaleSpec[];
  readonly themes?: readonly ThemeOverrideSpec[];
}

/* ============================================================================
 * 5. SyncAdapterPlugin — Transport Interface (WebSocket LAN, SignalR, Custom)
 * ============================================================================ */

export type SyncConnectionState =
  | 'disconnected'
  | 'connecting'
  | 'connected'
  | 'reconnecting'
  | 'error';

export interface SyncAuthConfig {
  readonly kind: 'none' | 'pin' | 'bearer' | 'custom';
  readonly token?: string;
  readonly headers?: Readonly<Record<string, string>>;
}

export interface SyncPeerPresence {
  readonly peerId: number;
  readonly displayName: string;
  /** Color slot 0..11 aligned with `@rspreadsheet/theme` `PEER_PRESENCE_PALETTE`. */
  readonly colorSlot: number;
  readonly activeSheetId: number;
  readonly cursor?: CellCoord;
  readonly selection?: CellRange;
}

export interface SyncDeltaEnvelope {
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly originPeerId?: number;
  readonly receivedAtMs: number;
}

export interface SyncAckPayload {
  readonly stateVector: Uint8Array;
  readonly serverTimestampMs: number;
}

export interface SyncErrorPayload {
  readonly code: number | string;
  readonly message: string;
  readonly retryable: boolean;
  readonly clientProtocolVersion?: number;
  readonly serverProtocolVersion?: number;
  readonly upgradeTarget?: 'client' | 'server' | 'unknown';
  readonly rejectedSeq?: number;
  readonly rejectedCount?: number;
  readonly localChangeUnsynced?: boolean;
}

export interface SyncAdapterCallbacks {
  onStateChange?(state: SyncConnectionState): void;
  onWelcome?(info: {
    readonly assignedPeerId: number;
    readonly colorSlot: number;
    readonly missingDelta?: Uint8Array;
    readonly activePeers: readonly SyncPeerPresence[];
    readonly roomTimezoneOffsetMinutes?: number;
  }): void;
  onDelta?(envelope: SyncDeltaEnvelope): void;
  onPresence?(peers: readonly SyncPeerPresence[]): void;
  onAck?(ack: SyncAckPayload): void;
  onError?(err: SyncErrorPayload): void;
}

export interface SyncSessionConfig {
  readonly endpointUrl: string;
  readonly roomId: string;
  readonly displayName: string;
  readonly auth?: SyncAuthConfig;
  readonly reconnect?: {
    readonly enabled: boolean;
    readonly initialDelayMs?: number;
    readonly maxDelayMs?: number;
    readonly maxAttempts?: number;
  };
}

export interface SyncAdapterSession {
  readonly state: SyncConnectionState;
  connect(initialStateVector: Uint8Array): Promise<void>;
  disconnect(): Promise<void>;
  sendDelta(delta: Uint8Array): Promise<void>;
  sendPresence(presence: SyncPeerPresence): void;
  subscribe(callbacks: SyncAdapterCallbacks): () => void;
  /** Tells the session what the workbook holds, so that a reconnect only asks for what is missing. */
  updateLocalStateVector?(stateVector: Uint8Array): void;
  /** Returns the number of local edits quarantined after server rejection. */
  getRejectedCount?(): Promise<number>;
  /** Re-queues quarantined rejected edits for retry and returns how many were queued. */
  requeueRejectedDeltas?(seqs?: readonly number[]): Promise<number>;
  /** Explicitly discards quarantined rejected edits and returns how many were removed. */
  discardRejectedDeltas?(seqs?: readonly number[]): Promise<number>;
  dispose?(): void | Promise<void>;
}

export interface SyncAdapterPlugin extends BasePlugin {
  readonly kind: 'sync-adapter';
  /** Unique protocol key (e.g. "rsws-lan", "signalr", "webrtc"). */
  readonly protocolId: string;
  readonly displayName: string;
  createSession(config: SyncSessionConfig): SyncAdapterSession;
}

/* ============================================================================
 * Union & Registry Diagnostics Types
 * ============================================================================ */

export type RSpreadsheetPlugin =
  | CustomFunctionPlugin
  | CellDecoratorPlugin
  | UiSlotPlugin
  | LocaleThemePlugin
  | SyncAdapterPlugin;

export type PluginErrorCode =
  | 'INVALID_MANIFEST'
  | 'INCOMPATIBLE_API'
  | 'CONFLICT'
  | 'ACTIVATION_FAILED'
  | 'DEACTIVATION_FAILED'
  | 'HOOK_ERROR';

export interface PluginErrorEvent {
  readonly pluginId: string;
  readonly code: PluginErrorCode;
  readonly hook: string;
  readonly error: unknown;
  readonly message: string;
  readonly timestampMs: number;
}

export interface PluginSummary {
  readonly id: string;
  readonly name: string;
  readonly version: string;
  readonly apiVersion: string;
  readonly kind: PluginKind;
}

export interface PluginRegistrationResult {
  readonly ok: boolean;
  readonly pluginId: string;
  readonly error?: PluginErrorEvent;
}

export type CustomFunctionResult =
  | { readonly ok: true; readonly value: CustomFunctionValue }
  | { readonly ok: false; readonly error: CellErrorCode; readonly message: string };

export interface PluginRegistryEventMap {
  readonly registered: PluginSummary;
  readonly unregistered: PluginSummary;
  readonly error: PluginErrorEvent;
}
