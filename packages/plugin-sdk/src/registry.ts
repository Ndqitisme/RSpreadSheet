/**
 * @rspreadsheet/plugin-sdk — Error-Isolated Runtime PluginRegistry
 * Licensed under MIT OR Apache-2.0.
 */

import { PLUGIN_SDK_API_VERSION, parseSemVer, satisfiesSemVerRange } from './semver.js';
import type {
  CellDecoratorPlugin,
  CellLook,
  CellLookContext,
  CellRect,
  ContextMenuSlotItem,
  ContextMenuTarget,
  CustomFunctionEvalContext,
  CustomFunctionResult,
  CustomFunctionSpec,
  CustomFunctionValue,
  DecoratorCanvasContext,
  FunctionAutocompleteEntry,
  LocaleSpec,
  PluginErrorCode,
  PluginErrorEvent,
  PluginHostContext,
  PluginLogLevel,
  PluginRegistrationResult,
  PluginRegistryEventMap,
  PluginSummary,
  RSpreadsheetPlugin,
  SidePanelSlot,
  StatusBarSlotWidget,
  StatusBarWidgetState,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncSessionConfig,
  ThemeMode,
  ThemeOverrideSpec,
  ToolbarSlotItem,
  UiSlotActionContext,
} from './types.js';

const PLUGIN_ID_RE = /^[a-z0-9][a-z0-9._-]{0,63}$/i;
const FUNCTION_NAME_RE = /^[A-Z_][A-Z0-9_.]*$/;
const MAX_STORED_ERRORS = 200;

export class PluginRegistryError extends Error {
  readonly code: PluginErrorCode;
  readonly pluginId: string;

  constructor(code: PluginErrorCode, pluginId: string, message: string) {
    super(message);
    this.name = 'PluginRegistryError';
    this.code = code;
    this.pluginId = pluginId;
  }
}

export interface PluginRegistryOptions {
  /** Override host SDK API version (defaults to `PLUGIN_SDK_API_VERSION`). */
  readonly hostApiVersion?: string;
  readonly getLocaleId?: () => string;
  readonly getThemeMode?: () => ThemeMode;
  readonly onLog?: (pluginId: string, level: PluginLogLevel, message: string, details?: unknown) => void;
  readonly onError?: (event: PluginErrorEvent) => void;
  readonly emitHostEvent?: (pluginId: string, eventName: string, payload?: unknown) => void;
}

interface RegisteredContributionKeys {
  readonly functionNames: string[];
  readonly toolbarIds: string[];
  readonly contextMenuIds: string[];
  readonly sidePanelIds: string[];
  readonly statusBarIds: string[];
  readonly localeIds: string[];
  readonly themeIds: string[];
  readonly syncProtocolId?: string;
}

interface RegisteredEntry {
  readonly plugin: RSpreadsheetPlugin;
  readonly keys: RegisteredContributionKeys;
}

interface StoredFunction {
  readonly pluginId: string;
  readonly spec: CustomFunctionSpec;
}

interface StoredItem<T> {
  readonly pluginId: string;
  readonly id: string;
  readonly item: T;
}

export interface RenderedStatusBarWidget {
  readonly pluginId: string;
  readonly widgetId: string;
  readonly align: 'left' | 'right';
  readonly order: number;
  readonly state: StatusBarWidgetState;
}

/**
 * Runtime registry for all 5 RSpreadsheet plugin extension points.
 * Enforces SemVer compatibility, atomic conflict detection, clean teardown,
 * and strict error isolation so a faulty plugin never crashes the grid.
 */
export class PluginRegistry {
  readonly hostApiVersion: string;

  private readonly options: PluginRegistryOptions;
  private readonly entries = new Map<string, RegisteredEntry>();
  private readonly functions = new Map<string, StoredFunction>();
  private readonly decorators: CellDecoratorPlugin[] = [];
  private readonly toolbarItems = new Map<string, StoredItem<ToolbarSlotItem>>();
  private readonly contextMenuItems = new Map<string, StoredItem<ContextMenuSlotItem>>();
  private readonly sidePanels = new Map<string, StoredItem<SidePanelSlot>>();
  private readonly statusBarWidgets = new Map<string, StoredItem<StatusBarSlotWidget>>();
  private readonly locales = new Map<string, StoredItem<LocaleSpec>>();
  private readonly themes = new Map<string, StoredItem<ThemeOverrideSpec>>();
  private readonly syncAdapters = new Map<string, SyncAdapterPlugin>();
  private readonly errors: PluginErrorEvent[] = [];
  private readonly listeners: {
    [K in keyof PluginRegistryEventMap]: Set<(payload: PluginRegistryEventMap[K]) => void>;
  } = {
    registered: new Set(),
    unregistered: new Set(),
    error: new Set(),
  };

  constructor(options: PluginRegistryOptions = {}) {
    this.hostApiVersion = options.hostApiVersion ?? PLUGIN_SDK_API_VERSION;
    this.options = options;
  }

  /* --------------------------------------------------------------------------
   * Lifecycle: register / unregister / clear / inspect
   * -------------------------------------------------------------------------- */

  /**
   * Validates manifest + SemVer compatibility, checks all contribution conflicts
   * atomically, registers the plugin, and runs `activate()` in an error boundary.
   *
   * Throws `PluginRegistryError` for deterministic registration faults
   * (`INVALID_MANIFEST`, `INCOMPATIBLE_API`, `CONFLICT`).
   * If `activate()` throws at runtime, registration is atomically rolled back,
   * the error is reported to `onError` / `'error'` listeners, and `{ ok: false }`
   * is returned without crashing the host spreadsheet.
   */
  register(plugin: RSpreadsheetPlugin): PluginRegistrationResult {
    this.validateManifest(plugin);
    const keys = this.checkConflicts(plugin);
    this.commitEntry(plugin, keys);

    if (typeof plugin.activate === 'function') {
      const ctx = this.createHostContext(plugin.id);
      try {
        const activateResult: unknown = plugin.activate(ctx);
        if (isPromiseLike(activateResult)) {
          swallowRejection(activateResult);
          this.rollbackEntry(plugin.id);
          const errorEvent = this.recordError(
            plugin.id,
            'ACTIVATION_FAILED',
            'activate',
            new TypeError(
              `Plugin "${plugin.id}" activate() returned a Promise; synchronous register() requires a synchronous activate() hook.`,
            ),
          );
          return { ok: false, pluginId: plugin.id, error: errorEvent };
        }
      } catch (err) {
        this.rollbackEntry(plugin.id);
        const errorEvent = this.recordError(plugin.id, 'ACTIVATION_FAILED', 'activate', err);
        return { ok: false, pluginId: plugin.id, error: errorEvent };
      }
    }

    this.emit('registered', toSummary(plugin));
    return { ok: true, pluginId: plugin.id };
  }

  /**
   * Removes the plugin and all its contributions from every index, then invokes
   * `deactivate()` inside an error boundary. Returns `true` if the plugin existed.
   */
  unregister(pluginId: string): boolean {
    const entry = this.entries.get(pluginId);
    if (!entry) {
      return false;
    }
    this.rollbackEntry(pluginId);

    if (typeof entry.plugin.deactivate === 'function') {
      try {
        const deactivateResult: unknown = entry.plugin.deactivate();
        if (isPromiseLike(deactivateResult)) {
          deactivateResult.then(undefined, (err) => {
            this.recordError(pluginId, 'DEACTIVATION_FAILED', 'deactivate', err);
          });
        }
      } catch (err) {
        this.recordError(pluginId, 'DEACTIVATION_FAILED', 'deactivate', err);
      }
    }

    this.emit('unregistered', toSummary(entry.plugin));
    return true;
  }

  /** Unregisters all currently registered plugins in reverse registration order. */
  clear(): void {
    const ids = Array.from(this.entries.keys()).reverse();
    for (const id of ids) {
      this.unregister(id);
    }
  }

  has(pluginId: string): boolean {
    return this.entries.has(pluginId);
  }

  get(pluginId: string): RSpreadsheetPlugin | undefined {
    return this.entries.get(pluginId)?.plugin;
  }

  list(): readonly PluginSummary[] {
    return Array.from(this.entries.values(), (e) => toSummary(e.plugin));
  }

  getErrors(): readonly PluginErrorEvent[] {
    return this.errors.slice();
  }

  clearErrors(): void {
    this.errors.length = 0;
  }

  on<K extends keyof PluginRegistryEventMap>(
    event: K,
    listener: (payload: PluginRegistryEventMap[K]) => void,
  ): () => void {
    if (!Object.hasOwn(this.listeners, event)) {
      throw new RangeError(`Unknown PluginRegistry event: "${String(event)}"`);
    }
    this.listeners[event].add(listener);
    return () => {
      this.listeners[event].delete(listener);
    };
  }

  /* --------------------------------------------------------------------------
   * Extension Point 1: Custom Functions
   * -------------------------------------------------------------------------- */

  getFunction(name: string): CustomFunctionSpec | undefined {
    return this.functions.get(normalizeFnName(name))?.spec;
  }

  listFunctionAutocomplete(prefix = '', localeId?: string): readonly FunctionAutocompleteEntry[] {
    const needle = normalizeFnName(prefix);
    const activeLocale = localeId ?? this.options.getLocaleId?.() ?? 'en-US';
    const result: FunctionAutocompleteEntry[] = [];

    for (const [normName, stored] of this.functions) {
      if (needle.length > 0 && !normName.startsWith(needle)) {
        continue;
      }
      const { spec, pluginId } = stored;
      const localized = lookupLocalizedFunctionDoc(spec.i18n, activeLocale);
      const parameters = localized?.paramDescriptions
        ? spec.parameters.map((param, idx) => ({
            ...param,
            description: localized.paramDescriptions?.[idx] ?? param.description,
          }))
        : spec.parameters;

      const entry: FunctionAutocompleteEntry = {
        pluginId,
        name: normName,
        category: spec.category ?? 'Custom',
        summary: localized?.summary ?? spec.summary,
        syntax: spec.syntax,
        examples: spec.examples ?? [],
        parameters,
        isAsync: Boolean(spec.isAsync),
        volatile: Boolean(spec.volatile),
        ...(localized?.description !== undefined
          ? { description: localized.description }
          : spec.description !== undefined
            ? { description: spec.description }
            : {}),
      };
      result.push(entry);
    }

    result.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
    return result;
  }

  /** Evaluates a synchronous custom function with full error isolation. */
  evaluateFunctionSync(
    name: string,
    args: readonly CustomFunctionValue[],
    ctx: CustomFunctionEvalContext,
  ): CustomFunctionResult {
    const normName = normalizeFnName(name);
    const stored = this.functions.get(normName);
    if (!stored) {
      return { ok: false, error: '#NAME?', message: `Unknown custom function "${name}".` };
    }
    if (stored.spec.isAsync) {
      return {
        ok: false,
        error: '#VALUE!',
        message: `Function "${normName}" is asynchronous; call evaluateFunction() instead.`,
      };
    }
    try {
      const value = stored.spec.evaluate(args, ctx);
      if (isPromiseLike(value)) {
        swallowRejection(value);
        return {
          ok: false,
          error: '#VALUE!',
          message: `Function "${normName}" returned a Promise during synchronous evaluation.`,
        };
      }
      return { ok: true, value };
    } catch (err) {
      const ev = this.recordError(stored.pluginId, 'HOOK_ERROR', `function:${normName}`, err);
      return { ok: false, error: '#VALUE!', message: ev.message };
    }
  }

  /** Evaluates either a sync or async custom function with full error isolation. */
  async evaluateFunction(
    name: string,
    args: readonly CustomFunctionValue[],
    ctx: CustomFunctionEvalContext,
  ): Promise<CustomFunctionResult> {
    const normName = normalizeFnName(name);
    const stored = this.functions.get(normName);
    if (!stored) {
      return { ok: false, error: '#NAME?', message: `Unknown custom function "${name}".` };
    }
    try {
      const value = await stored.spec.evaluate(args, ctx);
      return { ok: true, value };
    } catch (err) {
      const ev = this.recordError(stored.pluginId, 'HOOK_ERROR', `function:${normName}`, err);
      return { ok: false, error: '#VALUE!', message: ev.message };
    }
  }

  /* --------------------------------------------------------------------------
   * Extension Point 2: Cell Decorators (ICellLookProvider)
   * -------------------------------------------------------------------------- */

  /**
   * Queries all registered `CellDecoratorPlugin`s in priority order and merges
   * non-null `CellLook` results. Faulty decorators are isolated so remaining
   * decorators and the grid canvas keep rendering cleanly.
   */
  resolveCellLook(ctx: CellLookContext): CellLook | null {
    let merged: {
      backColor?: string | number;
      textColor?: string | number;
      addFontStyles?: {
        bold?: boolean;
        italic?: boolean;
        underline?: boolean;
        strikethrough?: boolean;
      };
      hasDecoration?: boolean;
      textIndentLeft?: number;
      hideText?: boolean;
      decorationTag?: unknown;
    } | null = null;

    for (const plugin of [...this.decorators]) {
      let look: CellLook | null | undefined;
      try {
        const rawLook: unknown = plugin.getLook(ctx);
        if (isPromiseLike(rawLook)) {
          swallowRejection(rawLook);
          this.recordError(
            plugin.id,
            'HOOK_ERROR',
            'cell-decorator:getLook',
            new TypeError(`CellDecoratorPlugin "${plugin.id}" getLook() must be synchronous.`),
          );
          continue;
        }
        look = rawLook as CellLook | null | undefined;
      } catch (err) {
        this.recordError(plugin.id, 'HOOK_ERROR', 'cell-decorator:getLook', err);
        continue;
      }
      if (!look) {
        continue;
      }
      if (merged === null) {
        merged = {};
      }
      if (look.backColor !== undefined) merged.backColor = look.backColor;
      if (look.textColor !== undefined) merged.textColor = look.textColor;
      if (look.addFontStyles) {
        merged.addFontStyles = {
          ...(merged.addFontStyles ?? {}),
          ...(look.addFontStyles.bold ? { bold: true } : {}),
          ...(look.addFontStyles.italic ? { italic: true } : {}),
          ...(look.addFontStyles.underline ? { underline: true } : {}),
          ...(look.addFontStyles.strikethrough ? { strikethrough: true } : {}),
        };
      }
      if (look.hasDecoration) merged.hasDecoration = true;
      if (typeof look.textIndentLeft === 'number' && Number.isFinite(look.textIndentLeft)) {
        merged.textIndentLeft = Math.max(merged.textIndentLeft ?? 0, Math.max(0, look.textIndentLeft));
      }
      if (look.hideText) merged.hideText = true;
      if (look.decorationTag !== undefined) merged.decorationTag = look.decorationTag;
    }

    return merged;
  }

  /**
   * Invokes `paintDecoration` for every decorator whose `getLook(ctx)` requested
   * `hasDecoration === true`. Each paint call is clipped and wrapped in
   * `canvas.save()` / `canvas.restore()` + `try/catch` for strict isolation.
   */
  paintCellDecorations(
    canvas: DecoratorCanvasContext,
    cellRect: CellRect,
    ctx: CellLookContext,
  ): void {
    for (const plugin of [...this.decorators]) {
      if (typeof plugin.paintDecoration !== 'function') {
        continue;
      }
      let look: CellLook | null | undefined;
      try {
        const rawLook: unknown = plugin.getLook(ctx);
        if (isPromiseLike(rawLook)) {
          swallowRejection(rawLook);
          this.recordError(
            plugin.id,
            'HOOK_ERROR',
            'cell-decorator:getLook',
            new TypeError(`CellDecoratorPlugin "${plugin.id}" getLook() must be synchronous.`),
          );
          continue;
        }
        look = rawLook as CellLook | null | undefined;
      } catch (err) {
        this.recordError(plugin.id, 'HOOK_ERROR', 'cell-decorator:getLook', err);
        continue;
      }
      if (!look || !look.hasDecoration) {
        continue;
      }

      canvas.save();
      try {
        canvas.beginPath();
        canvas.rect(cellRect.x, cellRect.y, cellRect.width, cellRect.height);
        canvas.clip();
        const paintResult: unknown = plugin.paintDecoration(canvas, cellRect, ctx, look);
        if (isPromiseLike(paintResult)) {
          swallowRejection(paintResult);
          this.recordError(
            plugin.id,
            'HOOK_ERROR',
            'cell-decorator:paintDecoration',
            new TypeError(
              `CellDecoratorPlugin "${plugin.id}" paintDecoration() must be synchronous.`,
            ),
          );
        }
      } catch (err) {
        this.recordError(plugin.id, 'HOOK_ERROR', 'cell-decorator:paintDecoration', err);
      } finally {
        canvas.restore();
      }
    }
  }

  /* --------------------------------------------------------------------------
   * Extension Point 3: UI Slots
   * -------------------------------------------------------------------------- */

  getToolbarItems(): readonly ToolbarSlotItem[] {
    return Array.from(this.toolbarItems.values(), (s) => s.item).sort(compareByOrder);
  }

  getContextMenuItems(target?: ContextMenuTarget): readonly ContextMenuSlotItem[] {
    const items: ContextMenuSlotItem[] = [];
    for (const stored of this.contextMenuItems.values()) {
      if (target === undefined || stored.item.target === target) {
        items.push(stored.item);
      }
    }
    return items.sort(compareByOrder);
  }

  getSidePanels(): readonly SidePanelSlot[] {
    return Array.from(this.sidePanels.values(), (s) => s.item);
  }

  getStatusBarWidgets(): readonly StatusBarSlotWidget[] {
    return Array.from(this.statusBarWidgets.values(), (s) => s.item).sort(compareByOrder);
  }

  renderStatusBarWidgets(ctx: UiSlotActionContext): readonly RenderedStatusBarWidget[] {
    const rendered: RenderedStatusBarWidget[] = [];
    for (const stored of [...this.statusBarWidgets.values()]) {
      try {
        const rawState: unknown = stored.item.render(ctx);
        if (isPromiseLike(rawState)) {
          swallowRejection(rawState);
          this.recordError(
            stored.pluginId,
            'HOOK_ERROR',
            `ui-slot:statusBar:${stored.id}`,
            new TypeError(`StatusBarSlotWidget "${stored.id}" render() must be synchronous.`),
          );
          continue;
        }
        const state = rawState as StatusBarWidgetState | null;
        if (state) {
          rendered.push({
            pluginId: stored.pluginId,
            widgetId: stored.id,
            align: stored.item.align,
            order: stored.item.order ?? 0,
            state,
          });
        }
      } catch (err) {
        this.recordError(
          stored.pluginId,
          'HOOK_ERROR',
          `ui-slot:statusBar:${stored.id}`,
          err,
        );
      }
    }
    rendered.sort((a, b) => a.order - b.order);
    return rendered;
  }

  async executeToolbarItem(itemId: string, ctx: UiSlotActionContext): Promise<boolean> {
    const key = itemId.trim();
    const stored = this.toolbarItems.get(key);
    if (!stored) {
      return false;
    }
    try {
      await stored.item.onExecute(ctx);
      return true;
    } catch (err) {
      this.recordError(stored.pluginId, 'HOOK_ERROR', `ui-slot:toolbar:${key}`, err);
      return false;
    }
  }

  async executeContextMenuItem(itemId: string, ctx: UiSlotActionContext): Promise<boolean> {
    const key = itemId.trim();
    const stored = this.contextMenuItems.get(key);
    if (!stored) {
      return false;
    }
    try {
      await stored.item.onExecute(ctx);
      return true;
    } catch (err) {
      this.recordError(stored.pluginId, 'HOOK_ERROR', `ui-slot:contextMenu:${key}`, err);
      return false;
    }
  }

  /* --------------------------------------------------------------------------
   * Extension Point 4: Locale & Theme Overrides
   * -------------------------------------------------------------------------- */

  getLocale(localeId: string): LocaleSpec | undefined {
    const trimmed = localeId.trim();
    const direct = this.locales.get(trimmed);
    if (direct) return direct.item;
    const lower = trimmed.toLowerCase();
    for (const [key, stored] of this.locales) {
      if (key.toLowerCase() === lower) return stored.item;
    }
    return undefined;
  }

  listLocales(): readonly LocaleSpec[] {
    return Array.from(this.locales.values(), (s) => s.item);
  }

  getThemeOverride(themeId: string): ThemeOverrideSpec | undefined {
    return this.themes.get(themeId.trim())?.item;
  }

  listThemeOverrides(): readonly ThemeOverrideSpec[] {
    return Array.from(this.themes.values(), (s) => s.item);
  }

  /* --------------------------------------------------------------------------
   * Extension Point 5: Sync Adapters
   * -------------------------------------------------------------------------- */

  getSyncAdapter(protocolId: string): SyncAdapterPlugin | undefined {
    return this.syncAdapters.get(protocolId.trim());
  }

  listSyncAdapters(): readonly SyncAdapterPlugin[] {
    return Array.from(this.syncAdapters.values());
  }

  createSyncSession(protocolId: string, config: SyncSessionConfig): SyncAdapterSession | null {
    const key = protocolId.trim();
    const plugin = this.syncAdapters.get(key);
    if (!plugin) {
      return null;
    }
    try {
      return plugin.createSession(config);
    } catch (err) {
      this.recordError(plugin.id, 'HOOK_ERROR', `sync-adapter:${key}:createSession`, err);
      return null;
    }
  }

  /* --------------------------------------------------------------------------
   * Internal validation, conflict checks, rollback & error isolation
   * -------------------------------------------------------------------------- */

  private validateManifest(plugin: RSpreadsheetPlugin): void {
    if (!plugin || typeof plugin !== 'object') {
      throw new PluginRegistryError('INVALID_MANIFEST', '', 'Plugin manifest must be an object.');
    }
    const id = typeof plugin.id === 'string' ? plugin.id : '';
    if (!PLUGIN_ID_RE.test(id)) {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        id,
        `Invalid plugin id "${id}". Must match ${PLUGIN_ID_RE.source}.`,
      );
    }
    if (typeof plugin.name !== 'string' || plugin.name.trim().length === 0) {
      throw new PluginRegistryError('INVALID_MANIFEST', id, `Plugin "${id}" must have a non-empty name.`);
    }
    if (typeof plugin.version !== 'string' || parseSemVer(plugin.version) === null) {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        id,
        `Plugin "${id}" has invalid SemVer version "${String(plugin.version)}".`,
      );
    }
    if (typeof plugin.apiVersion !== 'string' || plugin.apiVersion.trim().length === 0) {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        id,
        `Plugin "${id}" must declare a SemVer apiVersion range.`,
      );
    }
    if (plugin.activate !== undefined && typeof plugin.activate !== 'function') {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        id,
        `Plugin "${id}" activate hook must be a function when provided.`,
      );
    }
    if (plugin.deactivate !== undefined && typeof plugin.deactivate !== 'function') {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        id,
        `Plugin "${id}" deactivate hook must be a function when provided.`,
      );
    }
    if (!satisfiesSemVerRange(this.hostApiVersion, plugin.apiVersion)) {
      throw new PluginRegistryError(
        'INCOMPATIBLE_API',
        id,
        `Plugin "${id}" requires API "${plugin.apiVersion}", but host provides "${this.hostApiVersion}".`,
      );
    }
  }

  private checkConflicts(plugin: RSpreadsheetPlugin): RegisteredContributionKeys {
    if (this.entries.has(plugin.id)) {
      throw new PluginRegistryError(
        'CONFLICT',
        plugin.id,
        `Plugin "${plugin.id}" is already registered.`,
      );
    }

    const keys: RegisteredContributionKeys = {
      functionNames: [],
      toolbarIds: [],
      contextMenuIds: [],
      sidePanelIds: [],
      statusBarIds: [],
      localeIds: [],
      themeIds: [],
    };

    switch (plugin.kind) {
      case 'custom-function': {
        if (!Array.isArray(plugin.functions)) {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `CustomFunctionPlugin "${plugin.id}" must declare a functions array.`,
          );
        }
        const localSeen = new Set<string>();
        for (const fn of plugin.functions) {
          if (!fn || typeof fn !== 'object' || typeof fn.name !== 'string') {
            throw new PluginRegistryError(
              'INVALID_MANIFEST',
              plugin.id,
              `Invalid function entry in plugin "${plugin.id}".`,
            );
          }
          const norm = normalizeFnName(fn.name);
          if (!FUNCTION_NAME_RE.test(norm)) {
            throw new PluginRegistryError(
              'INVALID_MANIFEST',
              plugin.id,
              `Invalid function name "${fn.name}" in plugin "${plugin.id}".`,
            );
          }
          if (typeof fn.evaluate !== 'function') {
            throw new PluginRegistryError(
              'INVALID_MANIFEST',
              plugin.id,
              `Custom function "${norm}" in plugin "${plugin.id}" must implement evaluate().`,
            );
          }
          if (typeof fn.summary !== 'string' || typeof fn.syntax !== 'string' || !Array.isArray(fn.parameters)) {
            throw new PluginRegistryError(
              'INVALID_MANIFEST',
              plugin.id,
              `Custom function "${norm}" in plugin "${plugin.id}" must declare summary, syntax, and parameters array.`,
            );
          }
          if (localSeen.has(norm) || this.functions.has(norm)) {
            const owner = this.functions.get(norm)?.pluginId ?? plugin.id;
            throw new PluginRegistryError(
              'CONFLICT',
              plugin.id,
              `Custom function "${norm}" conflicts with plugin "${owner}".`,
            );
          }
          localSeen.add(norm);
          keys.functionNames.push(norm);
        }
        break;
      }

      case 'cell-decorator': {
        if (typeof plugin.getLook !== 'function') {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `CellDecoratorPlugin "${plugin.id}" must implement getLook().`,
          );
        }
        if (plugin.paintDecoration !== undefined && typeof plugin.paintDecoration !== 'function') {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `CellDecoratorPlugin "${plugin.id}" paintDecoration must be a function when provided.`,
          );
        }
        if (
          plugin.priority !== undefined &&
          (typeof plugin.priority !== 'number' || !Number.isFinite(plugin.priority))
        ) {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `CellDecoratorPlugin "${plugin.id}" priority must be a finite number when provided.`,
          );
        }
        break;
      }

      case 'ui-slot': {
        checkSlotIds(
          plugin.id,
          'toolbar',
          plugin.toolbarItems,
          this.toolbarItems,
          keys.toolbarIds,
          (item, id) => {
            if (typeof item.onExecute !== 'function') {
              throw new PluginRegistryError(
                'INVALID_MANIFEST',
                plugin.id,
                `Toolbar item "${id}" in plugin "${plugin.id}" must implement onExecute().`,
              );
            }
          },
        );
        checkSlotIds(
          plugin.id,
          'contextMenu',
          plugin.contextMenuItems,
          this.contextMenuItems,
          keys.contextMenuIds,
          (item, id) => {
            if (typeof item.onExecute !== 'function') {
              throw new PluginRegistryError(
                'INVALID_MANIFEST',
                plugin.id,
                `Context menu item "${id}" in plugin "${plugin.id}" must implement onExecute().`,
              );
            }
          },
        );
        checkSlotIds(
          plugin.id,
          'sidePanel',
          plugin.sidePanels,
          this.sidePanels,
          keys.sidePanelIds,
          (item, id) => {
            if (typeof item.mount !== 'function') {
              throw new PluginRegistryError(
                'INVALID_MANIFEST',
                plugin.id,
                `Side panel "${id}" in plugin "${plugin.id}" must implement mount().`,
              );
            }
          },
        );
        checkSlotIds(
          plugin.id,
          'statusBar',
          plugin.statusBarWidgets,
          this.statusBarWidgets,
          keys.statusBarIds,
          (item, id) => {
            if (typeof item.render !== 'function') {
              throw new PluginRegistryError(
                'INVALID_MANIFEST',
                plugin.id,
                `Status bar widget "${id}" in plugin "${plugin.id}" must implement render().`,
              );
            }
          },
        );
        break;
      }

      case 'locale-theme': {
        checkSlotIds(plugin.id, 'locale', plugin.locales, this.locales, keys.localeIds);
        checkSlotIds(plugin.id, 'theme', plugin.themes, this.themes, keys.themeIds);
        break;
      }

      case 'sync-adapter': {
        const protocolId = typeof plugin.protocolId === 'string' ? plugin.protocolId.trim() : '';
        if (!protocolId) {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `SyncAdapterPlugin "${plugin.id}" must specify a non-empty protocolId.`,
          );
        }
        if (typeof plugin.createSession !== 'function') {
          throw new PluginRegistryError(
            'INVALID_MANIFEST',
            plugin.id,
            `SyncAdapterPlugin "${plugin.id}" must implement createSession().`,
          );
        }
        const existing = this.syncAdapters.get(protocolId);
        if (existing) {
          throw new PluginRegistryError(
            'CONFLICT',
            plugin.id,
            `Sync protocol "${protocolId}" conflicts with plugin "${existing.id}".`,
          );
        }
        return { ...keys, syncProtocolId: protocolId };
      }

      default: {
        const exhaustive: never = plugin;
        throw new PluginRegistryError(
          'INVALID_MANIFEST',
          String((exhaustive as { id?: unknown }).id ?? ''),
          `Unsupported plugin kind "${String((exhaustive as { kind?: unknown }).kind)}".`,
        );
      }
    }

    return keys;
  }

  private commitEntry(plugin: RSpreadsheetPlugin, keys: RegisteredContributionKeys): void {
    this.entries.set(plugin.id, { plugin, keys });

    switch (plugin.kind) {
      case 'custom-function':
        for (const fn of plugin.functions) {
          this.functions.set(normalizeFnName(fn.name), { pluginId: plugin.id, spec: fn });
        }
        break;

      case 'cell-decorator':
        this.decorators.push(plugin);
        this.decorators.sort((a, b) => (a.priority ?? 0) - (b.priority ?? 0));
        break;

      case 'ui-slot':
        for (const item of plugin.toolbarItems ?? []) {
          const id = item.id.trim();
          this.toolbarItems.set(id, { pluginId: plugin.id, id, item });
        }
        for (const item of plugin.contextMenuItems ?? []) {
          const id = item.id.trim();
          this.contextMenuItems.set(id, { pluginId: plugin.id, id, item });
        }
        for (const item of plugin.sidePanels ?? []) {
          const id = item.id.trim();
          this.sidePanels.set(id, { pluginId: plugin.id, id, item });
        }
        for (const item of plugin.statusBarWidgets ?? []) {
          const id = item.id.trim();
          this.statusBarWidgets.set(id, { pluginId: plugin.id, id, item });
        }
        break;

      case 'locale-theme':
        for (const loc of plugin.locales ?? []) {
          const id = loc.id.trim();
          this.locales.set(id, { pluginId: plugin.id, id, item: loc });
        }
        for (const theme of plugin.themes ?? []) {
          const id = theme.id.trim();
          this.themes.set(id, { pluginId: plugin.id, id, item: theme });
        }
        break;

      case 'sync-adapter':
        this.syncAdapters.set(plugin.protocolId.trim(), plugin);
        break;
    }
  }

  private rollbackEntry(pluginId: string): void {
    const entry = this.entries.get(pluginId);
    if (!entry) {
      return;
    }
    this.entries.delete(pluginId);

    const { keys } = entry;
    for (const fnName of keys.functionNames) {
      this.functions.delete(fnName);
    }
    if (entry.plugin.kind === 'cell-decorator') {
      const idx = this.decorators.findIndex((d) => d.id === pluginId);
      if (idx >= 0) {
        this.decorators.splice(idx, 1);
      }
    }
    for (const id of keys.toolbarIds) this.toolbarItems.delete(id);
    for (const id of keys.contextMenuIds) this.contextMenuItems.delete(id);
    for (const id of keys.sidePanelIds) this.sidePanels.delete(id);
    for (const id of keys.statusBarIds) this.statusBarWidgets.delete(id);
    for (const id of keys.localeIds) this.locales.delete(id);
    for (const id of keys.themeIds) this.themes.delete(id);
    if (keys.syncProtocolId !== undefined) {
      this.syncAdapters.delete(keys.syncProtocolId);
    }
  }

  private createHostContext(pluginId: string): PluginHostContext {
    return {
      sdkApiVersion: this.hostApiVersion,
      getLocaleId: () => this.options.getLocaleId?.() ?? 'vi-VN',
      getThemeMode: () => this.options.getThemeMode?.() ?? 'light',
      log: (level, message, details) => {
        try {
          this.options.onLog?.(pluginId, level, message, details);
        } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- chắn đệ quy lỗi ngược về plugin khi chính callback ghi log của host ném ngoại lệ
          // Host logger failures never propagate back to plugins.
        }
      },
      ...(this.options.emitHostEvent
        ? {
            emitHostEvent: (eventName: string, payload?: unknown) => {
              try {
                this.options.emitHostEvent?.(pluginId, eventName, payload);
              } catch (err) {
                this.recordError(pluginId, 'HOOK_ERROR', `hostEvent:${eventName}`, err);
              }
            },
          }
        : {}),
    };
  }

  private recordError(
    pluginId: string,
    code: PluginErrorCode,
    hook: string,
    error: unknown,
  ): PluginErrorEvent {
    const message = error instanceof Error ? error.message : String(error);
    const event: PluginErrorEvent = {
      pluginId,
      code,
      hook,
      error,
      message,
      timestampMs: Date.now(),
    };
    this.errors.push(event);
    if (this.errors.length > MAX_STORED_ERRORS) {
      this.errors.shift();
    }
    try {
      this.options.onError?.(event);
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- chắn đệ quy vô hạn khi chính callback quan sát lỗi onError ném ngoại lệ
      // Never let error observer crash the host.
    }
    this.emit('error', event);
    return event;
  }

  private emit<K extends keyof PluginRegistryEventMap>(
    event: K,
    payload: PluginRegistryEventMap[K],
  ): void {
    for (const listener of [...this.listeners[event]]) {
      try {
        swallowRejection(listener(payload));
      } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- cô lập lỗi của từng subscriber để không làm gãy các subscriber còn lại
        // Isolate subscriber faults from registry stability.
      }
    }
  }
}

function normalizeFnName(name: string): string {
  return name.trim().toUpperCase();
}

function lookupLocalizedFunctionDoc(
  i18n: CustomFunctionSpec['i18n'],
  localeId: string,
): import('./types.js').CustomFunctionLocaleDoc | undefined {
  if (!i18n) return undefined;
  const trimmed = localeId.trim();
  if (!trimmed) return undefined;
  if (Object.hasOwn(i18n, trimmed)) {
    return i18n[trimmed];
  }
  const lower = trimmed.toLowerCase();
  const baseLang = lower.split(/[-_]/)[0] ?? lower;
  let langFallback: import('./types.js').CustomFunctionLocaleDoc | undefined;
  for (const key of Object.keys(i18n)) {
    const keyLower = key.toLowerCase();
    if (keyLower === lower) {
      return i18n[key];
    }
    if (!langFallback && (keyLower === baseLang || keyLower.split(/[-_]/)[0] === baseLang)) {
      langFallback = i18n[key];
    }
  }
  return langFallback;
}

function toSummary(plugin: RSpreadsheetPlugin): PluginSummary {
  return {
    id: plugin.id,
    name: plugin.name,
    version: plugin.version,
    apiVersion: plugin.apiVersion,
    kind: plugin.kind,
  };
}

function compareByOrder(a: { readonly order?: number }, b: { readonly order?: number }): number {
  return (a.order ?? 0) - (b.order ?? 0);
}

function isPromiseLike(value: unknown): value is PromiseLike<unknown> {
  return (
    (typeof value === 'object' || typeof value === 'function') &&
    value !== null &&
    'then' in value &&
    typeof (value as { then?: unknown }).then === 'function'
  );
}

function swallowRejection(value: unknown): void {
  if (isPromiseLike(value)) {
    try {
      value.then(undefined, () => {
        // Suppress UnhandledPromiseRejection on rejected discarded promises.
      });
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- chặn lỗi đồng bộ từ đối tượng thenable tùy biến không chuẩn
      // Ignore faulty custom thenables.
    }
  }
}

function checkSlotIds<T extends { readonly id: string }>(
  pluginId: string,
  slotLabel: string,
  items: readonly T[] | undefined,
  existing: Map<string, StoredItem<T>>,
  outIds: string[],
  validateItem?: (item: T, normalizedId: string) => void,
): void {
  if (items === undefined) return;
  if (!Array.isArray(items)) {
    throw new PluginRegistryError(
      'INVALID_MANIFEST',
      pluginId,
      `Slot ${slotLabel} items in plugin "${pluginId}" must be an array.`,
    );
  }
  const localSeen = new Set<string>();
  for (const item of items) {
    if (!item || typeof item !== 'object' || typeof item.id !== 'string') {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        pluginId,
        `Invalid ${slotLabel} item in plugin "${pluginId}".`,
      );
    }
    const id = item.id.trim();
    if (!id) {
      throw new PluginRegistryError(
        'INVALID_MANIFEST',
        pluginId,
        `Empty ${slotLabel} id in plugin "${pluginId}".`,
      );
    }
    validateItem?.(item, id);
    if (localSeen.has(id) || existing.has(id)) {
      const owner = existing.get(id)?.pluginId ?? pluginId;
      throw new PluginRegistryError(
        'CONFLICT',
        pluginId,
        `Slot ${slotLabel} id "${id}" conflicts with plugin "${owner}".`,
      );
    }
    localSeen.add(id);
    outIds.push(id);
  }
}
