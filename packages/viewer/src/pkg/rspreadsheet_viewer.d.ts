/* tslint:disable */
/* eslint-disable */

/**
 * Ultra-light read-only spreadsheet viewer engine exported to WebAssembly.
 */
export class ViewerEngine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Zero-based index of the workbook's active worksheet (`0` if empty).
     */
    active_sheet_index(): number;
    /**
     * Returns content-space `[x_px, y_px, w_px, h_px]` of `(row, col)` (expanding merged cells).
     */
    cell_rect(sheet: number, row: number, col: number): Float64Array;
    /**
     * The chart `id` as JSON of its XML, the theme colours and the values of its formulas.
     */
    chart_json(sheet: number, id: number): string;
    /**
     * Serializes range `(r1, c1)..=(r2, c2)` on `sheet` into `{"tsv":"...","html":"..."}` for HTTP clipboard copy.
     */
    copy_range_tsv_html(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
    /**
     * Expands virtual scrollable grid dimensions on `sheet` to at least `(rows, cols)` (clamped to
     * `EXCEL_MAX_ROWS` × `EXCEL_MAX_COLS`) for elastic Google-Sheets-like viewport scrolling.
     */
    ensure_grid(sheet: number, rows: number, cols: number): boolean;
    /**
     * Finds visible cells on `sheet` whose displayed text contains `query`, returning JSON
     * `[{"row":r,"col":c,"text":"..."},...]`.
     */
    find_matches_json(sheet: number, query: string, match_case: boolean): string;
    /**
     * `values` in the number format `code`.
     */
    format_values(code: string, values: Float64Array | number[]): string[];
    /**
     * Returns the formatted display text of cell `(sheet, row, col)`.
     */
    get_cell_display(sheet: number, row: number, col: number): string;
    /**
     * Returns the active display locale identifier.
     */
    get_locale(): string;
    /**
     * Returns raw (lazily inflated) image bytes for `media_id` (`None` if missing).
     */
    get_media_bytes(media_id: number): Uint8Array | undefined;
    /**
     * Returns resolved content-space drawings/images/shapes/placeholders for `sheet` as JSON.
     */
    get_sheet_drawings_json(sheet: number): string;
    /**
     * Returns the active local timezone offset in minutes relative to UTC.
     */
    get_timezone_offset_minutes(): number;
    /**
     * Returns `true` if any loaded formula cell lacked a cached `<v>` value on load and needs
     * recalculation via the lazy-loaded full `@rspreadsheet/wasm` engine.
     */
    has_uncached_formulas(): boolean;
    /**
     * Hit-tests a logical canvas point `(x_px, y_px)` against headers and 4 freeze panes.
     * Returns `[kind, row, col]` where `kind`: `0 = Cell`, `1 = ColHeader`, `2 = RowHeader`,
     * `3 = LeadCorner`, `-1 = Miss`.
     */
    hit_test(sheet: number, x_px: number, y_px: number, scroll_x: number, scroll_y: number, vw: number, vh: number): Int32Array;
    /**
     * Lists all worksheets as JSON: `[{"id":u16,"index":u32,"name":"...","hidden":bool,"tabColor":"#RRGGBB"|null}]`.
     */
    list_sheets_json(): string;
    /**
     * Loads an OpenXML `.xlsx` buffer into this viewer engine.
     *
     * Returns a structured `[CODE]` error (`EMPTY_FILE`, `CORRUPT_ZIP`, `ENCRYPTED_FILE`,
     * `LEGACY_XLS`, `UNSUPPORTED_FORMAT`, `BUDGET_EXCEEDED`) on failure without mutating
     * previously loaded state or panicking.
     */
    load_xlsx(bytes: Uint8Array | number[]): void;
    /**
     * Returns `[top_row, left_col, bottom_row, right_col]` if `(row, col)` belongs to a merge, else `[]`.
     */
    merged_region_at(sheet: number, row: number, col: number): Uint32Array;
    /**
     * Creates an empty viewer engine initialized with `locale_id` (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
     */
    constructor(locale_id: string);
    /**
     * Raw WASM linear-memory pointer to the most recently encoded `RSF1` frame buffer.
     */
    render_buffer_ptr(): number;
    /**
     * Encodes a zero-copy Little-Endian `RSF1` v1 viewport frame into internal linear memory and
     * returns the byte length (read via [`Self::render_buffer_ptr`]).
     */
    render_viewport(sheet: number, scroll_x: number, scroll_y: number, vw: number, vh: number, dpr: number, zoom: number): number;
    /**
     * Seeds the physical Unix epoch clock (in milliseconds) for read-only viewer rendering.
     */
    set_clock_unix_ms(now_ms: number): void;
    /**
     * Toggles Warm Stone Light/Dark mode palette for WCAG 4.5:1 cell contrast lifting.
     */
    set_dark_mode(dark: boolean): void;
    /**
     * Sets highlighted find matches (`[row, col, ...]`) and 0-based `current` match index (`-1` for none).
     */
    set_find_matches(cells: Uint32Array | number[], current: number): void;
    /**
     * Switches active display locale (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
     */
    set_locale(locale_id: string): void;
    /**
     * Sets the active cell (`[]` or `[row, col]`) and primary selection (`[]` or `[r1, c1, r2, c2]`).
     */
    set_selection(active: Uint32Array | number[], primary: Uint32Array | number[]): void;
    /**
     * Sets explicit ARGB (`0xAARRGGBB`) theme tokens for Light/Dark mode.
     */
    set_theme_tokens(dark_mode: boolean, cell_back: number, cell_text: number, grid_line: number): void;
    /**
     * Configures the local timezone offset in minutes relative to UTC (positive east of UTC,
     * matching JS `-new Date().getTimezoneOffset()`; clamped to `-720..=840`).
     */
    set_timezone_offset_minutes(offset_minutes: number): void;
    /**
     * Total number of worksheets in the loaded workbook (including hidden sheets).
     */
    sheet_count(): number;
    /**
     * Returns layout metrics and view flags for `sheet` as a JSON object.
     */
    sheet_metrics_json(sheet: number): string;
    /**
     * Batched visible row & column header layout in a single FFI call:
     * `[frozen_col_count, scroll_col_count, frozen_row_count, scroll_row_count, ...triples(index, offset_px, size_px)]`.
     */
    visible_axis_layout(sheet: number, scroll_x: number, scroll_y: number, vw: number, vh: number): Float64Array;
}

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly __wbg_viewerengine_free: (a: number, b: number) => void;
    readonly viewerengine_active_sheet_index: (a: number) => number;
    readonly viewerengine_cell_rect: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly viewerengine_chart_json: (a: number, b: number, c: number, d: number) => void;
    readonly viewerengine_copy_range_tsv_html: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => void;
    readonly viewerengine_ensure_grid: (a: number, b: number, c: number, d: number) => number;
    readonly viewerengine_find_matches_json: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly viewerengine_format_values: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly viewerengine_get_cell_display: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly viewerengine_get_locale: (a: number, b: number) => void;
    readonly viewerengine_get_media_bytes: (a: number, b: number, c: number) => void;
    readonly viewerengine_get_sheet_drawings_json: (a: number, b: number, c: number) => void;
    readonly viewerengine_get_timezone_offset_minutes: (a: number) => number;
    readonly viewerengine_has_uncached_formulas: (a: number) => number;
    readonly viewerengine_hit_test: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => void;
    readonly viewerengine_list_sheets_json: (a: number, b: number) => void;
    readonly viewerengine_load_xlsx: (a: number, b: number, c: number, d: number) => void;
    readonly viewerengine_merged_region_at: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly viewerengine_new: (a: number, b: number) => number;
    readonly viewerengine_render_buffer_ptr: (a: number) => number;
    readonly viewerengine_render_viewport: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => number;
    readonly viewerengine_set_clock_unix_ms: (a: number, b: number) => void;
    readonly viewerengine_set_dark_mode: (a: number, b: number) => void;
    readonly viewerengine_set_find_matches: (a: number, b: number, c: number, d: number) => void;
    readonly viewerengine_set_locale: (a: number, b: number, c: number) => void;
    readonly viewerengine_set_selection: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly viewerengine_set_theme_tokens: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly viewerengine_set_timezone_offset_minutes: (a: number, b: number) => void;
    readonly viewerengine_sheet_count: (a: number) => number;
    readonly viewerengine_sheet_metrics_json: (a: number, b: number, c: number) => void;
    readonly viewerengine_visible_axis_layout: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_add_to_stack_pointer: (a: number) => number;
    readonly __wbindgen_export: (a: number, b: number, c: number) => void;
    readonly __wbindgen_export2: (a: number, b: number) => number;
    readonly __wbindgen_export3: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_export4: (a: number, b: number) => void;
    readonly __wbindgen_export5: (a: number) => void;
    readonly __wbindgen_start: () => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
