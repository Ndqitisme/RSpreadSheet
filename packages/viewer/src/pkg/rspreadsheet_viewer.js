let __rs_wasm_gen = 0;
function __rs_make_finalizer(freeFn) {
    if (typeof FinalizationRegistry === 'undefined') return { register: () => {}, unregister: () => {} };
    const reg = new FinalizationRegistry((held) => {
        if (held && held.gen === __rs_wasm_gen && wasm) {
            try { freeFn(held.ptr, 1); } catch {}
        }
    });
    return {
        register(target, ptr, token) { reg.register(target, { ptr, gen: __rs_wasm_gen }, token); },
        unregister(token) { reg.unregister(token); },
    };
}
/* @ts-self-types="./rspreadsheet_viewer.d.ts" */

/**
 * Ultra-light read-only spreadsheet viewer engine exported to WebAssembly.
 */
export class ViewerEngine {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        ViewerEngineFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_viewerengine_free(ptr, 0);
    }
    /**
     * Zero-based index of the workbook's active worksheet (`0` if empty).
     * @returns {number}
     */
    active_sheet_index() {
        const ret = wasm.viewerengine_active_sheet_index(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Returns content-space `[x_px, y_px, w_px, h_px]` of `(row, col)` (expanding merged cells).
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @returns {Float64Array}
     */
    cell_rect(sheet, row, col) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_cell_rect(retptr, this.__wbg_ptr, sheet, row, col);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            var v1 = getArrayF64FromWasm0(r0, r1).slice();
            wasm.__wbindgen_export(r0, r1 * 8, 8);
            return v1;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * The chart `id` as JSON of its XML, the theme colours and the values of its formulas.
     * @param {number} sheet
     * @param {number} id
     * @returns {string}
     */
    chart_json(sheet, id) {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_chart_json(retptr, this.__wbg_ptr, sheet, id);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Serializes range `(r1, c1)..=(r2, c2)` on `sheet` into `{"tsv":"...","html":"..."}` for HTTP clipboard copy.
     * @param {number} sheet
     * @param {number} r12
     * @param {number} c1
     * @param {number} r2
     * @param {number} c2
     * @returns {string}
     */
    copy_range_tsv_html(sheet, r12, c1, r2, c2) {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_copy_range_tsv_html(retptr, this.__wbg_ptr, sheet, r12, c1, r2, c2);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Expands virtual scrollable grid dimensions on `sheet` to at least `(rows, cols)` (clamped to
     * `EXCEL_MAX_ROWS` × `EXCEL_MAX_COLS`) for elastic Google-Sheets-like viewport scrolling.
     * @param {number} sheet
     * @param {number} rows
     * @param {number} cols
     * @returns {boolean}
     */
    ensure_grid(sheet, rows, cols) {
        const ret = wasm.viewerengine_ensure_grid(this.__wbg_ptr, sheet, rows, cols);
        return ret !== 0;
    }
    /**
     * Finds visible cells on `sheet` whose displayed text contains `query`, returning JSON
     * `[{"row":r,"col":c,"text":"..."},...]`.
     * @param {number} sheet
     * @param {string} query
     * @param {boolean} match_case
     * @returns {string}
     */
    find_matches_json(sheet, query, match_case) {
        let deferred4_0;
        let deferred4_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            const val2 = +sheet;
            const val3 = +match_case;
            const ptr0 = passStringToWasm0(query, wasm.__wbindgen_export2, wasm.__wbindgen_export3);
            const len0 = WASM_VECTOR_LEN;
            wasm.viewerengine_find_matches_json(retptr, this.__wbg_ptr, val2, ptr0, len0, val3);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred4_0 = r0;
            deferred4_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred4_0, deferred4_1, 1);
        }
    }
    /**
     * `values` in the number format `code`.
     * @param {string} code
     * @param {Float64Array | number[]} values
     * @returns {string[]}
     */
    format_values(code, values) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            let ptr0, len0, ptr1, len1;
            try {
                ptr0 = passStringToWasm0(code, wasm.__wbindgen_export2, wasm.__wbindgen_export3);
                len0 = WASM_VECTOR_LEN;
                ptr1 = passArrayF64ToWasm0(values, wasm.__wbindgen_export2);
                len1 = WASM_VECTOR_LEN;
            } catch (e) {
                if (ptr1) { wasm.__wbindgen_export(ptr1, len1 * 8, 8); }
                if (ptr0) { wasm.__wbindgen_export(ptr0, len0 * 1, 1); }
                throw e;
            }
            wasm.viewerengine_format_values(retptr, this.__wbg_ptr, ptr0, len0, ptr1, len1);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            var v3 = getArrayJsValueFromWasm0(r0, r1);
            wasm.__wbindgen_export(r0, r1 * 4, 4);
            return v3;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * Returns the formatted display text of cell `(sheet, row, col)`.
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @returns {string}
     */
    get_cell_display(sheet, row, col) {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_get_cell_display(retptr, this.__wbg_ptr, sheet, row, col);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Returns the active display locale identifier.
     * @returns {string}
     */
    get_locale() {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_get_locale(retptr, this.__wbg_ptr);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Returns raw (lazily inflated) image bytes for `media_id` (`None` if missing).
     * @param {number} media_id
     * @returns {Uint8Array | undefined}
     */
    get_media_bytes(media_id) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_get_media_bytes(retptr, this.__wbg_ptr, media_id);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            let v1;
            if (r0 !== 0) {
                v1 = getArrayU8FromWasm0(r0, r1).slice();
                wasm.__wbindgen_export(r0, r1 * 1, 1);
            }
            return v1;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * Returns resolved content-space drawings/images/shapes/placeholders for `sheet` as JSON.
     * @param {number} sheet
     * @returns {string}
     */
    get_sheet_drawings_json(sheet) {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_get_sheet_drawings_json(retptr, this.__wbg_ptr, sheet);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Returns the active local timezone offset in minutes relative to UTC.
     * @returns {number}
     */
    get_timezone_offset_minutes() {
        const ret = wasm.viewerengine_get_timezone_offset_minutes(this.__wbg_ptr);
        return ret;
    }
    /**
     * Returns `true` if any loaded formula cell lacked a cached `<v>` value on load and needs
     * recalculation via the lazy-loaded full `@rspreadsheet/wasm` engine.
     * @returns {boolean}
     */
    has_uncached_formulas() {
        const ret = wasm.viewerengine_has_uncached_formulas(this.__wbg_ptr);
        return ret !== 0;
    }
    /**
     * Hit-tests a logical canvas point `(x_px, y_px)` against headers and 4 freeze panes.
     * Returns `[kind, row, col]` where `kind`: `0 = Cell`, `1 = ColHeader`, `2 = RowHeader`,
     * `3 = LeadCorner`, `-1 = Miss`.
     * @param {number} sheet
     * @param {number} x_px
     * @param {number} y_px
     * @param {number} scroll_x
     * @param {number} scroll_y
     * @param {number} vw
     * @param {number} vh
     * @returns {Int32Array}
     */
    hit_test(sheet, x_px, y_px, scroll_x, scroll_y, vw, vh) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_hit_test(retptr, this.__wbg_ptr, sheet, x_px, y_px, scroll_x, scroll_y, vw, vh);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            var v1 = getArrayI32FromWasm0(r0, r1).slice();
            wasm.__wbindgen_export(r0, r1 * 4, 4);
            return v1;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * Lists all worksheets as JSON: `[{"id":u16,"index":u32,"name":"...","hidden":bool,"tabColor":"#RRGGBB"|null}]`.
     * @returns {string}
     */
    list_sheets_json() {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_list_sheets_json(retptr, this.__wbg_ptr);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Loads an OpenXML `.xlsx` buffer into this viewer engine.
     *
     * Returns a structured `[CODE]` error (`EMPTY_FILE`, `CORRUPT_ZIP`, `ENCRYPTED_FILE`,
     * `LEGACY_XLS`, `UNSUPPORTED_FORMAT`, `BUDGET_EXCEEDED`) on failure without mutating
     * previously loaded state or panicking.
     * @param {Uint8Array | number[]} bytes
     */
    load_xlsx(bytes) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            const ptr0 = passArray8ToWasm0(bytes, wasm.__wbindgen_export2);
            const len0 = WASM_VECTOR_LEN;
            wasm.viewerengine_load_xlsx(retptr, this.__wbg_ptr, ptr0, len0);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            if (r1) {
                throw takeFromExternrefTable0(r0);
            }
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * Returns `[top_row, left_col, bottom_row, right_col]` if `(row, col)` belongs to a merge, else `[]`.
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @returns {Uint32Array}
     */
    merged_region_at(sheet, row, col) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_merged_region_at(retptr, this.__wbg_ptr, sheet, row, col);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            var v1 = getArrayU32FromWasm0(r0, r1).slice();
            wasm.__wbindgen_export(r0, r1 * 4, 4);
            return v1;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
    /**
     * Creates an empty viewer engine initialized with `locale_id` (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
     * @param {string} locale_id
     */
    constructor(locale_id) {
        const ptr0 = passStringToWasm0(locale_id, wasm.__wbindgen_export2, wasm.__wbindgen_export3);
        const len0 = WASM_VECTOR_LEN;
        const ret = wasm.viewerengine_new(ptr0, len0);
        this.__wbg_ptr = ret;
        ViewerEngineFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * Raw WASM linear-memory pointer to the most recently encoded `RSF1` frame buffer.
     * @returns {number}
     */
    render_buffer_ptr() {
        const ret = wasm.viewerengine_render_buffer_ptr(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Encodes a zero-copy Little-Endian `RSF1` v1 viewport frame into internal linear memory and
     * returns the byte length (read via [`Self::render_buffer_ptr`]).
     * @param {number} sheet
     * @param {number} scroll_x
     * @param {number} scroll_y
     * @param {number} vw
     * @param {number} vh
     * @param {number} dpr
     * @param {number} zoom
     * @returns {number}
     */
    render_viewport(sheet, scroll_x, scroll_y, vw, vh, dpr, zoom) {
        const ret = wasm.viewerengine_render_viewport(this.__wbg_ptr, sheet, scroll_x, scroll_y, vw, vh, dpr, zoom);
        return ret >>> 0;
    }
    /**
     * Seeds the physical Unix epoch clock (in milliseconds) for read-only viewer rendering.
     * @param {number} now_ms
     */
    set_clock_unix_ms(now_ms) {
        wasm.viewerengine_set_clock_unix_ms(this.__wbg_ptr, now_ms);
    }
    /**
     * Toggles Warm Stone Light/Dark mode palette for WCAG 4.5:1 cell contrast lifting.
     * @param {boolean} dark
     */
    set_dark_mode(dark) {
        wasm.viewerengine_set_dark_mode(this.__wbg_ptr, dark);
    }
    /**
     * Sets highlighted find matches (`[row, col, ...]`) and 0-based `current` match index (`-1` for none).
     * @param {Uint32Array | number[]} cells
     * @param {number} current
     */
    set_find_matches(cells, current) {
        const val2 = +current;
        const ptr0 = passArray32ToWasm0(cells, wasm.__wbindgen_export2);
        const len0 = WASM_VECTOR_LEN;
        wasm.viewerengine_set_find_matches(this.__wbg_ptr, ptr0, len0, val2);
    }
    /**
     * Switches active display locale (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
     * @param {string} locale_id
     */
    set_locale(locale_id) {
        const ptr0 = passStringToWasm0(locale_id, wasm.__wbindgen_export2, wasm.__wbindgen_export3);
        const len0 = WASM_VECTOR_LEN;
        wasm.viewerengine_set_locale(this.__wbg_ptr, ptr0, len0);
    }
    /**
     * Sets the active cell (`[]` or `[row, col]`) and primary selection (`[]` or `[r1, c1, r2, c2]`).
     * @param {Uint32Array | number[]} active
     * @param {Uint32Array | number[]} primary
     */
    set_selection(active, primary) {
        let ptr0, len0, ptr1, len1;
        try {
            ptr0 = passArray32ToWasm0(active, wasm.__wbindgen_export2);
            len0 = WASM_VECTOR_LEN;
            ptr1 = passArray32ToWasm0(primary, wasm.__wbindgen_export2);
            len1 = WASM_VECTOR_LEN;
        } catch (e) {
            if (ptr1) { wasm.__wbindgen_export(ptr1, len1 * 4, 4); }
            if (ptr0) { wasm.__wbindgen_export(ptr0, len0 * 4, 4); }
            throw e;
        }
        wasm.viewerengine_set_selection(this.__wbg_ptr, ptr0, len0, ptr1, len1);
    }
    /**
     * Sets explicit ARGB (`0xAARRGGBB`) theme tokens for Light/Dark mode.
     * @param {boolean} dark_mode
     * @param {number} cell_back
     * @param {number} cell_text
     * @param {number} grid_line
     */
    set_theme_tokens(dark_mode, cell_back, cell_text, grid_line) {
        wasm.viewerengine_set_theme_tokens(this.__wbg_ptr, dark_mode, cell_back, cell_text, grid_line);
    }
    /**
     * Configures the local timezone offset in minutes relative to UTC (positive east of UTC,
     * matching JS `-new Date().getTimezoneOffset()`; clamped to `-720..=840`).
     * @param {number} offset_minutes
     */
    set_timezone_offset_minutes(offset_minutes) {
        wasm.viewerengine_set_timezone_offset_minutes(this.__wbg_ptr, offset_minutes);
    }
    /**
     * Total number of worksheets in the loaded workbook (including hidden sheets).
     * @returns {number}
     */
    sheet_count() {
        const ret = wasm.viewerengine_sheet_count(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Returns layout metrics and view flags for `sheet` as a JSON object.
     * @param {number} sheet
     * @returns {string}
     */
    sheet_metrics_json(sheet) {
        let deferred1_0;
        let deferred1_1;
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_sheet_metrics_json(retptr, this.__wbg_ptr, sheet);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            deferred1_0 = r0;
            deferred1_1 = r1;
            return getStringFromWasm0(r0, r1);
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
            wasm.__wbindgen_export(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Batched visible row & column header layout in a single FFI call:
     * `[frozen_col_count, scroll_col_count, frozen_row_count, scroll_row_count, ...triples(index, offset_px, size_px)]`.
     * @param {number} sheet
     * @param {number} scroll_x
     * @param {number} scroll_y
     * @param {number} vw
     * @param {number} vh
     * @returns {Float64Array}
     */
    visible_axis_layout(sheet, scroll_x, scroll_y, vw, vh) {
        try {
            const retptr = wasm.__wbindgen_add_to_stack_pointer(-16) >>> 0;
            wasm.viewerengine_visible_axis_layout(retptr, this.__wbg_ptr, sheet, scroll_x, scroll_y, vw, vh);
            var r0 = getDataViewMemory0().getInt32(retptr + 4 * 0, true);
            var r1 = getDataViewMemory0().getInt32(retptr + 4 * 1, true);
            var v1 = getArrayF64FromWasm0(r0, r1).slice();
            wasm.__wbindgen_export(r0, r1 * 8, 8);
            return v1;
        } finally {
            wasm.__wbindgen_add_to_stack_pointer(16);
        }
    }
}
if (Symbol.dispose) ViewerEngine.prototype[Symbol.dispose] = ViewerEngine.prototype.free;
function __wbg_get_imports() {
    const import0 = {
        __proto__: null,
        __wbg___wbindgen_throw_a69a1cfc42edeaa0: function(arg0, arg1) {
            throw new Error(getStringFromWasm0(arg0, arg1));
        },
        __wbindgen_generic_0000000000000001: function(arg0, arg1) {
            // Cast intrinsic for `Ref(String) -> Externref`.
            const ret = getStringFromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_init_externref_table: function() {
            const table = wasm.__wbindgen_externrefs;
            table.set(0, undefined);
            table.set(1024, undefined);
            table.set(1025, null);
            table.set(1026, true);
            table.set(1027, false);
        },
    };
    return {
        __proto__: null,
        "./rspreadsheet_viewer_bg.js": import0,
    };
}

const ViewerEngineFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : __rs_make_finalizer((ptr, a) => wasm.__wbg_viewerengine_free(ptr, a));

function getArrayF64FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getFloat64ArrayMemory0().subarray(ptr / 8, ptr / 8 + len);
}

function getArrayI32FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getInt32ArrayMemory0().subarray(ptr / 4, ptr / 4 + len);
}

function getArrayJsValueFromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    const mem = getDataViewMemory0();
    const result = [];
    for (let i = ptr; i < ptr + 4 * len; i += 4) {
        result.push(wasm.__wbindgen_externrefs.get(mem.getUint32(i, true)));
    }
    wasm.__wbindgen_export4(ptr, len);
    return result;
}

function getArrayU32FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint32ArrayMemory0().subarray(ptr / 4, ptr / 4 + len);
}

function getArrayU8FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint8ArrayMemory0().subarray(ptr / 1, ptr / 1 + len);
}

let cachedDataViewMemory0 = null;
function getDataViewMemory0() {
    if (cachedDataViewMemory0 === null || cachedDataViewMemory0.buffer.detached === true || (cachedDataViewMemory0.buffer.detached === undefined && cachedDataViewMemory0.buffer !== wasm.memory.buffer)) {
        cachedDataViewMemory0 = new DataView(wasm.memory.buffer);
    }
    return cachedDataViewMemory0;
}

let cachedFloat64ArrayMemory0 = null;
function getFloat64ArrayMemory0() {
    if (cachedFloat64ArrayMemory0 === null || cachedFloat64ArrayMemory0.byteLength === 0) {
        cachedFloat64ArrayMemory0 = new Float64Array(wasm.memory.buffer);
    }
    return cachedFloat64ArrayMemory0;
}

let cachedInt32ArrayMemory0 = null;
function getInt32ArrayMemory0() {
    if (cachedInt32ArrayMemory0 === null || cachedInt32ArrayMemory0.byteLength === 0) {
        cachedInt32ArrayMemory0 = new Int32Array(wasm.memory.buffer);
    }
    return cachedInt32ArrayMemory0;
}

function getStringFromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    if (len <= 12) {
        const mem = getUint8ArrayMemory0();
        const end = ptr + len;
        let str = '';
        let i = ptr;
        for (; i + 4 <= end; i += 4) {
            const a = mem[i], b = mem[i + 1], c = mem[i + 2], d = mem[i + 3];
            if ((a | b | c | d) > 0x7F) break;
            str += String.fromCharCode(a, b, c, d);
        }
        for (; i < end; i++) {
            if (mem[i] > 0x7F) break;
            str += String.fromCharCode(mem[i]);
        }
        if (i === end) return str;
    }
    return decodeText(getUint8ArrayMemory0().subarray(ptr, ptr + len));
}

let cachedUint32ArrayMemory0 = null;
function getUint32ArrayMemory0() {
    if (cachedUint32ArrayMemory0 === null || cachedUint32ArrayMemory0.byteLength === 0) {
        cachedUint32ArrayMemory0 = new Uint32Array(wasm.memory.buffer);
    }
    return cachedUint32ArrayMemory0;
}

let cachedUint8ArrayMemory0 = null;
function getUint8ArrayMemory0() {
    if (cachedUint8ArrayMemory0 === null || cachedUint8ArrayMemory0.byteLength === 0) {
        cachedUint8ArrayMemory0 = new Uint8Array(wasm.memory.buffer);
    }
    return cachedUint8ArrayMemory0;
}

function passArray32ToWasm0(arg, malloc) {
    const ptr = malloc(arg.length * 4, 4) >>> 0;
    getUint32ArrayMemory0().set(arg, ptr / 4);
    WASM_VECTOR_LEN = arg.length;
    return ptr;
}

function passArray8ToWasm0(arg, malloc) {
    const ptr = malloc(arg.length * 1, 1) >>> 0;
    getUint8ArrayMemory0().set(arg, ptr / 1);
    WASM_VECTOR_LEN = arg.length;
    return ptr;
}

function passArrayF64ToWasm0(arg, malloc) {
    const ptr = malloc(arg.length * 8, 8) >>> 0;
    getFloat64ArrayMemory0().set(arg, ptr / 8);
    WASM_VECTOR_LEN = arg.length;
    return ptr;
}

function passStringToWasm0(arg, malloc, realloc) {
    if (realloc === undefined) {
        const buf = cachedTextEncoder.encode(arg);
        const ptr = malloc(buf.length, 1) >>> 0;
        getUint8ArrayMemory0().subarray(ptr, ptr + buf.length).set(buf);
        WASM_VECTOR_LEN = buf.length;
        return ptr;
    }

    let len = arg.length;
    let ptr = malloc(len, 1) >>> 0;

    const mem = getUint8ArrayMemory0();

    let offset = 0;

    for (; offset < len; offset++) {
        const code = arg.charCodeAt(offset);
        if (code > 0x7F) break;
        mem[ptr + offset] = code;
    }
    if (offset !== len) {
        if (offset !== 0) {
            arg = arg.slice(offset);
        }
        ptr = realloc(ptr, len, len = offset + arg.length * 3, 1) >>> 0;
        const view = getUint8ArrayMemory0().subarray(ptr + offset, ptr + len);
        const ret = cachedTextEncoder.encodeInto(arg, view);

        offset += ret.written;
        ptr = realloc(ptr, len, offset, 1) >>> 0;
    }

    WASM_VECTOR_LEN = offset;
    return ptr;
}

function takeFromExternrefTable0(idx) {
    const value = wasm.__wbindgen_externrefs.get(idx);
    wasm.__wbindgen_export5(idx);
    return value;
}

let cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
cachedTextDecoder.decode();
const MAX_SAFARI_DECODE_BYTES = 2146435072;
let numBytesDecoded = 0;
function decodeText(bytes) {
    numBytesDecoded += bytes.length;
    if (numBytesDecoded >= MAX_SAFARI_DECODE_BYTES) {
        cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
        cachedTextDecoder.decode();
        numBytesDecoded = bytes.length;
    }
    return cachedTextDecoder.decode(bytes);
}

const cachedTextEncoder = new TextEncoder();

if (!('encodeInto' in cachedTextEncoder)) {
    cachedTextEncoder.encodeInto = function (arg, view) {
        const buf = cachedTextEncoder.encode(arg);
        view.set(buf);
        return {
            read: arg.length,
            written: buf.length
        };
    };
}

let WASM_VECTOR_LEN = 0;

let wasmModule, wasmInstance, wasm;
function __wbg_finalize_init(instance, module) {
    wasmInstance = instance;
    wasm = instance.exports;
    wasmModule = module;
    cachedDataViewMemory0 = null;
    cachedFloat64ArrayMemory0 = null;
    cachedInt32ArrayMemory0 = null;
    cachedUint32ArrayMemory0 = null;
    cachedUint8ArrayMemory0 = null;
    wasm.__wbindgen_start();
    return wasm;
}

async function __wbg_load(module, imports) {
    if (typeof Response === 'function' && module instanceof Response) {
        if (!module.ok) {
            throw new Error(`failed to fetch Wasm: ${module.status} ${module.statusText} fetching '${module.url}'`);
        }

        if (typeof WebAssembly.instantiateStreaming === 'function') {
            try {
                return await WebAssembly.instantiateStreaming(module, imports);
            } catch (e) {
                const validResponse = expectedResponseType(module.type);

                if (validResponse && module.headers.get('Content-Type') !== 'application/wasm') {
                    console.warn("`WebAssembly.instantiateStreaming` failed because your server does not serve Wasm with `application/wasm` MIME type. Falling back to `WebAssembly.instantiate` which is slower. Original error:\n", e);

                } else { throw e; }
            }
        }

        const bytes = await module.arrayBuffer();
        return await WebAssembly.instantiate(bytes, imports);
    } else {
        const instance = await WebAssembly.instantiate(module, imports);

        if (instance instanceof WebAssembly.Instance) {
            return { instance, module };
        } else {
            return instance;
        }
    }

    function expectedResponseType(type) {
        switch (type) {
            case 'basic': case 'cors': case 'default': return true;
        }
        return false;
    }
}

function initSync(module) {
    if (wasm !== undefined) return wasm;


    if (module !== undefined) {
        if (Object.getPrototypeOf(module) === Object.prototype) {
            ({module} = module)
        } else {
            console.warn('using deprecated parameters for `initSync()`; pass a single object instead')
        }
    }

    const imports = __wbg_get_imports();
    if (!(module instanceof WebAssembly.Module)) {
        module = new WebAssembly.Module(module);
    }
    const instance = new WebAssembly.Instance(module, imports);
    return __wbg_finalize_init(instance, module);
}

let __wbg_init_promise;
async function __wbg_init(module_or_path) {
    if (wasm !== undefined) return wasm;
    if (__wbg_init_promise === undefined) {
        __wbg_init_promise = __wbg_init_once(module_or_path);
        __wbg_init_promise.catch(() => { __wbg_init_promise = undefined; });
    }
    return __wbg_init_promise;
}

async function __wbg_init_once(module_or_path) {

    if (module_or_path !== undefined) {
        if (Object.getPrototypeOf(module_or_path) === Object.prototype) {
            ({module_or_path} = module_or_path)
        } else {
            console.warn('using deprecated parameters for the initialization function; pass a single object instead')
        }
    }

    if (module_or_path === undefined) {
        module_or_path = new URL('rspreadsheet_viewer_bg.wasm', import.meta.url);
    }
    const imports = __wbg_get_imports();

    if (typeof module_or_path === 'string' || (typeof Request === 'function' && module_or_path instanceof Request) || (typeof URL === 'function' && module_or_path instanceof URL)) {
        module_or_path = fetch(module_or_path);
    }

    const { instance, module } = await __wbg_load(await module_or_path, imports);

    return __wbg_finalize_init(instance, module);
}

export { initSync, __wbg_init as default };

export function __rspreadsheet_reset() {
    __rs_wasm_gen += 1;
    wasm = undefined;
    wasmInstance = undefined;
    wasmModule = undefined;
    __wbg_init_promise = undefined;
    cachedDataViewMemory0 = null;
    cachedFloat64ArrayMemory0 = null;
    cachedInt32ArrayMemory0 = null;
    cachedUint32ArrayMemory0 = null;
    cachedUint8ArrayMemory0 = null;
}
