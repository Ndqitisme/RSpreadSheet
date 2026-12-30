/* tslint:disable */
/* eslint-disable */

/**
 * Core WebAssembly spreadsheet engine.
 */
export class WorkbookEngine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * The sheet that was open when the workbook was saved.
     */
    active_sheet(): number;
    /**
     * Appends a new worksheet (auto-generating a unique localized name when `name` is `None` or empty)
     * and returns its 0-based sheet index.
     */
    add_sheet(name?: string | null): number;
    /**
     * Adds a subtotal row below each run of equal values in `group_col` and a grand total below
     * `range`, which has no header row. `function` is the first argument of `SUBTOTAL`; `labels` are
     * the group label, with `{}` for the value, and the grand total label. Without `cols` the
     * existing subtotals are only removed.
     */
    add_subtotals(sheet: number, range: Uint32Array | number[], group_col: number, _function: number, cols: Uint32Array | number[], replace: boolean, labels: string[], now_ms: number): void;
    /**
     * `[filled, numeric, sum, min, max]` over the union of `ranges`.
     * Skips rows hidden by `AutoFilter`, `LocalFilterView`, or manual row hiding so Status Bar
     * aggregates match Excel and `SUBTOTAL(109)` / `SUBTOTAL(103)` 1:1.
     */
    aggregates(sheet: number, ranges: Uint32Array | number[]): Float64Array;
    /**
     * Applies an RFC-quoted TSV grid starting at `(sheet, start_row, start_col)` inside a
     * **single Undo transaction** followed by a **single DAG recalculation pass**.
     */
    apply_batch_tsv(sheet: number, start_row: number, start_col: number, tsv: string, now_ms: number): void;
    /**
     * Activates a saved local filter view on `sheet`, applying its row visibility mask directly
     * to `ViewportSpatialIndex` without mutating CRDT `AutoFilter` or emitting any CRDT op.
     */
    apply_local_filter_view(sheet: number, view_id: string): boolean;
    /**
     * Applies formatting. Each line of `patches` is `top left bottom right` followed by
     * tab-separated `key=value` pairs (see `encodeStylePatch` in `backend.ts`).
     */
    apply_styles(sheet: number, patches: string, now_ms: number): void;
    /**
     * Filter range, or `[]` when the filter is off.
     */
    auto_filter_range(sheet: number): Uint32Array;
    /**
     * Sizes rows or columns to their contents.
     */
    auto_fit(sheet: number, cols: boolean, spans: Uint32Array | number[], now_ms: number): void;
    /**
     * Sizes column `col` to its widest text and returns the new width.
     */
    auto_fit_col(sheet: number, col: number, now_ms: number): number;
    /**
     * Groups the edits made until [`Self::end_edit_group`] into one Undo step.
     */
    begin_edit_group(): void;
    /**
     * One cell as a JSON `CellSnapshot`.
     */
    cell_snapshot(sheet: number, row: number, col: number): string;
    /**
     * Changes letter casing (`"upper"|"lower"|"title"|"sentence"`, Unicode/Vietnamese aware) on
     * text cells in `[r1..=r2, c1..=c2]` (skipping formulas & non-text cells). Atomic Undo + Collab.
     *
     * Returns JSON: `{"changedCells": number}`.
     */
    change_case(sheet: number, r1: number, c1: number, r2: number, c2: number, mode: string): string;
    /**
     * The chart `id` as `{xml, theme, refs}`, or nothing when that drawing is none. `theme` holds
     * (The drawing 0, which no file has, stands for a chart still to be made.) `theme` holds
     * the colours in the order of a cell colour's `theme` index, and `refs` what
     * [`Self::chart_values`] tells of every formula in the XML, in document order.
     */
    chart_json(sheet: number, id: number): string;
    /**
     * What each of `formulas` points at: `{f, v, rows, cols, at, fmt, hidden}`. `v` lists the values
     * row by row, an error as `[text]`; it is missing where the formula leads out of the workbook or
     * nowhere. `at` is the sheet index and the first and last row and column of a single range,
     * `fmt` the number format of the first filled cell and `hidden` the stretches of `v` in hidden
     * rows or columns, each as first and last index.
     */
    chart_values(sheet: number, formulas: string[]): string;
    /**
     * Fails when inserting `count` rows (`cols` false) or columns before `at` would push cells with
     * contents off the sheet.
     */
    check_insert(sheet: number, cols: boolean, at: number, count: number): void;
    /**
     * Takes `ranges` out of every conditional format of the sheet.
     */
    clear_conditional_formats(sheet: number, ranges: Uint32Array | number[], now_ms: number): void;
    /**
     * Shows every row again and keeps the filter buttons.
     */
    clear_filters(sheet: number, now_ms: number): void;
    /**
     * Resets cell formatting in `range` back to the workbook's default `Normal` style (`xf[0]`),
     * preserving cell values, formulas, comments, and hyperlinks.
     */
    clear_formats(sheet: number, range: Uint32Array | number[], now_ms: number): void;
    /**
     * Clears values and formulas in `range`, keeping formatting.
     */
    clear_range(sheet: number, range: Uint32Array | number[], now_ms: number): void;
    /**
     * Clears the recorded unsupported-content warning after the user confirms overwriting
     * the original `.xlsx` file so subsequent saves do not warn repeatedly.
     */
    clear_unsupported_content(): void;
    /**
     * Column under the content coordinate `x`.
     */
    col_at(sheet: number, x: number): number;
    col_offset_px(sheet: number, col: number): number;
    col_width_px(sheet: number, col: number): number;
    /**
     * Exports all CRDT operations unseen by `remote_sv` as an `RSOP v1` binary delta.
     */
    collab_export_delta(remote_sv: Uint8Array | number[]): Uint8Array;
    /**
     * Exports what [`Self::collab_export_delta`] does in several deltas of up to `max_bytes`, to be
     * sent in this order.
     */
    collab_export_deltas(remote_sv: Uint8Array | number[], max_bytes: number): Uint8Array[];
    /**
     * Atomically imports an `RSOP v1` binary delta, re-binds any incoming formulas, recalculates
     * the DAG, rebuilds spatial indices, and returns the count of applied/dirty items.
     */
    collab_import_delta(delta: Uint8Array | number[], now_ms: number): number;
    /**
     * Active CRDT replica `peer_id` (`>= 1`).
     */
    collab_peer_id(): number;
    /**
     * Encodes this replica's causal `StateVector` (`RSSV v1` compact binary format).
     */
    collab_state_vector(): Uint8Array;
    /**
     * Distinct fill and font colours present in a filter column (cascading across other active
     * column filters) together with any active colour filter on `col`, returned as JSON:
     * `{"fills":["#rrggbb",...],"hasNoFill":bool,"fonts":["#rrggbb",...],"hasAutoFont":bool,"active":null|{"cellColor":bool,"color":"#rrggbb"|null}}`.
     */
    column_colors(sheet: number, col: number): string;
    /**
     * Icons that conditional formats show in a filter column, as `set:icon` with the lowest icon
     * `0`, separated by commas; the icon is left out for cells that show none. Rows hidden by other
     * columns do not count. The icon of the filter in force comes first, after `!`. `""` when the
     * column has no icon.
     */
    column_icons(sheet: number, col: number): string;
    /**
     * `1` ascending, `-1` descending, `0` when the filter column is not sorted.
     */
    column_sort_order(sheet: number, col: number): number;
    /**
     * Computes column distribution and summary statistics over `(col, r1..=r2)`.
     *
     * Returns JSON:
     * `{"totalRows": number, "nonEmpty": number, "empty": number, "uniqueCount": number, "numericCount": number, "textCount": number, "boolCount": number, "errorCount": number, "sum": number|null, "average": number|null, "median": number|null, "min": number|null, "max": number|null, "topValues": [{"value": string, "count": number, "pct": number}]}`.
     */
    column_stats(sheet: number, col: number, r1: number, r2: number): string;
    /**
     * Distinct displayed values of a filter column as JSON `FilterValueEntry[]`, unsorted,
     * cascading across other active column filters (as in Excel).
     *
     * Groups cells by `(StyleId, StringId)` / `(StyleId, f64::to_bits)` prior to SSF formatting
     * so scanning 200,000 rows with repeated status/category text formats each distinct value once.
     */
    column_values(sheet: number, col: number): string;
    /**
     * Computes Phase-1 pagination metrics, scale, paper dimensions, print area, and `rowBreaks` / `colBreaks`
     * in `< 10ms` with **0 bytes of cell JSON**, honoring both `AutoFilter` and `LocalFilterView` hidden rows.
     */
    compute_print_plan_json(sheet: number, override_json: string): string;
    /**
     * Conditional formats of a sheet as JSON `ConditionalFormat[]`, the one applied first at the
     * start. Formulas are written as in [`Self::data_validations`].
     */
    conditional_formats(sheet: number, row: number, col: number): string;
    /**
     * Converts numeric text cells (including locale thousands/decimal, accounting parentheses,
     * percent, and currency strings) in `[r1..=r2, c1..=c2]` into `CellValue::Number` (skipping
     * formulas). Atomic 1-step Undo + Collab.
     *
     * Returns JSON: `{"convertedCells": number}`.
     */
    convert_text_to_numbers(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
    /**
     * Keeps a copy of `range` for [`Self::paste`]. Pasting cut cells moves them.
     */
    copy_range(sheet: number, range: Uint32Array | number[], cut: boolean): void;
    /**
     * Counts non-empty cells (having a non-ghost value or a formula) inside `range` in `O(used ∩ range)`,
     * enabling the UI to check `count > 1` before showing the Excel Merge multi-value confirmation prompt.
     */
    count_non_empty_in_range(sheet: number, range: Uint32Array | number[]): number;
    /**
     * `[top, left, bottom, right]` of the filled block around a cell, as Ctrl+Shift+* selects it.
     */
    current_region(sheet: number, row: number, col: number): Uint32Array;
    /**
     * Validation rules of a sheet as JSON `DataValidation[]`. Their formulas are written for the
     * active cell `(row, col)` where it belongs to the rule, else for the first cell of the rule.
     */
    data_validations(sheet: number, row: number, col: number): string;
    /**
     * Defined names of the workbook as JSON `DefinedName[]`.
     */
    defined_names(): string;
    /**
     * Deletes `count` columns starting at visual index `at_col` on `sheet`.
     */
    delete_cols(sheet: number, at_col: number, count: number, now_ms: number): void;
    /**
     * Deletes a saved local filter view from `sheet` (automatically exiting it and restoring true
     * row visibility if it was currently active).
     */
    delete_local_filter_view(sheet: number, view_id: string): boolean;
    /**
     * Deletes several separate stretches of rows as one edit. `spans` holds the first and last visual
     * index of each, from top to bottom.
     */
    delete_row_spans(sheet: number, spans: Uint32Array | number[], now_ms: number): void;
    /**
     * Deletes `count` rows starting at visual index `at_row` on `sheet`, shrinking formula ranges
     * (or producing `#REF!` when entire referenced spans are deleted) and updating CRDT/Undo & spatials.
     */
    delete_rows(sheet: number, at_row: number, count: number, now_ms: number): void;
    /**
     * Deletes worksheet at 0-based `sheet` index (refusing to delete the last visible worksheet).
     */
    delete_sheet(sheet: number): boolean;
    /**
     * JSON `DataDescription` of a range: whether its first row reads as a header, and the title,
     * kind and colours of each column.
     */
    describe_data(sheet: number, range: Uint32Array | number[]): string;
    /**
     * Copies a sheet with everything on it, puts the copy after it and returns its index.
     */
    duplicate_sheet(sheet: number, now_ms: number): number;
    /**
     * Changes the groups of the given rows and columns: groups (0) or ungroups (1) them, clears their
     * levels (2), shows (3) or hides (4) the detail they belong to, opens (5) or shuts (6) the group
     * of `level` that starts there, or shows everything up to `level` (7). Returns whether anything
     * changed.
     */
    edit_outline(sheet: number, rows: Uint32Array | number[], cols: Uint32Array | number[], action: number, level: number, now_ms: number): boolean;
    end_edit_group(): void;
    /**
     * Makes at least `rows` × `cols` cells available for scrolling and editing. Blank rows and
     * columns added this way are not saved to the file.
     */
    ensure_grid(sheet: number, rows: number, cols: number): void;
    /**
     * JSON rows of what `formula`, typed in the language of the workbook, would give in the first cell
     * of `sheet`: at most `max_rows` of them. An error is `{"error":"#N/A"}`. Changes nothing.
     */
    evaluate(sheet: number, formula: string, max_rows: number): string;
    /**
     * Exits any active local filter view on `sheet` and restores the sheet's true row visibility.
     */
    exit_local_filter_view(sheet: number): boolean;
    /**
     * Exports the live workbook, formulas, and `xf0` default style as a flat little-endian
     * `RSWB\x01` binary bundle (`0` XML formatting and `0` DEFLATE compression in WASM32) so
     * native hosts can serialize `.xlsx` on a background thread.
     */
    export_rswb(): Uint8Array;
    /**
     * Returns the number of `<externalReference>` workbook links (`1..=N` valid `[n]` indices).
     */
    external_link_count(): number;
    /**
     * Excel Fill Down (`Ctrl+D`): copies the top row of `[r1..=r2, c1..=c2]` down into all
     * remaining rows (or, when a single row `r1 == r2 > 0` is selected, copies from `r1 - 1` into
     * `r1`), shifting relative formula references cleanly in one atomic Undo + Collab step.
     *
     * Returns the number of filled cells.
     */
    fill_down(sheet: number, r1: number, c1: number, r2: number, c2: number): number;
    /**
     * Last row a double-click on the fill handle of `range` fills: as far as the neighbouring
     * column, left before right, has data without a gap.
     */
    fill_down_end(sheet: number, range: Uint32Array | number[]): number;
    /**
     * Fills `target` from `source`: `copy` repeats the cells, `auto` continues their series as a drag
     * of the fill handle does, `inverted` as one with Ctrl held, `series` continues every value,
     * `formats` and `values` repeat only that part. Relative references shift.
     */
    fill_range(sheet: number, source: Uint32Array | number[], target: Uint32Array | number[], mode: string, now_ms: number): void;
    /**
     * Excel Fill Right (`Ctrl+R`): copies the leftmost column of `[r1..=r2, c1..=c2]` right into
     * all remaining columns (or, when a single column `c1 == c2 > 0` is selected, copies from
     * `c1 - 1` into `c1`), shifting relative formula references cleanly in one atomic Undo + Collab step.
     *
     * Returns the number of filled cells.
     */
    fill_right(sheet: number, r1: number, c1: number, r2: number, c2: number): number;
    /**
     * Continues from the first cell of every column of `range` (of every row when `along_rows`) by
     * `step` until `stop`, both given as typed. `kind`: `linear`, `growth`, `day`, `weekday`,
     * `month` or `year`. A single cell grows into as many cells as `stop` needs. Returns the range
     * filled.
     */
    fill_steps(sheet: number, range: Uint32Array | number[], along_rows: boolean, kind: string, step: string, stop: string, now_ms: number): Uint32Array;
    /**
     * Shows only the rows whose text in `col` is one of `allowed`; `None` removes the condition.
     */
    filter_column(sheet: number, col: number, allowed: string[] | null | undefined, now_ms: number): void;
    /**
     * Kind of value most cells of a filter column hold: `text`, `number` or `date`.
     */
    filter_column_kind(sheet: number, col: number): string;
    /**
     * Filter condition of a column as JSON `FilterCondition`, or `""` when it has none. Numbers and
     * dates are written as the user would type them.
     */
    filter_condition(sheet: number, col: number): string;
    /**
     * Cells whose displayed text contains `query`, as `[row, col, ...]`. Hidden rows and columns
     * are skipped.
     */
    find(sheet: number, query: string, match_case: boolean): Uint32Array;
    /**
     * Pure-Rust Flash Fill (`Ctrl+E`): locates adjacent source column(s) and 1+ example cells,
     * synthesizes a transformation program verified against all examples, and fills all remaining
     * contiguous rows inside a single atomic Undo + Collab edit group.
     *
     * Returns JSON:
     * `{"filled": number, "pattern": string, "appliedRange": {"startRow": number, "startCol": number, "endRow": number, "endCol": number} | null}`,
     * and after a fill also `"skipped"` (rows left as they were because they lack what the
     * pattern needs), `"uncertain"` (filled rows for which the examples also allow another
     * value) and `"checkRow"` (the first of these, or `null`).
     */
    flash_fill(sheet: number, start_row: number, start_col: number, end_row: number, end_col: number): string;
    /**
     * `value` in the number format of a cell, or nothing when the cell has none.
     */
    format_like(sheet: number, row: number, col: number, value: number): string;
    /**
     * `value` in an Excel number format, as a cell of this workbook would show it.
     */
    format_number(value: number, code: string): string;
    /**
     * `[top, left, bottom, right]` of the cells filled by the formula that fills this one, which stands
     * in the first of them. Empty when no formula does.
     */
    formula_area(sheet: number, row: number, col: number): Uint32Array;
     * `values` in the number format `code`.
     */
    format_values(code: string, values: Float64Array | number[]): string[];
    /**
     * Returns the formatted display string of cell `(sheet, row, col)` according to its Excel SSF
     * format and the active `NumberCulture` (`"vi-VN"` or `"en-US"`).
     */
    get_cell_display(sheet: number, row: number, col: number): string;
    /**
     * Returns the localized formula string (with leading `'='`) bound to `(sheet, row, col)`,
     * or `None` if the cell is not a formula anchor.
     */
    get_cell_formula(sheet: number, row: number, col: number): string | undefined;
    /**
     * Returns the active locale identifier (`"vi-VN"`, `"en-US"`, etc.).
     */
    get_locale(): string;
    /**
     * Inflates (if stored lazily deflated) and returns the raw bytes of embedded media `media_id`.
     */
    get_media_bytes(media_id: number): Uint8Array | undefined;
    /**
     * Returns the sniffed MIME type string for embedded media `media_id` (e.g. `"image/png"`).
     */
    get_media_mime(media_id: number): string | undefined;
    /**
     * Returns resolved drawings (pictures, shapes, connectors, chart placeholders) on `sheet`
     * as a JSON array matching `SheetDrawingItem[]` in `packages/core/src/backend.ts`.
     *
     * Anchors are resolved dynamically through `ViewportSpatialIndex` so custom row heights,
     * column widths, hidden rows/columns, and row/column insertions/deletions stay pixel-exact.
     */
    get_sheet_drawings_json(sheet: number): string;
    /**
     * Returns the persisted [`PageSetup`] of `sheet` (0-based index) as compact JSON.
     */
    get_sheet_page_setup_json(sheet: number): string;
    /**
     * Returns worksheet view flags as JSON: `{"showGridlines":bool,"showFormulas":bool}`.
     */
    get_sheet_view_flags(sheet: number): string;
    /**
     * Returns the active local timezone offset in minutes relative to UTC.
     */
    get_timezone_offset_minutes(): number;
    /**
     * Changes the input cell so that the formula cell shows `goal` and returns the new input.
     * Without a solution nothing changes. Cells are `[row, col]`.
     */
    goal_seek(sheet: number, formula: Uint32Array | number[], goal: number, input: Uint32Array | number[], now_ms: number): number | undefined;
    /**
     * Returns `true` if any loaded formula cell lacked a cached `<v>` value on load and has not
     * been evaluated yet.
     */
    has_uncached_formulas(): boolean;
    /**
     * Link of a cell as JSON `HyperlinkTarget`, or `""`: its own one, or that of `=HYPERLINK(…)`.
     */
    hyperlink_at(sheet: number, row: number, col: number): string;
    /**
     * Hyperlinks of a sheet as JSON `CellHyperlink[]`.
     */
    hyperlinks(sheet: number): string;
    /**
     * Inserts `count` columns before visual index `at_col` on `sheet`.
     */
    insert_cols(sheet: number, at_col: number, count: number, now_ms: number): void;
    /**
     * Inserts `count` rows before visual index `at_row` on `sheet`, shifting `StableId` formula
     * references, recording CRDT/Undo ops, recalculating affected formulas, and updating spatial indices.
     */
    insert_rows(sheet: number, at_row: number, count: number, now_ms: number): void;
    /**
     * Scans `[r1..=r2, c1..=c2]` for data cleanup opportunities without mutating the workbook.
     *
     * Returns JSON:
     * `{"duplicateRows": number, "whitespaceCells": number, "textNumberCells": number, "blankRows": number, "inconsistentCaseCols": number, "inconsistentCaseColIndices": number[], "scannedRows": number, "scannedCols": number}`.
     */
    inspect_cleanup_suggestions(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
    is_col_hidden(sheet: number, col: number): boolean;
    is_column_filtered(sheet: number, col: number): boolean;
    is_row_hidden(sheet: number, row: number): boolean;
    /**
     * Opens the workbook shared in a collaboration room. `delta` is everything the room holds (its
     * answer to an empty state vector) and `peer_id` is the id the server gave this user.
     */
    static join_room(locale_id: string, peer_id: number, delta: Uint8Array | number[], now_ms: number): WorkbookEngine;
    /**
     * Monotonic per-sheet layout geometry epoch incrementing ONLY when row heights, column widths,
     * row/column visibility (including AutoFilter & LocalFilterView), row/column count, merged
     * regions, `PageSetup`, or `used_visual_bounds` boundary change — remaining constant across
     * cell value/formula edits inside the already-used region.
     */
    layout_geometry_epoch(sheet: number): number;
    /**
     * Lists all local filter views saved on `sheet` as JSON:
     * `[{"id": string, "name": string, "active": bool, "criteriaCount": number, "hiddenCount": number}]`.
     */
    list_filter_views(sheet: number): string;
    /**
     * Loads an `.xlsx` (OPC ZIP `PK\x03\x04`), flat hydrated `RSWB\x01`, or `.csv`/`.tsv` byte buffer into a new `WorkbookEngine`.
     *
     * - Rejects payloads exceeding `128 MiB` (`[WASM_INPUT_TOO_LARGE]`) to prevent WASM OOM.
     * - Rejects legacy `.xls` (`OLE2` `D0 CF 11 E0 A1 B1 1A E1`) with `[WASM_LEGACY_XLS]` so
     *   `WasmBackendAdapter` routes legacy files to `@rspreadsheet/wasm-xls`.
     */
    static load_bytes(bytes: Uint8Array | number[], recalculate: boolean): WorkbookEngine;
    /**
     * Merges `range`. Returns `false` for a single cell or when it overlaps a merged range.
     */
    merge(sheet: number, range: Uint32Array | number[], now_ms: number): boolean;
    /**
     * Merged ranges as a flat array.
     */
    merges(sheet: number): Uint32Array;
    /**
     * Moves a sheet to position `to` among all sheets, hidden ones included.
     */
    move_sheet(sheet: number, to: number, now_ms: number): void;
    /**
     * Creates a new blank `WorkbookEngine` configured for `locale_id` (`"vi-VN"` or `"en-US"`).
     */
    constructor(locale_id: string);
    /**
     * Applies the conditional formats in the order of `ids`.
     */
    order_conditional_formats(sheet: number, ids: string[], now_ms: number): void;
    /**
     * Groups of the rows (`cols` false) or columns: whether summaries come first, then level, first
     * line, last line, summary line (`u32::MAX` for none) and whether it is shut for each.
     */
    outline(sheet: number, cols: boolean): Uint32Array;
    /**
     * Gives `target` the formatting of `source`, repeated as pasting would.
     */
    paint_format(source_sheet: number, source: Uint32Array | number[], sheet: number, target: Uint32Array | number[], now_ms: number): void;
    /**
     * Reads a number typed in the language of the workbook view.
     */
    parse_number(text: string): number | undefined;
    /**
     * Pastes the copied cells into the selection `target` and returns the range they fill, which is
     * empty when there are none. The block repeats when the selection is a multiple of it.
     *
     * `what`: `all`, `formulas`, `values`, `formats`, `comments`, `validation`, `widths`, `values-number-formats`
     * or `all-but-borders`. `operation`: `none`, `add`, `subtract`, `multiply` or `divide`.
     */
    paste(sheet: number, target: Uint32Array | number[], what: string, operation: string, skip_blanks: boolean, transpose: boolean, now_ms: number): Uint32Array;
    /**
     * Pastes cells that come from another program or workbook. `tsv` holds what would be typed into
     * them, `styles` one line per formatted cell as in [`Self::apply_styles`] and `merges` ranges,
     * both relative to the block. `origin` is the cell its formulas were written in.
     *
     * Any external workbook reference (`[n]Sheet!A1`) in `tsv` is rejected with
     * `[WASM_INVALID_EXTERNAL_LINK]` because no cached values were provided; use
     * [`Self::paste_cells_with_values`] to downgrade foreign external formulas to cached values.
     */
    paste_cells(sheet: number, target: Uint32Array | number[], origin: Uint32Array | number[], tsv: string, styles: string, merges: Uint32Array | number[], what: string, operation: string, skip_blanks: boolean, transpose: boolean, now_ms: number): Uint32Array;
    /**
     * Pastes cells copied or cut earlier from this same workbook (`isSameWorkbook === true`) when
     * the internal clipboard was already consumed (e.g. second `Ctrl+V` after `Ctrl+X` + `Ctrl+V`).
     *
     * Preserves valid external workbook references (`1..=external_link_count`) as live formulas
     * without downgrading or emitting a cross-workbook paste notice, while still rejecting
     * out-of-range `[0]` / `[>N]` or non-numeric `[Book.xlsx]` external links with
     * `[WASM_INVALID_EXTERNAL_LINK]`.
     */
    paste_cells_same_workbook(sheet: number, target: Uint32Array | number[], origin: Uint32Array | number[], tsv: string, styles: string, merges: Uint32Array | number[], what: string, operation: string, skip_blanks: boolean, transpose: boolean, now_ms: number): Uint32Array;
    /**
     * Pastes cells that come from another workbook along with a parallel `values_tsv` of their
     * cached display values. Any formula in `tsv` referencing an external workbook (`[n]...`) is
     * downgraded to its cached value from `values_tsv` instead of silently pointing to this
     * workbook's `[n]` link, recording a notice retrievable via [`Self::take_last_paste_notice_json`].
     */
    paste_cells_with_values(sheet: number, target: Uint32Array | number[], origin: Uint32Array | number[], tsv: string, values_tsv: string, styles: string, merges: Uint32Array | number[], what: string, operation: string, skip_blanks: boolean, transpose: boolean, now_ms: number): Uint32Array;
    /**
     * Moves and resizes a drawing to `[x, y, w, h]` in sheet pixels, or deletes it without them.
     * The members of a group go together.
     */
    place_drawing(sheet: number, id: number, rect: Float64Array | number[], now_ms: number): void;
    /**
     * Shows a new column width while the user is still dragging, without recording an edit.
     */
    preview_col_width(sheet: number, col: number, px: number): void;
    /**
     * Shows a new row height while the user is still dragging, without recording an edit.
     */
    preview_row_height(sheet: number, row: number, px: number): void;
    /**
     * Deterministically shuffles the rows of `[r1..=r2, c1..=c2]` using Fisher-Yates seeded by
     * `seed`, keeping each row's cell values, shifted formulas, styles, comments, and hyperlinks
     * intact. Atomic 1-step Undo + Collab.
     *
     * Returns JSON: `{"shuffledRows": number}`.
     */
    randomize_range(sheet: number, r1: number, c1: number, r2: number, c2: number, seed: number): string;
    /**
     * JSON array of `CellSnapshot`s for the cells of a range that hold data or formatting.
     *
     * Bounded to `MAX_RANGE_SNAPSHOT_CELLS` (`65,536`) and `MAX_RANGE_SNAPSHOT_BYTES` (`16 MiB`)
     * so accidental whole-sheet calls on huge workbooks never OOM-trap the 32-bit WASM heap.
     */
    range_snapshot(sheet: number, range: Uint32Array | number[]): string;
    /**
     * Tests the rows again after their cells have changed.
     */
    reapply_filter(sheet: number, now_ms: number): void;
    /**
     * Forces a full recalculation of all registered formulas in the workbook and returns the
     * number of evaluated formula cells.
     */
    recalculate(): number;
    /**
     * Re-applies the latest undone local transaction, restoring values & formulas and recalculating the DAG.
     */
    redo(now_ms: number): boolean;
    /**
     * Makes `name` callable from formulas. `callback(args, sheet_index, row, col)` receives each
     * argument as a scalar or a 2D array and returns a scalar, a 2D array or `{ error: "#N/A" }`.
     */
    register_function(name: string, callback: Function): void;
    /**
     * Removes completely blank rows within `[r1..=r2, c1..=c2]` by shifting remaining non-blank
     * rows up cleanly (preserving values, shifted formulas, styles, comments, hyperlinks).
     * Atomic 1-step Undo + Collab.
     *
     * Returns JSON: `{"removedRows": number}`.
     */
    remove_blank_rows(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
    remove_conditional_format(sheet: number, id: string, now_ms: number): void;
    /**
     * Removes the rows of `range` whose displayed values in `cols` repeat an earlier row, moves the
     * rest up and returns how many were removed.
     */
    remove_duplicates(sheet: number, range: Uint32Array | number[], cols: Uint32Array | number[], now_ms: number): number;
    /**
     * Renames worksheet at 0-based `sheet` index after validating Excel's 31-char & uniqueness rules.
     */
    rename_sheet(sheet: number, new_name: string): void;
    /**
     * Returns the raw WASM linear-memory pointer to the most recently encoded `RSF1` frame buffer.
     */
    render_buffer_ptr(): number;
    /**
     * Renders only the requested 1-based page range `start_page..=end_page` directly from Rust into
     * standalone Light-Paper (`#FFFFFF` paper, `#22252A` ink) vector HTML/SVG.
     */
    render_print_pages_html(sheet: number, start_page: number, end_page: number, title: string, override_json: string): string;
    /**
     * Encodes a zero-copy Little-Endian `RSF1` v1 viewport render command buffer for `sheet`
     * and returns the encoded byte length (read via `render_buffer_ptr()` in WASM linear memory).
     */
    render_viewport(sheet: number, scroll_x: number, scroll_y: number, vw: number, vh: number, dpr: number): number;
    /**
     * Replaces `query` in the given `[row, col, ...]` cells and returns how many changed. Formula
     * cells are left alone.
     */
    replace(sheet: number, cells: Uint32Array | number[], query: string, replacement: string, match_case: boolean, now_ms: number): number;
    /**
     * Row under the content coordinate `y`.
     */
    row_at(sheet: number, y: number): number;
    row_height_px(sheet: number, row: number): number;
    row_offset_px(sheet: number, row: number): number;
    /**
     * Serializes worksheet `sheet_idx` to RFC 4180 CSV/TSV bytes (`delimiter`, optional `utf8_bom`).
     */
    save_csv(sheet_idx: number, delimiter: number, utf8_bom: boolean): Uint8Array;
    /**
     * Saves a local per-viewer filter view on `sheet` WITHOUT emitting any CRDT operation.
     *
     * When `criteria_json` is empty (`""`), snapshots the current sheet's `AutoFilter` criteria
     * (if present); `"[]"` explicitly saves an unfiltered view. Returns the created view JSON.
     */
    save_local_filter_view(sheet: number, name: string, r1: number, c1: number, r2: number, c2: number, criteria_json: string): string;
    /**
     * Serializes the workbook to OpenXML `.xlsx`, preserving 100% Unknown Parts,
     * `_xlfn.`/`_xlws.`/`_xlpm.` prefixes, and `xl/metadata.xml` (`XLDAPR`) dynamic arrays.
     */
    save_xlsx(): Uint8Array;
    /**
     * Sets the sheet that is open when the saved file is opened.
     */
    set_active_sheet(sheet: number): void;
    /**
     * Turns the filter on for `range` (first row is the header), or off when `range` is empty.
     */
    set_auto_filter(sheet: number, range: Uint32Array | number[], now_ms: number): void;
    /**
     * Gives rows or columns the same size.
     */
    set_axis_size(sheet: number, cols: boolean, spans: Uint32Array | number[], px: number, now_ms: number): void;
    /**
     * Tags every drawn cell with its row and column, needed by cell decorator plugins.
     */
    set_cell_coord_tags(enabled: boolean): void;
    /**
     * Parses and commits user input (`=...` formula, `NumberCulture` number/percent, boolean,
     * error literal, or leading-zero-preserving text) into `(sheet, row, col)`, records CRDT/Undo,
     * and incrementally recalculates the dirty DAG subgraph.
     */
    set_cell_input(sheet: number, row: number, col: number, input: string, now_ms: number): void;
    /**
     * Makes the chart of the drawing `id` read `xml`, or puts a new one at `[x, y, w, h]` in sheet
     * pixels when there is no such drawing. Returns the id of the drawing.
     */
    set_chart(sheet: number, id: number, rect: Float64Array | number[], xml: string, now_ms: number): number;
    /**
     * Seeds the physical Unix epoch clock (in milliseconds) used by `NOW()`, `TODAY()`, and
     * `TimePeriod` conditional formatting rules, recalculating any live/uncached volatile
     * formulas while preserving file-cached `<v>` values loaded with `recalculate == false`.
     */
    set_clock_unix_ms(now_ms: number): void;
    set_col_width(sheet: number, col: number, px: number, now_ms: number): void;
    /**
     * Reassigns this engine's CRDT `peer_id` (e.g. upon receiving `SERVER_WELCOME` from `rspreadsheet-server`)
     * while preserving all current workbook & CRDT state.
     */
    set_collab_peer_id(peer_id: number): void;
    /**
     * Sets the note on a cell; `None` or blank text removes it. `author` signs a new note, a changed
     * one keeps its author.
     */
    set_comment(sheet: number, row: number, col: number, text: string | null | undefined, author: string | null | undefined, now_ms: number): void;
    /**
     * Replaces the conditional format `id`, or adds one above the others when `id` is empty, and
     * returns its id. Formulas are written for the cell `(row, col)`.
     */
    set_conditional_format(sheet: number, id: string, ranges: Uint32Array | number[], fields: string[], row: number, col: number, now_ms: number): string;
    /**
     * Gives `ranges` the validation rule in `fields`, in place of what they had; no fields removes
     * theirs. Formulas are written for the cell `(row, col)`.
     */
    set_data_validation(sheet: number, ranges: Uint32Array | number[], fields: string[], row: number, col: number, now_ms: number): void;
    /**
     * Gives `name` the formula `formula` in the whole workbook, or only on `sheet`. An empty
     * formula removes the name.
     */
    set_defined_name(sheet: number | null | undefined, name: string, formula: string, comment: string, now_ms: number): void;
    /**
     * Filters a column by cell fill colour (`cell_color = true`) or font colour
     * (`cell_color = false`). Pass `color = None` (or `""`) to match cells with no fill /
     * automatic font colour; otherwise pass a hex colour (`"#RRGGBB"` or `"#AARRGGBB"`).
     */
    set_filter_color(sheet: number, col: number, cell_color: boolean, color: string | null | undefined, now_ms: number): void;
    /**
     * Shows only the rows that meet `rules`, each written as `operator<TAB>value`; `any` joins two
     * comparisons with "or".
     */
    set_filter_condition(sheet: number, col: number, rules: string[], any: boolean, now_ms: number): void;
    /**
     * Shows only the cells with icon number `icon` of the icon set called `set`, or with no icon.
     */
    set_filter_icon(sheet: number, col: number, set: string, icon: number | null | undefined, now_ms: number): void;
    /**
     * Highlights search results given as `[row, col, ...]`; `current` is the index of the active one.
     */
    set_find_matches(cells: Uint32Array | number[], current: number): void;
    set_freeze(sheet: number, rows: number, cols: number, now_ms: number): void;
    /**
     * Hides or shows rows (`cols` false) or columns. Rows a filter leaves out stay hidden. Showing
     * lines of which none is hidden shows the hidden ones next to them.
     */
    set_hidden(sheet: number, cols: boolean, spans: Uint32Array | number[], hidden: boolean, now_ms: number): void;
    /**
     * Links a cell to `target`, `location` or both; no fields removes its link.
     */
    set_hyperlink(sheet: number, row: number, col: number, fields: string[], now_ms: number): void;
    /**
     * Switches the active `NumberCulture` (`"vi-VN"` or `"en-US"`) for number input, SSF display,
     * and formula formatting.
     */
    set_locale(locale_id: string): void;
    /**
     * Sets the other users' cursors. `meta` holds `[peer_id, color_slot, sheet_id, top, left,
     * bottom, right]` per user, in the same order as `names`.
     */
    set_peers(meta: Uint32Array | number[], names: string[]): void;
    set_row_height(sheet: number, row: number, px: number, now_ms: number): void;
    /**
     * Sets what the selection overlay draws: `active` is `[]` or `[row, col]`, `primary` and `copy`
     * are `[]` or one range, `extras` holds any number of ranges.
     */
    set_selection(active: Uint32Array | number[], primary: Uint32Array | number[], extras: Uint32Array | number[], copy: Uint32Array | number[], is_cut: boolean): void;
    /**
     * Hides or shows a sheet. The last visible sheet cannot be hidden.
     */
    set_sheet_hidden(sheet: number, hidden: boolean, now_ms: number): void;
    /**
     * Patches and persists `sheet`'s [`PageSetup`] (with full Undo/Redo, CRDT sync, and `.xlsx` / `RSWB` persistence).
     */
    set_sheet_page_setup_json(sheet: number, json: string, now_ms: number): void;
    /**
     * Toggles Excel Show Formulas mode (`Ctrl+\``) on `sheet` (persisted in `.xlsx`, local-only in CRDT).
     */
    set_sheet_show_formulas(sheet: number, show: boolean): boolean;
    /**
     * Toggles ambient gridlines visibility on `sheet` (persisted in `.xlsx`, local-only in CRDT).
     */
    set_sheet_show_gridlines(sheet: number, show: boolean): boolean;
    /**
     * Sets the tab colour (`0xAARRGGBB`); `None` removes it.
     */
    set_sheet_tab_color(sheet: number, argb: number | null | undefined, now_ms: number): void;
    /**
     * Switches between the spreadsheet (`false`) and table (`true`) look.
     */
    set_table_mode(table_mode: boolean): void;
    /**
     * Updates active Light/Dark theme colors (`0xAARRGGBB`) and rebuilds the WCAG 4.5:1 `CellInkMap`.
     */
    set_theme_tokens(dark_mode: boolean, cell_back: number, cell_text: number, grid_line: number): void;
    /**
     * Configures the local timezone offset in minutes relative to UTC (positive east of UTC,
     * matching JS `-new Date().getTimezoneOffset()`, e.g. `+420` for UTC+7, `-300` for EST,
     * `-240` for EDT; clamped to `-720..=840`).
     *
     * Invalidates volatile conditional formatting caches (`TimePeriod`), and if any live
     * (non-file-cached) volatile formulas (`NOW()`, `TODAY()`) exist, recalculates them
     * immediately so displayed results reflect the new timezone.
     */
    set_timezone_offset_minutes(offset_minutes: number): void;
    /**
     * Number of worksheets currently in the workbook.
     */
    sheet_count(): number;
    /**
     * `1` for each worksheet hidden in the file, in tab order.
     */
    sheet_hidden_flags(): Uint8Array;
    /**
     * Stable worksheet identifiers in tab order. Unlike the index, they are the same for every
     * user editing the workbook together.
     */
    sheet_ids(): Uint16Array;
    /**
     * `[rows, cols, default_row_px, default_col_px, row_header_px, col_header_px, frozen_rows,
     * frozen_cols, frozen_width_px, frozen_height_px, total_width_px, total_height_px]`.
     */
    sheet_metrics(sheet: number): Float64Array;
    /**
     * Name of worksheet at 0-based `sheet` index (`None` if out of range).
     */
    sheet_name(sheet: number): string | undefined;
    /**
     * Ordered list of worksheet names currently in the workbook.
     */
    sheet_names(): string[];
    /**
     * Tab colors (`0xAARRGGBB`, `0` when unset) in tab order.
     */
    sheet_tab_colors(): Uint32Array;
    /**
     * Sorts the rows of `range`, which has no header row. `levels` holds `column, by, descending,
     * colour` per level, where `by` is 0 for values, 1 for the cell colour and 2 for the font colour,
     * and colour is `RRGGBB` plus one, or 0 for cells without one. `ranks` is the position of each
     * text of [`Self::sort_texts`] for the columns compared by value.
     */
    sort_range(sheet: number, range: Uint32Array | number[], levels: Uint32Array | number[], ranks: Uint32Array | number[], now_ms: number): void;
    /**
     * Distinct texts in the given columns of `range`. The host puts them in the order of the user's
     * language and passes their positions to [`Self::sort_range`].
     */
    sort_texts(sheet: number, range: Uint32Array | number[], cols: Uint32Array | number[]): string[];
    /**
     * JSON `SplitPreview` of splitting the column `source`: its first `limit` rows, the number of
     * columns, and how many filled cells the result would replace.
     */
    split_preview(sheet: number, source: Uint32Array | number[], delimiters: string, merge: boolean, quote: string | null | undefined, breaks: Uint32Array | number[] | null | undefined, formats: string[], target: Uint32Array | number[], limit: number): string;
    /**
     * Splits the texts of the column `source` into columns starting at `target` (`[row, col]`).
     * `breaks` selects fixed width. `formats` holds `general`, `text`, `dmy`, `mdy`, `ymd` or `skip`
     * per column.
     */
    split_text(sheet: number, source: Uint32Array | number[], delimiters: string, merge: boolean, quote: string | null | undefined, breaks: Uint32Array | number[] | null | undefined, formats: string[], target: Uint32Array | number[], now_ms: number): void;
    /**
     * Returns the number of formula cells currently flagged as showing outdated/stale cached values
     * (missing external workbook cache entries, unparseable/verbatim formulas, or downstream formulas
     * depending on them).
     */
    stale_external_formula_count(): number;
    /**
     * Total number of built-in Excel & Excel 365 functions supported by `rspreadsheet-calc` (`506`).
     */
    static supported_function_count(): number;
    /**
     * JSON array of the tables of the workbook that have a title row. Their range is without totals.
     */
    tables(): string;
    /**
     * Returns and clears the latest cross-workbook paste notice JSON (`""` if none, or
     * `{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":N}`).
     */
    take_last_paste_notice_json(): string;
    /**
     * Trims leading/trailing whitespace and collapses internal horizontal spaces on text cells
     * in `[r1..=r2, c1..=c2]` (skipping formulas & non-text cells). Atomic 1-step Undo + Collab.
     *
     * Returns JSON: `{"trimmedCells": number}`.
     */
    trim_whitespace(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
    /**
     * Reverts the latest local transaction (preserving newer collaborator edits in CRDT mode),
     * restoring cell values & formulas and recalculating the DAG.
     */
    undo(now_ms: number): boolean;
    /**
     * Position in the undo history: an edit that can be undone moves it up, an undo down.
     */
    undo_depth(): number;
    /**
     * Splits every merged range touching `range`. Returns `false` when there is none.
     */
    unmerge(sheet: number, range: Uint32Array | number[], now_ms: number): boolean;
    /**
     * Returns a JSON summary of unsupported `.xlsx` content detected when this workbook was
     * opened (`<controls>`, `<oleObjects>`) plus any unparseable formulas whose references could
     * not be shifted after structural edits (`unshiftedFormulaCount`, `unshiftedFormulaSheets`).
     */
    unsupported_content_json(): string;
    /**
     * `[top, left, bottom, right]` of the cells holding data or formatting, `[]` on a blank sheet.
     */
    used_bounds(sheet: number): Uint32Array;
    /**
     * JSON `ValidationAlert` of the rule that `input`, typed into a cell, would break.
     */
    validate_input(sheet: number, row: number, col: number, input: string): string | undefined;
    /**
     * Entries of the dropdown of a cell as JSON `ValidationListItem[]`, `None` when it has none.
     */
    validation_list(sheet: number, row: number, col: number): string | undefined;
    /**
     * Batched visible row & column header layout in a single WASM call (reduces ~158 per-axis
     * FFI calls during scroll frames down to 1, computing `prefix_sum` once per axis and walking
     * sequentially while skipping hidden axes).
     *
     * Returns `[frozen_col_count, scroll_col_count, frozen_row_count, scroll_row_count,
     * ...triples(index, offset_px, size_px)]` in order:
     * frozen cols, visible scroll cols, frozen rows, visible scroll rows.
     */
    visible_axis_layout(sheet: number, scroll_x: number, scroll_y: number, viewport_w: number, viewport_h: number): Float64Array;
}

/**
 * Incremental, resumable `.xlsx`/`.csv`/`RSWB` load session exported to WebAssembly so browser
 * and Desktop UI threads can stream input in bounded chunks (`0` `160 MiB` double-buffering!),
 * step parsing in ~16–24 ms slices, report exact byte progress, and remain 100% interactive.
 */
export class WorkbookLoadSession {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Pre-allocates a single contiguous WASM buffer of `expected_bytes` so callers can stream
     * `2–4 MiB` slices via [`Self::push_chunk`] + [`Self::finish_chunks`] without ever holding
     * two full-file copies simultaneously in WASM32 linear memory.
     */
    static begin_chunked(expected_bytes: number, recalculate: boolean): WorkbookLoadSession;
    /**
     * Consumes the completed session and returns the ready [`WorkbookEngine`].
     */
    finish(): WorkbookEngine;
    /**
     * Finalizes chunk ingestion without cloning the accumulated buffer and transitions the
     * session into `RSWB`, `.xlsx`, or `.csv` decoding.
     */
    finish_chunks(): void;
    /**
     * Current loading phase (`"sharedStrings"`, `"worksheets"`, `"finalizing"`, or `"done"`).
     */
    phase(): string;
    /**
     * Streamed uncompressed bytes processed so far.
     */
    processed_bytes(): number;
    /**
     * Normalized progress ratio in `[0.0, 1.0]`.
     */
    progress(): number;
    /**
     * Appends a slice (`<= MAX_WASM_INPUT_BYTES` total) into a chunked load session.
     */
    push_chunk(chunk: Uint8Array | number[]): void;
    /**
     * Validates headers and initializes an incremental load session for `bytes`.
     */
    static start(bytes: Uint8Array | number[], recalculate: boolean): WorkbookLoadSession;
    /**
     * Processes up to `max_items` shared strings or worksheet rows, returning `true` when ready
     * for [`Self::finish`].
     */
    step(max_items: number): boolean;
    /**
     * Total streamed uncompressed bytes declared in the archive.
     */
    total_bytes(): number;
}

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly __wbg_workbookengine_free: (a: number, b: number) => void;
    readonly __wbg_workbookloadsession_free: (a: number, b: number) => void;
    readonly workbookengine_active_sheet: (a: number) => number;
    readonly workbookengine_add_sheet: (a: number, b: number, c: number) => number;
    readonly workbookengine_add_subtotals: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number) => [number, number];
    readonly workbookengine_aggregates: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_apply_batch_tsv: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_apply_local_filter_view: (a: number, b: number, c: number, d: number) => number;
    readonly workbookengine_apply_styles: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_auto_filter_range: (a: number, b: number) => [number, number];
    readonly workbookengine_auto_fit: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_auto_fit_col: (a: number, b: number, c: number, d: number) => [number, number, number];
    readonly workbookengine_begin_edit_group: (a: number) => void;
    readonly workbookengine_cell_snapshot: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_change_case: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number];
    readonly workbookengine_chart_json: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_chart_values: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_check_insert: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_clear_conditional_formats: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_clear_filters: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_clear_formats: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_clear_range: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_clear_unsupported_content: (a: number) => void;
    readonly workbookengine_col_at: (a: number, b: number, c: number) => number;
    readonly workbookengine_col_offset_px: (a: number, b: number, c: number) => number;
    readonly workbookengine_col_width_px: (a: number, b: number, c: number) => number;
    readonly workbookengine_collab_export_delta: (a: number, b: number, c: number) => [number, number, number, number];
    readonly workbookengine_collab_export_deltas: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly workbookengine_collab_import_delta: (a: number, b: number, c: number, d: number) => [number, number, number];
    readonly workbookengine_collab_peer_id: (a: number) => number;
    readonly workbookengine_collab_state_vector: (a: number) => [number, number];
    readonly workbookengine_column_colors: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_column_icons: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_column_sort_order: (a: number, b: number, c: number) => number;
    readonly workbookengine_column_stats: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_column_values: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_compute_print_plan_json: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_conditional_formats: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_convert_text_to_numbers: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_copy_range: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_count_non_empty_in_range: (a: number, b: number, c: number, d: number) => number;
    readonly workbookengine_current_region: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_data_validations: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_defined_names: (a: number) => [number, number];
    readonly workbookengine_delete_cols: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_delete_local_filter_view: (a: number, b: number, c: number, d: number) => number;
    readonly workbookengine_delete_row_spans: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_delete_rows: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_delete_sheet: (a: number, b: number) => number;
    readonly workbookengine_describe_data: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_duplicate_sheet: (a: number, b: number, c: number) => [number, number, number];
    readonly workbookengine_edit_outline: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number, number];
    readonly workbookengine_end_edit_group: (a: number) => void;
    readonly workbookengine_ensure_grid: (a: number, b: number, c: number, d: number) => void;
    readonly workbookengine_evaluate: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly workbookengine_exit_local_filter_view: (a: number, b: number) => number;
    readonly workbookengine_export_rswb: (a: number) => [number, number];
    readonly workbookengine_external_link_count: (a: number) => number;
    readonly workbookengine_fill_down: (a: number, b: number, c: number, d: number, e: number, f: number) => number;
    readonly workbookengine_fill_down_end: (a: number, b: number, c: number, d: number) => number;
    readonly workbookengine_fill_range: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number];
    readonly workbookengine_fill_right: (a: number, b: number, c: number, d: number, e: number, f: number) => number;
    readonly workbookengine_fill_steps: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number) => [number, number, number, number];
    readonly workbookengine_filter_column: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_filter_column_kind: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_filter_condition: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_find: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_flash_fill: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_format_like: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_format_number: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_formula_area: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_format_values: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_get_cell_display: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_get_cell_formula: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_get_locale: (a: number) => [number, number];
    readonly workbookengine_get_media_bytes: (a: number, b: number) => [number, number];
    readonly workbookengine_get_media_mime: (a: number, b: number) => [number, number];
    readonly workbookengine_get_sheet_drawings_json: (a: number, b: number) => [number, number];
    readonly workbookengine_get_sheet_page_setup_json: (a: number, b: number) => [number, number];
    readonly workbookengine_get_sheet_view_flags: (a: number, b: number) => [number, number];
    readonly workbookengine_get_timezone_offset_minutes: (a: number) => number;
    readonly workbookengine_goal_seek: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number, number];
    readonly workbookengine_has_uncached_formulas: (a: number) => number;
    readonly workbookengine_hyperlink_at: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_hyperlinks: (a: number, b: number) => [number, number];
    readonly workbookengine_insert_cols: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_insert_rows: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_inspect_cleanup_suggestions: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_is_col_hidden: (a: number, b: number, c: number) => number;
    readonly workbookengine_is_column_filtered: (a: number, b: number, c: number) => number;
    readonly workbookengine_is_row_hidden: (a: number, b: number, c: number) => number;
    readonly workbookengine_join_room: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number];
    readonly workbookengine_layout_geometry_epoch: (a: number, b: number) => number;
    readonly workbookengine_list_filter_views: (a: number, b: number) => [number, number];
    readonly workbookengine_load_bytes: (a: number, b: number, c: number) => [number, number, number];
    readonly workbookengine_merge: (a: number, b: number, c: number, d: number, e: number) => [number, number, number];
    readonly workbookengine_merges: (a: number, b: number) => [number, number];
    readonly workbookengine_move_sheet: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_new: (a: number, b: number) => number;
    readonly workbookengine_order_conditional_formats: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_outline: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_paint_format: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number];
    readonly workbookengine_parse_number: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_paste: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number) => [number, number, number, number];
    readonly workbookengine_paste_cells: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number, p: number, q: number, r: number, s: number) => [number, number, number, number];
    readonly workbookengine_paste_cells_same_workbook: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number, p: number, q: number, r: number, s: number) => [number, number, number, number];
    readonly workbookengine_paste_cells_with_values: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number, p: number, q: number, r: number, s: number, t: number, u: number) => [number, number, number, number];
    readonly workbookengine_place_drawing: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_preview_col_width: (a: number, b: number, c: number, d: number) => void;
    readonly workbookengine_preview_row_height: (a: number, b: number, c: number, d: number) => void;
    readonly workbookengine_randomize_range: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_range_snapshot: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_reapply_filter: (a: number, b: number, c: number) => [number, number];
    readonly workbookengine_recalculate: (a: number) => number;
    readonly workbookengine_redo: (a: number, b: number) => number;
    readonly workbookengine_register_function: (a: number, b: number, c: number, d: any) => void;
    readonly workbookengine_remove_blank_rows: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_remove_conditional_format: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_remove_duplicates: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly workbookengine_rename_sheet: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_render_buffer_ptr: (a: number) => number;
    readonly workbookengine_render_print_pages_html: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number];
    readonly workbookengine_render_viewport: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => number;
    readonly workbookengine_replace: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number) => [number, number, number];
    readonly workbookengine_row_at: (a: number, b: number, c: number) => number;
    readonly workbookengine_row_height_px: (a: number, b: number, c: number) => number;
    readonly workbookengine_row_offset_px: (a: number, b: number, c: number) => number;
    readonly workbookengine_save_csv: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_save_local_filter_view: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number) => [number, number];
    readonly workbookengine_save_xlsx: (a: number) => [number, number, number, number];
    readonly workbookengine_set_active_sheet: (a: number, b: number) => void;
    readonly workbookengine_set_auto_filter: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_set_axis_size: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_cell_coord_tags: (a: number, b: number) => void;
    readonly workbookengine_set_cell_input: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_chart: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number];
    readonly workbookengine_set_clock_unix_ms: (a: number, b: number) => void;
    readonly workbookengine_set_col_width: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_set_collab_peer_id: (a: number, b: number) => void;
    readonly workbookengine_set_comment: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number];
    readonly workbookengine_set_conditional_format: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number) => [number, number, number, number];
    readonly workbookengine_set_data_validation: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number];
    readonly workbookengine_set_defined_name: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number];
    readonly workbookengine_set_filter_color: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_filter_condition: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_filter_icon: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_find_matches: (a: number, b: number, c: number, d: number) => void;
    readonly workbookengine_set_freeze: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_set_hidden: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_hyperlink: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number];
    readonly workbookengine_set_locale: (a: number, b: number, c: number) => void;
    readonly workbookengine_set_peers: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_set_row_height: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_set_selection: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number) => void;
    readonly workbookengine_set_sheet_hidden: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_set_sheet_page_setup_json: (a: number, b: number, c: number, d: number, e: number) => [number, number];
    readonly workbookengine_set_sheet_show_formulas: (a: number, b: number, c: number) => number;
    readonly workbookengine_set_sheet_show_gridlines: (a: number, b: number, c: number) => number;
    readonly workbookengine_set_sheet_tab_color: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_set_table_mode: (a: number, b: number) => void;
    readonly workbookengine_set_theme_tokens: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly workbookengine_set_timezone_offset_minutes: (a: number, b: number) => void;
    readonly workbookengine_sheet_count: (a: number) => number;
    readonly workbookengine_sheet_hidden_flags: (a: number) => [number, number];
    readonly workbookengine_sheet_ids: (a: number) => [number, number];
    readonly workbookengine_sheet_metrics: (a: number, b: number) => [number, number];
    readonly workbookengine_sheet_name: (a: number, b: number) => [number, number];
    readonly workbookengine_sheet_names: (a: number) => [number, number];
    readonly workbookengine_sheet_tab_colors: (a: number) => [number, number];
    readonly workbookengine_sort_range: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number) => [number, number];
    readonly workbookengine_sort_texts: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_split_preview: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number) => [number, number];
    readonly workbookengine_split_text: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number) => [number, number];
    readonly workbookengine_stale_external_formula_count: (a: number) => number;
    readonly workbookengine_supported_function_count: () => number;
    readonly workbookengine_tables: (a: number) => [number, number];
    readonly workbookengine_take_last_paste_notice_json: (a: number) => [number, number];
    readonly workbookengine_trim_whitespace: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_undo: (a: number, b: number) => number;
    readonly workbookengine_undo_depth: (a: number) => number;
    readonly workbookengine_unmerge: (a: number, b: number, c: number, d: number, e: number) => [number, number, number];
    readonly workbookengine_unsupported_content_json: (a: number) => [number, number];
    readonly workbookengine_used_bounds: (a: number, b: number) => [number, number];
    readonly workbookengine_validate_input: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookengine_validation_list: (a: number, b: number, c: number, d: number) => [number, number];
    readonly workbookengine_visible_axis_layout: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number];
    readonly workbookloadsession_begin_chunked: (a: number, b: number) => [number, number, number];
    readonly workbookloadsession_finish: (a: number) => [number, number, number];
    readonly workbookloadsession_finish_chunks: (a: number) => [number, number];
    readonly workbookloadsession_phase: (a: number) => [number, number];
    readonly workbookloadsession_processed_bytes: (a: number) => number;
    readonly workbookloadsession_progress: (a: number) => number;
    readonly workbookloadsession_push_chunk: (a: number, b: number, c: number) => [number, number];
    readonly workbookloadsession_start: (a: number, b: number, c: number) => [number, number, number];
    readonly workbookloadsession_step: (a: number, b: number) => [number, number, number];
    readonly workbookloadsession_total_bytes: (a: number) => number;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_exn_store: (a: number) => void;
    readonly __externref_table_alloc: () => number;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __externref_drop_slice: (a: number, b: number) => void;
    readonly __externref_table_dealloc: (a: number) => void;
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
