export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
  readonly memory: WebAssembly.Memory;
}

export class WorkbookEngine {
  constructor(locale_id: string);
  static load_bytes(bytes: Uint8Array, recalculate: boolean): WorkbookEngine;
  static supported_function_count(): number;

  save_xlsx(): Uint8Array;
  save_csv(sheet_idx: number, delimiter: number, utf8_bom: boolean): Uint8Array;
  set_cell_input(sheet: number, row: number, col: number, input: string, now_ms: number): void;
  apply_batch_tsv(
    sheet: number,
    start_row: number,
    start_col: number,
    tsv: string,
    now_ms: number,
  ): void;
  insert_rows(sheet: number, at_row: number, count: number, now_ms: number): void;
  delete_rows(sheet: number, at_row: number, count: number, now_ms: number): void;
  insert_cols(sheet: number, at_col: number, count: number, now_ms: number): void;
  delete_cols(sheet: number, at_col: number, count: number, now_ms: number): void;
  set_theme_tokens(
    dark_mode: boolean,
    cell_back: number,
    cell_text: number,
    grid_line: number,
  ): void;
  render_viewport(
    sheet: number,
    scroll_x: number,
    scroll_y: number,
    vw: number,
    vh: number,
    dpr: number,
  ): number;
  render_buffer_ptr(): number;
  undo(now_ms: number): boolean;
  redo(now_ms: number): boolean;
  sheet_names(): string[];
  sheet_count(): number;
  sheet_name(sheet: number): string | undefined;
  add_sheet(name?: string | null): number;
  rename_sheet(sheet: number, new_name: string): void;
  delete_sheet(sheet: number): boolean;
  collab_state_vector(): Uint8Array;
  collab_export_delta(remote_sv: Uint8Array): Uint8Array;
  collab_import_delta(delta: Uint8Array, now_ms: number): number;
  collab_peer_id(): number;
  set_collab_peer_id(peer_id: number): void;
  get_cell_display(sheet: number, row: number, col: number): string;
  get_cell_formula(sheet: number, row: number, col: number): string | undefined;
  set_locale(locale_id: string): void;
  get_locale(): string;
  recalculate(): number;
  free(): void;
}

export function initSync(module: { module: BufferSource | WebAssembly.Module } | BufferSource | WebAssembly.Module): InitOutput;

export default function init(
  module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>,
): Promise<InitOutput>;
