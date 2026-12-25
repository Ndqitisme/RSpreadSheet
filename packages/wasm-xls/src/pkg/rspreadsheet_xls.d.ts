export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
  readonly memory: WebAssembly.Memory;
}

export function convert_xls_to_xlsx(ole2_bytes: Uint8Array): Uint8Array;
export function decode_xls_sheets_tsv_json(ole2_bytes: Uint8Array): string;
export function is_ole2_xls_bytes(bytes: Uint8Array): boolean;
export default function init(
  module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>,
): Promise<InitOutput>;
