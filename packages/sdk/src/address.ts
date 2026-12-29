import type { CellAddress, RangeAddress, Rect } from './types.js';

export const EXCEL_MAX_ROWS = 1_048_576;
export const EXCEL_MAX_COLS = 16_384;

const SIMPLE_SHEET_RE = /^[A-Za-z_][A-Za-z0-9_]*$/;
const A1_TOKEN_RE = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/;

// hygiene-ignore: HYG-DUP-FUNC -- gói SDK dữ liệu thuần độc lập không kéo gói giao diện DOM @rspreadsheet/core
export function colIndexToLetters(col: number): string {
  if (!Number.isInteger(col) || col < 0 || col >= EXCEL_MAX_COLS) {
    throw new RangeError(`Column index out of range: ${col}`);
  }
  let n = col;
  let out = '';
  for (;;) {
    out = String.fromCharCode(65 + (n % 26)) + out;
    if (n < 26) {
      break;
    }
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

export function colLettersToIndex(letters: string): number {
  const upper = letters.trim().toUpperCase();
  if (upper.length === 0) {
    throw new Error(`Invalid column letters: ${JSON.stringify(letters)}`);
  }
  let acc = 0;
  for (let i = 0; i < upper.length; i += 1) {
    const code = upper.charCodeAt(i);
    if (code < 65 || code > 90) {
      throw new Error(`Invalid column letters: ${JSON.stringify(letters)}`);
    }
    acc = acc * 26 + (code - 64);
  }
  const index = acc - 1;
  if (index >= EXCEL_MAX_COLS) {
    throw new RangeError(`Column ${upper} exceeds Excel limit XFD`);
  }
  return index;
}

export function formatA1(row: number, col: number): string {
  if (!Number.isInteger(row) || row < 0 || row >= EXCEL_MAX_ROWS) {
    throw new RangeError(`Row index out of range: ${row}`);
  }
  return `${colIndexToLetters(col)}${row + 1}`;
}

export function quoteSheetName(name: string): string {
  const upper = name.toUpperCase();
  const needsQuotes =
    !SIMPLE_SHEET_RE.test(name) ||
    upper === 'TRUE' ||
    upper === 'FALSE' ||
    A1_TOKEN_RE.test(name);
  if (!needsQuotes) {
    return name;
  }
  return `'${name.replaceAll("'", "''")}'`;
}

export function unquoteSheetName(token: string): string {
  if (!token.startsWith("'")) {
    return token;
  }
  if (!token.endsWith("'") || token.length < 2) {
    throw new Error(`Malformed quoted worksheet name: ${JSON.stringify(token)}`);
  }
  return token.slice(1, -1).replaceAll("''", "'");
}

function splitSheetPrefix(raw: string): { readonly sheet?: string; readonly body: string } {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    throw new Error('A1 address cannot be empty');
  }
  if (trimmed.startsWith("'")) {
    let idx = 1;
    while (idx < trimmed.length) {
      if (trimmed[idx] === "'") {
        if (trimmed[idx + 1] === "'") {
          idx += 2;
          continue;
        }
        if (trimmed[idx + 1] !== '!') {
          throw new Error(`Expected sheet separator after quoted sheet name in ${JSON.stringify(raw)}`);
        }
        const sheet = unquoteSheetName(trimmed.slice(0, idx + 1));
        return { sheet, body: trimmed.slice(idx + 2).trim() };
      }
      idx += 1;
    }
    throw new Error(`Unterminated quoted sheet name in ${JSON.stringify(raw)}`);
  }

  const bang = trimmed.indexOf('!');
  if (bang >= 0) {
    const sheet = trimmed.slice(0, bang).trim();
    if (sheet.length === 0) {
      throw new Error(`Empty worksheet name before sheet separator in ${JSON.stringify(raw)}`);
    }
    return { sheet, body: trimmed.slice(bang + 1).trim() };
  }
  return { body: trimmed };
}

function parseSingleCellToken(token: string, raw: string): { readonly row: number; readonly col: number } {
  const match = A1_TOKEN_RE.exec(token.trim());
  if (match === null) {
    throw new Error(`Invalid A1 cell reference ${JSON.stringify(token)} in ${JSON.stringify(raw)}`);
  }
  const colLetters = match[1];
  const rowDigits = match[2];
  if (colLetters === undefined || rowDigits === undefined) {
    throw new Error(`Invalid A1 cell reference ${JSON.stringify(token)}`);
  }
  const col = colLettersToIndex(colLetters);
  const row = Number.parseInt(rowDigits, 10) - 1;
  if (!Number.isInteger(row) || row < 0 || row >= EXCEL_MAX_ROWS) {
    throw new RangeError(`Row exceeds Excel bounds in ${JSON.stringify(raw)}`);
  }
  return { row, col };
}

// hygiene-ignore: HYG-DUP-FUNC -- gói SDK dữ liệu thuần độc lập không kéo gói giao diện DOM @rspreadsheet/core
export function parseCellAddress(address: string): CellAddress {
  const { sheet, body } = splitSheetPrefix(address);
  const { row, col } = parseSingleCellToken(body, address);
  return sheet !== undefined ? { sheet, row, col } : { row, col };
}

// hygiene-ignore: HYG-DUP-FUNC -- gói SDK dữ liệu thuần độc lập không kéo gói giao diện DOM @rspreadsheet/core
export function parseRangeAddress(address: string): RangeAddress {
  const { sheet, body } = splitSheetPrefix(address);
  const colon = body.indexOf(':');
  let rect: Rect;
  if (colon >= 0) {
    const start = parseSingleCellToken(body.slice(0, colon), address);
    const end = parseSingleCellToken(body.slice(colon + 1), address);
    rect = {
      topRow: Math.min(start.row, end.row),
      leftCol: Math.min(start.col, end.col),
      bottomRow: Math.max(start.row, end.row),
      rightCol: Math.max(start.col, end.col),
    };
  } else {
    const single = parseSingleCellToken(body, address);
    rect = {
      topRow: single.row,
      leftCol: single.col,
      bottomRow: single.row,
      rightCol: single.col,
    };
  }
  return sheet !== undefined ? { sheet, rect } : { rect };
}
