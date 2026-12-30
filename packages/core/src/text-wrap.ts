/** Breaking text into lines the way Excel does. Licensed under MIT OR Apache-2.0. */

const CJK =
  '\\u2E80-\\u2EFF\\u3000-\\u303F\\u3040-\\u30FF\\u3100-\\u312F\\u3130-\\u318F\\u3400-\\u4DBF\\u4E00-\\u9FFF\\uAC00-\\uD7AF\\uF900-\\uFAFF';
/** Punctuation that never starts a line. */
const CLOSING = '\\u3001\\u3002\\u3009\\u300B\\u300D\\u300F\\u3011\\uFF01\\uFF09\\uFF0C\\uFF1A\\uFF1B\\uFF1F';

export const CJK_CHAR_RE = new RegExp(`[${CJK}]`);
/** Spaces, one CJK character (a line may break after any of them), or a word. */
const PIECE_RE = new RegExp(`\\s+|[${CJK}][${CLOSING}]*|[^\\s${CJK}]+`, 'gu');

export interface TextRunSegment {
  readonly text: string;
  readonly isCjk: boolean;
}


/**
 * Splits cell text into contiguous non-CJK (Latin/Vietnamese) and CJK runs so CJK characters
 * render with `CJK_FONT_STACK` at the exact same font size and baseline (ReoGrid `CellTextFallback.cs`).
 */
export function splitCjkTextRuns(text: string): readonly TextRunSegment[] {
  if (text.length === 0) return [];
  if (!CJK_CHAR_RE.test(text)) {
    return [{ text, isCjk: false }];
  }
  const runs: TextRunSegment[] = [];
  let current = '';
  let currentCjk = CJK_CHAR_RE.test(text[0]!);

  for (const ch of text) {
    const chIsCjk = CJK_CHAR_RE.test(ch);
    if (chIsCjk !== currentCjk && current.length > 0) {
      runs.push({ text: current, isCjk: currentCjk });
      current = ch;
      currentCjk = chIsCjk;
    } else {
      current += ch;
    }
  }
  if (current.length > 0) {
    runs.push({ text: current, isCjk: currentCjk });
  }
  return runs;
}

/** Estimated width in lower-case letters, as the engine counts it (`char_units` in `structure.rs`). */
export function textUnits(text: string): number {
  let units = 0;
  for (const ch of text) {
    if (CJK_CHAR_RE.test(ch) || /[\uFF01-\uFF60\uFFE0-\uFFE6]/.test(ch)) units += 1.87;
    else if (/[MW@%]/.test(ch)) units += 1.75;
    else units += /\p{Lu}/u.test(ch) ? 1.3 : 1;
  }
  return units;
}

/** `measure` gives the width of a word, of a CJK character or of spaces. */
export function wrapText(raw: string, maxWidth: number, measure: (piece: string) => number): string[] {
  const lines: string[] = [];
  for (const paragraph of raw.split(/\r?\n/)) {
    let line = '';
    let width = 0;
    for (const piece of paragraph.match(PIECE_RE) ?? []) {
      const pieceWidth = measure(piece);
      const isSpace = piece.trim() === '';
      if (!isSpace && line.trim() !== '' && width + pieceWidth > maxWidth) {
        lines.push(line.trimEnd());
        line = '';
        width = 0;
      }
      if (isSpace || pieceWidth <= maxWidth) {
        line += piece;
        width += pieceWidth;
        continue;
      }
      // A word longer than the line is broken across lines.
      for (const ch of piece) {
        const chWidth = measure(ch);
        if (line !== '' && width + chWidth > maxWidth) {
          lines.push(line);
          line = '';
          width = 0;
        }
        line += ch;
        width += chWidth;
      }
    }
    lines.push(line);
  }
  return lines;
}
