//! RFC-quoted multiline TSV parser synchronized 1:1 with `parseTsvRows` in `@rspreadsheet/core`.

/// Parses a tab-separated values (`TSV`) payload into rows of cell strings.
///
/// - Handles `\t` column separators and `\r\n` / `\n` / `\r` row breaks.
/// - Supports double-quoted fields (`"line 1\nline 2"`) and escaped `""` quotes inside quoted fields.
/// - Ignores a single trailing newline at EOF (matching Excel Desktop clipboard behavior) so pasting
///   an `M × N` clipboard block does not overwrite row `M + 1` with an empty cell.
#[must_use]
pub fn parse_tsv_rows(tsv: &str) -> Vec<Vec<String>> {
    if tsv.is_empty() {
        return Vec::new();
    }

    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut cur_row: Vec<String> = Vec::new();
    let mut cur_field = String::new();
    let mut in_quotes = false;
    let mut field_start = true;

    let mut chars = tsv.chars().peekable();
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    let _ = chars.next();
                    cur_field.push('"');
                } else {
                    in_quotes = false;
                }
            } else {
                cur_field.push(ch);
            }
            continue;
        }

        if field_start && ch == '"' {
            in_quotes = true;
            field_start = false;
            continue;
        }

        if ch == '\t' {
            cur_row.push(std::mem::take(&mut cur_field));
            field_start = true;
            continue;
        }

        if ch == '\r' || ch == '\n' {
            if ch == '\r' && chars.peek() == Some(&'\n') {
                let _ = chars.next();
            }
            cur_row.push(std::mem::take(&mut cur_field));
            rows.push(std::mem::take(&mut cur_row));
            field_start = true;
            continue;
        }

        cur_field.push(ch);
        field_start = false;
    }

    if !cur_field.is_empty() || !cur_row.is_empty() {
        cur_row.push(cur_field);
        rows.push(cur_row);
    }

    rows
}
