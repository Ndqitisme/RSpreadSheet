---
"@rspreadsheet/wasm": minor
"@rspreadsheet/core": minor
---

### Flash Fill learns more from fewer examples
- Learns from all examples at once how to split, join and reorder columns, take initials and parts of codes, change case, drop Vietnamese accents, and rewrite dates, numbers and phone numbers. When one rule is not enough it learns a condition, or one result for each value of a column.
- Uses the rows still to fill to choose between rules that fit the examples equally well.
- Leaves a row as it is when it lacks what the pattern needs, and never writes over values typed by hand when nothing explains the examples.
- Tells which filled cells are uncertain. Correct one of them and press `Ctrl+E` again to fill the rest from the correction.
- Fills dates and formatted numbers as values with the number format of the examples, not as text.
- `flashFill()` also returns `skipped`, `uncertain` and `checkRow`.
