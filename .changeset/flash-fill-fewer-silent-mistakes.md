---
"@rspreadsheet/wasm": minor
"@rspreadsheet/core": minor
---

### Flash Fill makes fewer mistakes without telling
- From two examples it converts units, shows amounts in thousands or millions, adds a percentage, rounds times and numbers, writes ranges such as `20-29`, and moves dates by days or months or to the end of the month.
- Takes the whole house number of `45/7 Nguyễn Huệ`, company names without `Công ty TNHH` or `Ltd`, weeks of the year and the month, and writes `camelCase`.
- With two or more examples, marks a cell as uncertain when only one example shows its side of a condition, when it is written unlike every example, or when it holds a part of a longer number.
- `flashFill()` also returns `uncertainRows`, and the notice names the uncertain cells when there are up to six.
- The `.wasm.gz` of the engine is about 3% smaller.
