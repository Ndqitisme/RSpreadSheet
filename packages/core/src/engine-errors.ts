/**
 * Structured 3-language (`vi-VN` / `en-US` / `zh-CN`) localization for Rust WASM engine errors.
 * Single source of truth translating by structured `[WASM_*]` error code rather than regex-patching
 * bilingual display strings at the UI layer.
 * Licensed under MIT OR Apache-2.0.
 */

import { getLoadedLocalePack } from './locales/loader.js';
import { normalizeSupportedLocale } from './locales/registry.js';

export type EngineErrorLocale = 'vi' | 'en' | 'zh';
type LocalizedTriple = Readonly<Record<EngineErrorLocale, string>>;
type DynamicFormatter = (lang: EngineErrorLocale, enPart: string) => string;

function resolveErrorLocale(locale: string): EngineErrorLocale {
  const lower = locale.toLowerCase();
  if (lower.startsWith('vi')) return 'vi';
  if (lower.startsWith('zh')) return 'zh';
  return 'en';
}

const WORKBOOK_DETAIL_RULES: ReadonlyArray<readonly [RegExp, string, string]> = [
  [
    /worksheet name contains forbidden character ('[^']*'|"[^"]*"|\S+)/gi,
    'tên trang tính chứa ký tự không hợp lệ $1',
    '工作表名称包含非法字符 $1',
  ],
  [/worksheet name cannot be empty/gi, 'tên trang tính không được để trống', '工作表名称不能为空'],
  [
    /worksheet name length \((\d+) UTF-16 units\) exceeds maximum of (\d+)/gi,
    'tên trang tính dài $1 ký tự, vượt tối đa $2 ký tự',
    '工作表名称长度为 $1 个字符，超过最大限制 $2 个字符',
  ],
  [
    /worksheet name cannot start or end with an apostrophe/gi,
    "tên trang tính không được bắt đầu hoặc kết thúc bằng dấu nháy đơn (')",
    "工作表名称不能以单引号 (') 开头或结尾",
  ],
  [
    /duplicate worksheet name:\s*("[^"]*"|'[^']*'|\S+)/gi,
    'trùng tên trang tính $1',
    '工作表名称重复：$1',
  ],
  [
    /cannot remove the last visible worksheet/gi,
    'không thể xóa trang tính hiển thị cuối cùng',
    '无法删除最后一个可见工作表',
  ],
  [
    /workbook exceeded maximum capacity of 65,536 worksheets/gi,
    'bảng tính đã vượt giới hạn tối đa 65.536 trang tính',
    '工作簿已超过 65,536 个工作表的上限',
  ],
  [/worksheet SheetId\((\d+)\) not found/gi, 'không tìm thấy trang tính #$1', '未找到工作表 #$1'],
  [
    /workbook is password-protected.*$/gi,
    'bảng tính được bảo vệ bằng mật khẩu; gỡ mật khẩu trong Excel trước khi mở',
    '工作簿受密码保护，请先在 Excel 中取消加密',
  ],
  [
    /invalid zip archive|corrupt.*zip|end of central directory/gi,
    'tệp nén không hợp lệ hoặc bị hỏng',
    '压缩包已损坏或不是有效的 Excel 文件',
  ],
  [/empty input/gi, 'dữ liệu đầu vào rỗng', '文件内容为空'],
];

function translateWorkbookDetail(text: string, lang: EngineErrorLocale): string {
  if (lang === 'en') return text;
  let out = text;
  for (const [pattern, viRepl, zhRepl] of WORKBOOK_DETAIL_RULES) {
    out = out.replace(pattern, lang === 'vi' ? viRepl : zhRepl);
  }
  return out;
}

const FORMULA_REASON_RULES: ReadonlyArray<readonly [RegExp, string, string]> = [
  [/unterminated string/i, 'chuỗi chưa đóng dấu ngoặc kép', '字符串引号未闭合'],
  [/unterminated/i, 'biểu thức chưa đóng ngoặc', '表达式未正确闭合'],
  [
    /expected\s+['"`]?\)['"`]?|missing closing paren|unclosed/i,
    'thiếu dấu ngoặc đóng ")"',
    '缺少右括号 ")"',
  ],
  [/expected\s+['"`]?\]['"`]?/i, 'thiếu dấu ngoặc vuông đóng "]"', '缺少右中括号 "]"'],
  [/unexpected end|unexpected eof|empty expression/i, 'công thức chưa hoàn chỉnh', '公式未填写完整'],
  [/recursion|depth|nesting/i, 'công thức lồng quá nhiều tầng', '公式嵌套层级过深'],
  [/unexpected/i, 'ký tự hoặc thứ tự tham số không hợp lệ', '包含无法识别的符号或参数顺序错误'],
  [/expected/i, 'thiếu toán tử, dấu ngoặc hoặc tham số', '缺少必需的运算符、括号或参数'],
  [/invalid/i, 'định dạng tham chiếu hoặc hằng số không hợp lệ', '引用格式或常量写法无效'],
];

const EN_FORMULA_TOKEN_LABELS: Readonly<Record<string, string>> = {
  Eof: 'end of formula', ArgSep: 'argument separator', ArrayColSep: 'array column separator',
  Semicolon: '";"', LParen: '"("', RParen: '")"', LBrace: '"{"', RBrace: '"}"',
  Plus: '"+"', Minus: '"-"', Star: '"*"', Slash: '"/"', Caret: '"^"', Percent: '"%"',
  Amp: '"&"', Colon: '":"', Bang: '"!"', Eq: '"="', Ne: '"<>"', Lt: '"<"', Le: '"<="', Gt: '">"', Ge: '">="',
};

function humanizeEnglishFormulaReason(trimmed: string): string {
  return trimmed
    .replace(/\bunexpected token Eof(?:\s+in\s+expression)?\b/gi, 'unexpected end of formula')
    .replace(
      /\btoken\s+([A-Za-z]+)(?:\([^)]*\))?(?:\s+in\s+expression)?/g,
      (_m, tok: string) => EN_FORMULA_TOKEN_LABELS[tok] ?? tok.toLowerCase(),
    );
}

function translateFormulaParserReason(reason: string, lang: EngineErrorLocale): string {
  const trimmed = reason.trim();
  if (lang === 'en') return humanizeEnglishFormulaReason(trimmed);
  for (const [pattern, viText, zhText] of FORMULA_REASON_RULES) {
    if (pattern.test(trimmed)) {
      return lang === 'vi' ? viText : zhText;
    }
  }
  return lang === 'zh'
    ? '检查括号、引号与参数分隔符'
    : 'kiểm tra dấu ngoặc, dấu nháy và dấu phân tách tham số';
}

const STATIC_WASM_ERRORS: Readonly<Record<string, LocalizedTriple>> = {
  WASM_EMPTY_INPUT: {
    vi: 'Dữ liệu đầu vào rỗng (0 byte); chọn tệp .xlsx, .xls hoặc .csv hợp lệ.',
    en: 'Input buffer is empty (0 bytes).',
    zh: '输入文件为空（0 字节），请选择有效的 .xlsx、.xls 或 .csv 文件。',
  },
  WASM_LEGACY_XLS: {
    vi: 'Phát hiện tệp Excel .xls cổ điển (OLE2 BIFF8); cần mô-đun chuyển đổi @rspreadsheet/wasm-xls.',
    en: 'Legacy OLE2 .xls detected; route through @rspreadsheet/wasm-xls.',
    zh: '检测到旧版 Excel .xls 文件（OLE2 BIFF8），需要通过旧版 .xls 转换模块加载。',
  },
  WASM_ENCRYPTED: {
    vi: 'Bảng tính đang được mã hóa bằng mật khẩu; gỡ mật khẩu trong Excel trước khi mở.',
    en: 'Workbook is password-protected; remove encryption before opening.',
    zh: '工作簿受密码保护或已加密，请先在 Excel 中取消密码保护后再打开。',
  },
  WASM_SORT_MERGED_CELLS: {
    vi: 'Các ô gộp trong vùng sắp xếp có kích thước khác nhau; tách ô, sau đó sắp xếp lại.',
    en: 'The merged cells in the range differ in size; unmerge them, then sort again.',
    zh: '排序区域中的合并单元格大小不一致；请先取消合并后再重新排序。',
  },
  WASM_MERGED_CELLS: {
    vi: 'Vùng dữ liệu có ô gộp; tách ô, sau đó thực hiện lại.',
    en: 'The range contains merged cells; unmerge them, then try again.',
    zh: '所选区域包含合并单元格；请先取消合并后再重试。',
  },
  WASM_FILTER_COUNT: {
    vi: 'Nhập số lượng từ 1 trở lên.',
    en: 'Enter a number from 1 up.',
    zh: '请输入大于或等于 1 的数量。',
  },
  WASM_TOO_MANY_GROUPS: {
    vi: 'Cột nhóm tạo ra quá nhiều tổng phụ. Sắp xếp dữ liệu theo cột này, sau đó chạy lại lệnh.',
    en: 'The grouping column gives too many subtotals. Sort the data by this column, then run the command again.',
    zh: '分组列产生的分类汇总过多。请先按此列排序，然后重新执行命令。',
  },
  WASM_FILTER_VALUE: {
    vi: 'Nhập số hoặc ngày hợp lệ để lọc cột này.',
    en: 'Enter a valid number or date to filter this column.',
    zh: '请输入有效的数字或日期以筛选此列。',
  },
  WASM_LIST_TOO_LONG: {
    vi: 'Danh sách dài quá 255 ký tự; nhập danh sách vào các ô, sau đó chọn vùng ô đó làm nguồn.',
    en: 'The list is longer than 255 characters; put it in cells, then use that range as the source.',
    zh: '下拉列表超过 255 个字符上限；请先将列表输入到单元格中，再选择该区域作为来源。',
  },
  WASM_LAST_VISIBLE_SHEET: {
    vi: 'Bảng tính phải có ít nhất một trang tính hiển thị; hiện một trang tính khác, sau đó ẩn trang tính này.',
    en: 'A workbook must contain at least one visible sheet; unhide another sheet, then hide this one.',
    zh: '工作簿至少需要保留一个可见工作表；请先取消隐藏其他工作表，再隐藏当前工作表。',
  },
  WASM_PASTE_DOES_NOT_FIT: {
    vi: 'Vùng dán vượt quá dòng hoặc cột cuối cùng của trang tính; chọn ô bắt đầu khác, sau đó dán lại.',
    en: 'The pasted area reaches past the last row or column; select another starting cell, then paste again.',
    zh: '粘贴区域超出工作表最后一行或最后一列；请选择其他起始单元格后重新粘贴。',
  },
  WASM_INSERT_DOES_NOT_FIT: {
    vi: 'Không đủ chỗ để chèn: các ô có dữ liệu ở cuối trang tính sẽ bị đẩy ra ngoài. Xóa dữ liệu ở các dòng hoặc cột cuối cùng, sau đó chèn lại.',
    en: 'No room to insert: cells with contents at the end of the sheet would be pushed off it. Clear the last rows or columns, then insert again.',
    zh: '空间不足，无法插入：工作表末尾包含内容的单元格将被移出工作表。请清除最后几行或几列的内容，然后重新插入。',
  },
  WASM_CUT_CELLS_GONE: {
    vi: 'Các ô đã cắt không còn trong bảng tính; cắt lại, sau đó dán.',
    en: 'The cut cells are no longer in the workbook; cut again, then paste.',
    zh: '已剪切的单元格已不存在于工作簿中；请重新剪切后再粘贴。',
  },
  WASM_CUT_FILTERED_ROWS: {
    vi: 'Không thể cắt hoặc di chuyển vùng ô chứa dòng đang ẩn bởi bộ lọc; xóa bộ lọc hoặc chọn vùng các dòng hiển thị liền kề, sau đó thực hiện lại.',
    en: 'Cannot cut or move a range across rows hidden by a filter; clear the filter or select contiguous visible rows, then try again.',
    zh: '无法跨筛选隐藏行剪切或移动单元格区域；请先清除筛选，或仅选择连续的可见行后重试。',
  },
  WASM_SERIES_START: {
    vi: 'Ô đầu tiên của vùng chọn cần chứa số hoặc ngày; nhập giá trị bắt đầu, sau đó điền chuỗi.',
    en: 'The first selected cell must contain a number or a date; enter the starting value, then fill the series.',
    zh: '所选区域的第一个单元格必须包含数字或日期；请先输入起始值，再执行序列填充。',
  },
  WASM_SERIES_STOP: {
    vi: 'Vùng chọn không có điểm kết thúc; nhập giá trị dừng nằm trên chiều của bước nhảy, sau đó điền chuỗi.',
    en: 'The selection has no end; enter a stop value that the step leads to, then fill the series.',
    zh: '所选区域未指定终止边界；请输入与步长方向一致的终止值后重试。',
  },
  WASM_SERIES_NUMBER: {
    vi: 'Bước nhảy và giá trị dừng phải là số hoặc ngày; sửa giá trị, sau đó điền chuỗi.',
    en: 'The step and stop values must be numbers or dates; correct them, then fill the series.',
    zh: '步长和终止值必须为数字或日期；请修改后重新填充序列。',
  },
  WASM_COLLAB_ERROR: {
    vi: 'Lỗi đồng bộ dữ liệu cộng tác; kết nối lại phiên để thử lại.',
    en: 'Collaboration data synchronization failed; reconnect to the session and try again.',
    zh: '协作数据同步失败，请重新连接房间后重试。',
  },
};

function pick(lang: EngineErrorLocale, triple: LocalizedTriple): string {
  return triple[lang];
}

const DYNAMIC_WASM_ERRORS: Readonly<Record<string, DynamicFormatter>> = {
  WASM_INPUT_TOO_LARGE(lang, enPart) {
    const m = /\((\d+)\s*bytes?\).*\((\d+)\s*bytes?\)/i.exec(enPart);
    if (!m) {
      return pick(lang, {
        vi: 'Tệp vượt giới hạn bộ nhớ an toàn (512 MiB).',
        en: 'Input size exceeds safe WASM memory limit (512 MiB).',
        zh: '文件过大，超出安全内存上限（512 MiB）。请拆分工作簿后重试。',
      });
    }
    const actualMib = (Number(m[1]) / (1024 * 1024)).toFixed(1);
    const maxMib = String(Math.max(1, Math.round(Number(m[2]) / (1024 * 1024))));
    return pick(lang, {
      vi: `Kích thước tệp (${actualMib} MiB) vượt giới hạn bộ nhớ an toàn (${maxMib} MiB).`,
      en: `Input size (${actualMib} MiB) exceeds safe WASM memory limit (${maxMib} MiB).`,
      zh: `文件过大（${actualMib} MiB），超出最大安全限制（${maxMib} MiB）。请拆分工作簿或删除未使用的工作表/行后重试。`,
    });
  },
  WASM_DECOMPRESSION_LIMIT(lang, enPart) {
    const maxMib = /\((\d+)\s*MiB\)/i.exec(enPart)?.[1] ?? '8192';
    return pick(lang, {
      vi: `Dữ liệu giải nén vượt giới hạn an toàn (${maxMib} MiB). Tách bảng tính hoặc xóa các trang tính/dòng trống, sau đó mở lại.`,
      en: `Unpacked spreadsheet data exceeds the safe memory limit (${maxMib} MiB). Split the workbook or remove unused sheets/rows and try again.`,
      zh: `解压后的数据超出安全上限（${maxMib} MiB）。请拆分工作簿或删除未使用的工作表/空行后重新打开。`,
    });
  },
  WASM_SHEET_OUT_OF_RANGE(lang, enPart) {
    const m = /Sheet index (\d+) is out of range \(0\.\.(\d+)\)/i.exec(enPart);
    if (!m) {
      return pick(lang, {
        vi: 'Chỉ số trang tính nằm ngoài phạm vi hợp lệ.',
        en: 'Sheet index is out of range.',
        zh: '工作表索引超出有效范围。',
      });
    }
    return pick(lang, {
      vi: `Chỉ số trang tính ${m[1]} nằm ngoài phạm vi hợp lệ (0..${m[2]}).`,
      en: `Sheet index ${m[1]} is out of range (0..${m[2]}).`,
      zh: `工作表索引 ${m[1]} 超出有效范围（0..${m[2]}）。`,
    });
  },
  WASM_CELL_OUT_OF_BOUNDS(lang, enPart) {
    const m = /Cell \((\d+),\s*(\d+)\)/i.exec(enPart);
    if (!m) {
      return pick(lang, {
        vi: 'Tọa độ ô hoặc vùng vượt giới hạn lưới Excel (1.048.576 dòng × 16.384 cột).',
        en: 'Cell coordinates exceed Excel grid bounds (1,048,576 rows × 16,384 columns).',
        zh: '单元格坐标或区域超出 Excel 网格上限（1,048,576 行 × 16,384 列）。',
      });
    }
    return pick(lang, {
      vi: `Tọa độ ô (${m[1]}, ${m[2]}) vượt giới hạn lưới Excel (1.048.576 dòng × 16.384 cột).`,
      en: `Cell (${m[1]}, ${m[2]}) exceeds Excel grid bounds (1,048,576 rows × 16,384 columns).`,
      zh: `单元格坐标（${m[1]}, ${m[2]}）超出 Excel 网格上限（1,048,576 行 × 16,384 列）。`,
    });
  },
  WASM_INVALID_RULE_VALUE(lang, enPart) {
    const quoted = /[“"]([^”"]+)[”"]/.exec(enPart)?.[1];
    if (!quoted) {
      return pick(lang, {
        vi: 'Giá trị không hợp lệ; nhập số, ngày hoặc công thức bắt đầu bằng dấu =.',
        en: 'Value is not valid; enter a number, a date or a formula starting with =.',
        zh: '输入的值无效；请输入数字、日期或以 = 开头的公式。',
      });
    }
    return pick(lang, {
      vi: `Giá trị “${quoted}” không hợp lệ; nhập số, ngày hoặc công thức bắt đầu bằng dấu =.`,
      en: `“${quoted}” is not a valid value; enter a number, a date or a formula starting with =.`,
      zh: `值“${quoted}”无效；请输入数字、日期或以 = 开头的公式。`,
    });
  },
  WASM_LIST_ITEM_COMMA(lang, enPart) {
    const quoted = /[“"]([^”"]+)[”"]/.exec(enPart)?.[1];
    if (!quoted) {
      return pick(lang, {
        vi: 'Mục danh sách chứa dấu phẩy; nhập danh sách vào các ô và dùng vùng ô đó làm nguồn.',
        en: 'A list item contains a comma; put the list in cells and use that range as the source.',
        zh: '列表项包含逗号；请先将列表输入到单元格中，再引用该区域作为来源。',
      });
    }
    return pick(lang, {
      vi: `Mục “${quoted}” chứa dấu phẩy; nhập danh sách vào các ô, sau đó chọn vùng ô đó làm nguồn.`,
      en: `“${quoted}” contains a comma; put the list in cells, then use that range as the source.`,
      zh: `列表项“${quoted}”包含逗号；请先将列表输入到单元格中，再引用该单元格区域作为来源。`,
    });
  },
  WASM_INVALID_NAME(lang, enPart) {
    const quoted = /[“"]([^”"]+)[”"]/.exec(enPart)?.[1];
    if (!quoted) {
      return pick(lang, {
        vi: 'Tên không hợp lệ; dùng chữ, số, dấu _ và dấu chấm, bắt đầu bằng chữ.',
        en: 'Invalid name; start with a letter and use only letters, digits, _ or periods.',
        zh: '名称无效；名称必须以字母开头，仅可使用字母、数字、下划线或点号，且不能与单元格地址冲突。',
      });
    }
    return pick(lang, {
      vi: `Tên “${quoted}” không hợp lệ; dùng chữ, số, dấu _ và dấu chấm, bắt đầu bằng chữ và không trùng địa chỉ ô.`,
      en: `“${quoted}” is not a valid name; use letters, digits, _ and periods, starting with a letter and not looking like a cell reference.`,
      zh: `名称“${quoted}”无效；名称必须以字母开头，仅可使用字母、数字、下划线或点号，且不能与单元格地址冲突。`,
    });
  },
  WASM_INVALID_RULE(lang, enPart) {
    const rawDetail = /\((.+)\)\.?$/.exec(enPart)?.[1];
    if (lang === 'zh') {
      const detail = rawDetail ? translateWorkbookDetail(rawDetail, 'zh') : '';
      return detail && !/[A-Za-z]{4,}/.test(detail) ? `规则配置无效（${detail}）。` : '规则配置无效。';
    }
    if (lang === 'vi') {
      return rawDetail
        ? `Quy tắc không hợp lệ (${translateWorkbookDetail(rawDetail, 'vi')}).`
        : 'Quy tắc không hợp lệ.';
    }
    return rawDetail ? `Invalid rule (${rawDetail}).` : 'Invalid rule.';
  },
  WASM_FORMULA_ERROR(lang, enPart) {
    const m = /at byte (\d+):\s*(.+?)\.?$/i.exec(enPart);
    if (!m) {
      return pick(lang, {
        vi: 'Công thức sai cú pháp. Kiểm tra toán tử, dấu ngoặc hoặc nhấn Esc để hủy.',
        en: 'Formula syntax error. Check operators and parentheses, or press Esc to cancel.',
        zh: '公式语法错误。检查运算符与括号，或按 Esc 取消。',
      });
    }
    const bytePos = m[1] ?? '0';
    const localizedReason = translateFormulaParserReason(m[2] ?? '', lang);
    return pick(lang, {
      vi: `Công thức sai cú pháp tại vị trí ${bytePos} (${localizedReason}). Kiểm tra toán tử, dấu ngoặc hoặc nhấn Esc để hủy.`,
      en: `Formula syntax error at position ${bytePos} (${localizedReason}). Check operators and parentheses, or press Esc to cancel.`,
      zh: `公式语法错误（位置 ${bytePos}：${localizedReason}）。检查运算符与括号，或按 Esc 取消。`,
    });
  },
  WASM_INVALID_EXTERNAL_LINK(lang, enPart) {
    const mNone = /reference \[(\d+)\] is not allowed/i.exec(enPart);
    if (mNone) {
      return pick(lang, {
        vi: `Bảng tính này không có liên kết bảng tính ngoài nào nên không thể tham chiếu [${mNone[1]}].`,
        en: `This workbook has no external workbook links; external reference [${mNone[1]}] is not allowed.`,
        zh: `当前工作簿不包含任何外部工作簿链接，无法引用 [${mNone[1]}]。`,
      });
    }
    const mRange = /link \[(\d+)\].*1\.\.=(\d+)/i.exec(enPart);
    if (mRange) {
      return pick(lang, {
        vi: `Liên kết bảng tính ngoài [${mRange[1]}] không tồn tại (chỉ hợp lệ từ 1 đến ${mRange[2]}).`,
        en: `External workbook link [${mRange[1]}] does not exist (valid range: 1..=${mRange[2]}).`,
        zh: `外部工作簿链接 [${mRange[1]}] 不存在（有效范围：1 至 ${mRange[2]}）。`,
      });
    }
    return pick(lang, {
      vi: 'Liên kết bảng tính ngoài không tồn tại.',
      en: 'External workbook link index does not exist.',
      zh: '引用的外部工作簿链接索引无效。',
    });
  },
  WASM_IO_ERROR(lang, enPart) {
    const rawDetail = /Spreadsheet I\/O error \((.+)\)\.?$/i.exec(enPart)?.[1];
    if (lang === 'zh') {
      const inner = rawDetail ? translateWorkbookDetail(rawDetail, 'zh') : '';
      return inner && !/[A-Za-z]{4,}/.test(inner)
        ? `读写表格文件失败（${inner}）。`
        : '无法读取或写入表格文件，请确认文件未损坏且格式有效。';
    }
    if (lang === 'vi') {
      const inner = rawDetail ? translateWorkbookDetail(rawDetail, 'vi') : '';
      return inner ? `Lỗi đọc/ghi tệp bảng tính (${inner}).` : 'Lỗi đọc/ghi tệp bảng tính.';
    }
    return enPart;
  },
  WASM_WORKBOOK_ERROR(lang, enPart) {
    const rawDetail = /Workbook constraint error \((.+)\)\.?$/i.exec(enPart)?.[1];
    if (lang === 'zh') {
      const inner = rawDetail ? translateWorkbookDetail(rawDetail, 'zh') : '';
      return inner ? `工作表操作受限：${inner}。` : '工作表操作不符合工作簿约束。';
    }
    if (lang === 'vi') {
      const inner = rawDetail ? translateWorkbookDetail(rawDetail, 'vi') : '';
      return inner
        ? `Thao tác trang tính không hợp lệ: ${inner}.`
        : 'Thao tác trang tính không hợp lệ.';
    }
    return enPart;
  },
};

/**
 * Formats an engine error message carrying `[WASM_*]` code (and optional legacy `vi / en` payload)
 * cleanly in `vi-VN`, `en-US`, or `zh-CN` from a single structured code lookup.
 */
export function localizeWasmEngineErrorMessage(message: string, locale: string): string {
  const canonical = normalizeSupportedLocale(locale);
  const lang = resolveErrorLocale(canonical);
  const parts = /^\[([A-Z0-9_]+)\]\s*(.+?)\s+\/\s+(.+)$/s.exec(message);
  const code = parts?.[1] ?? /^\[([A-Z0-9_]+)\]/.exec(message)?.[1] ?? '';
  const viPart = parts?.[2] ?? message;
  const enPart = parts?.[3] ?? message;

  if (code) {
    const packErr = getLoadedLocalePack(canonical)?.errors?.[code];
    if (packErr) return packErr;
    const staticEntry = STATIC_WASM_ERRORS[code];
    if (staticEntry) {
      return staticEntry[lang];
    }
    const dynamicFormatter = DYNAMIC_WASM_ERRORS[code];
    if (dynamicFormatter) {
      return dynamicFormatter(lang, enPart);
    }
  }

  const chosen = parts ? (lang === 'vi' ? viPart : enPart) : message;
  return translateWorkbookDetail(chosen, lang);
}
