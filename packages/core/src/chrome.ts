/**
 * @rspreadsheet/core — Soft-UI Mac-Grade Chrome Tokens, Stylesheet, I18n & Formula Autocomplete
 *
 * - Consumes `@rspreadsheet/theme` (`LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE`,
 *   `renderIconSvg`, `hasIcon`) directly as the single source of truth — 0 duplicated hex tokens or SVGs.
 * - Industrial bilingual copy (`vi-VN` & `en-US`) free of colloquial filler words (quy-chuan.md §4).
 * - Built-in Excel 365 function catalog merged dynamically with `PluginRegistry.listFunctionAutocomplete`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  DARK_CANVAS_TOKENS,
  LIGHT_CANVAS_TOKENS,
  PEER_PRESENCE_PALETTE,
  hasIcon,
  renderIconSvg,
  type CanvasThemeTokens,
  type IconName,
} from '@rspreadsheet/theme';
import type { FunctionAutocompleteEntry, PluginRegistry } from '@rspreadsheet/plugin-sdk';
import type { SupportedLocaleId } from './clipboard.js';

/* ============================================================================
 * 1. Industrial Bilingual UI Copy (`vi-VN` & `en-US`)
 * ============================================================================ */

export interface ChromeMessages {
  readonly undo: string;
  readonly redo: string;
  readonly formatPainter: string;
  readonly fontFamily: string;
  readonly fontSize: string;
  readonly bold: string;
  readonly italic: string;
  readonly underline: string;
  readonly strikethrough: string;
  readonly alignLeft: string;
  readonly alignCenter: string;
  readonly alignRight: string;
  readonly wrapText: string;
  readonly mergeCells: string;
  readonly borders: string;
  readonly borderAll: string;
  readonly borderOuter: string;
  readonly borderBottom: string;
  readonly borderNone: string;
  readonly fillColor: string;
  readonly textColor: string;
  readonly clearColor: string;
  readonly numberFormat: string;
  readonly fmtGeneral: string;
  readonly fmtNumber: string;
  readonly fmtPercent: string;
  readonly fmtCurrency: string;
  readonly fmtDate: string;
  readonly fmtText: string;
  readonly fmtCheckbox: string;
  readonly freezePanes: string;
  readonly freezeNone: string;
  readonly freezeTopRow: string;
  readonly freezeFirstCol: string;
  readonly freezeAtCell: string;
  readonly filter: string;
  readonly filterDialogLabel: string;
  readonly filterByColor: string;
  readonly filterByFillColor: string;
  readonly filterByFontColor: string;
  readonly filterNoFill: string;
  readonly filterAutoFont: string;
  readonly clearFilterSearch: string;
  readonly filterTruncated: string;
  readonly sortAsc: string;
  readonly sortDesc: string;
  readonly clearFilter: string;
  readonly filterSearchPlaceholder: string;
  readonly selectAll: string;
  readonly blankValue: string;
  readonly noFilterMatch: string;
  readonly quickSum: string;
  readonly findReplace: string;
  readonly findPlaceholder: string;
  readonly replacePlaceholder: string;
  readonly replaceOne: string;
  readonly replaceAll: string;
  readonly importFile: string;
  readonly exportXlsx: string;
  readonly exportCsv: string;
  readonly printPdf: string;
  readonly shareLan: string;
  readonly toggleTheme: string;
  readonly nameBoxLabel: string;
  readonly cellEditorLabel: string;
  readonly zoomLabel: string;
  readonly emptySelection: string;
  readonly formulaPlaceholder: string;
  readonly addSheet: string;
  readonly allSheets: string;
  readonly renameSheet: string;
  readonly deleteSheet: string;
  readonly confirmDeleteSheet: string;
  readonly copy: string;
  readonly cut: string;
  readonly paste: string;
  readonly insertRowAbove: string;
  readonly deleteRow: string;
  readonly insertColLeft: string;
  readonly deleteCol: string;
  readonly clearContents: string;
  readonly toggleCheckbox: string;
  readonly statusCount: string;
  readonly statusSum: string;
  readonly statusAvg: string;
  readonly syncOffline: string;
  readonly syncConnecting: string;
  readonly syncConnected: string;
  readonly syncError: string;
  readonly cancel: string;
  readonly dataMenu: string;
  readonly insertMenu: string;
  readonly formatMenu: string;
  readonly applyOk: string;
  readonly close: string;
  readonly printTitle: string;
  readonly paperSize: string;
  readonly orientation: string;
  readonly portrait: string;
  readonly landscape: string;
  readonly fitMode: string;
  readonly fitColumns: string;
  readonly fitSheet: string;
  readonly actualSize: string;
  readonly repeatRows: string;
  readonly showGridlines: string;
  readonly printNow: string;
  readonly pageIndicator: string;
  readonly lanTitle: string;
  readonly lanEndpoint: string;
  readonly lanRoom: string;
  readonly lanPin: string;
  readonly lanDisplayName: string;
  readonly lanConnect: string;
  readonly lanDisconnect: string;
  readonly importError: string;
  readonly exportError: string;
  readonly lanConnectError: string;
  readonly lanAdapterMissing: string;
  readonly pluginActionError: string;
  readonly editError: string;
  readonly openCellList: string;
  readonly emptyCellList: string;
  readonly syncRejected: string;
  readonly syncFailed: string;
  readonly lanReplaceNotice: string;
}

export const VI_VN_MESSAGES: ChromeMessages = Object.freeze({
  undo: 'Hoàn tác (Ctrl+Z)',
  redo: 'Thực hiện lại (Ctrl+Y)',
  formatPainter: 'Sao chép định dạng (bấm đúp để áp dụng nhiều lần)',
  fontFamily: 'Phông chữ',
  fontSize: 'Cỡ chữ',
  bold: 'In đậm (Ctrl+B)',
  italic: 'In nghiêng (Ctrl+I)',
  underline: 'Gạch chân (Ctrl+U)',
  strikethrough: 'Gạch ngang chữ',
  alignLeft: 'Căn trái',
  alignCenter: 'Căn giữa',
  alignRight: 'Căn phải',
  wrapText: 'Ngắt dòng trong ô',
  mergeCells: 'Gộp hoặc tách ô',
  borders: 'Đường viền ô',
  borderAll: 'Tất cả viền',
  borderOuter: 'Viền bao ngoài',
  borderBottom: 'Viền đáy',
  borderNone: 'Xóa viền',
  fillColor: 'Màu nền ô',
  textColor: 'Màu chữ',
  clearColor: 'Mặc định',
  numberFormat: 'Định dạng dữ liệu',
  fmtGeneral: 'Chung',
  fmtNumber: 'Số (1.234,56)',
  fmtPercent: 'Phần trăm (0,0%)',
  fmtCurrency: 'Tiền tệ (1.234 ₫)',
  fmtDate: 'Ngày (dd/mm/yyyy)',
  fmtText: 'Văn bản thuần (@)',
  fmtCheckbox: 'Hộp kiểm',
  freezePanes: 'Cố định dòng và cột',
  freezeNone: 'Bỏ cố định',
  freezeTopRow: 'Cố định dòng đầu',
  freezeFirstCol: 'Cố định cột đầu',
  freezeAtCell: 'Cố định tại ô đang chọn',
  filter: 'Bật hoặc tắt lọc cột',
  filterDialogLabel: 'Bộ lọc cột',
  filterByColor: 'Lọc theo màu',
  filterByFillColor: 'Lọc theo màu nền',
  filterByFontColor: 'Lọc theo màu chữ',
  filterNoFill: 'Không có màu nền',
  filterAutoFont: 'Màu chữ tự động',
  clearFilterSearch: 'Xóa từ khóa tìm kiếm',
  filterTruncated: 'Đang hiển thị {0} / {1} giá trị. Nhập từ khóa để thu hẹp danh sách.',
  sortAsc: 'Sắp xếp A → Z',
  sortDesc: 'Sắp xếp Z → A',
  clearFilter: 'Xóa điều kiện lọc',
  filterSearchPlaceholder: 'Nhập giá trị để lọc danh sách',
  selectAll: 'Chọn tất cả',
  blankValue: '(Trống)',
  noFilterMatch: 'Không có giá trị khớp. Xóa từ khóa để hiển thị toàn bộ danh sách.',
  quickSum: 'Chèn hàm SUM',
  findReplace: 'Tìm và thay thế (Ctrl+F)',
  findPlaceholder: 'Nhập nội dung cần tìm',
  replacePlaceholder: 'Nhập nội dung thay thế',
  replaceOne: 'Thay thế',
  replaceAll: 'Thay tất cả',
  importFile: 'Mở tệp CSV / XLS / XLSX',
  exportXlsx: 'Xuất tệp XLSX',
  exportCsv: 'Xuất tệp CSV',
  printPdf: 'Xem trước và in / PDF (Ctrl+P)',
  shareLan: 'Chia sẻ mạng LAN',
  toggleTheme: 'Chuyển giao diện Sáng / Tối',
  nameBoxLabel: 'Địa chỉ vùng chọn',
  cellEditorLabel: 'Trình chỉnh sửa ô bảng tính',
  zoomLabel: 'Thu phóng',
  emptySelection: 'Trống',
  formulaPlaceholder: 'Nhập giá trị hoặc công thức bắt đầu bằng =',
  addSheet: 'Thêm trang tính',
  allSheets: 'Danh sách trang tính',
  renameSheet: 'Đổi tên trang tính',
  deleteSheet: 'Xóa trang tính',
  confirmDeleteSheet: 'Xóa trang tính này và toàn bộ dữ liệu trên đó?',
  copy: 'Sao chép',
  cut: 'Cắt',
  paste: 'Dán',
  insertRowAbove: 'Chèn dòng phía trên',
  deleteRow: 'Xóa dòng đang chọn',
  insertColLeft: 'Chèn cột bên trái',
  deleteCol: 'Xóa cột đang chọn',
  clearContents: 'Xóa nội dung ô',
  toggleCheckbox: 'Bật hoặc tắt hộp kiểm',
  statusCount: 'Đếm',
  statusSum: 'Tổng',
  statusAvg: 'Trung bình',
  syncOffline: 'Đơn lẻ',
  syncConnecting: 'Đang kết nối LAN',
  syncConnected: 'Đã đồng bộ LAN',
  syncError: 'Lỗi kết nối LAN',
  cancel: 'Hủy',
  dataMenu: 'Dữ liệu',
  insertMenu: 'Chèn',
  formatMenu: 'Định dạng',
  applyOk: 'OK',
  close: 'Đóng',
  printTitle: 'Thiết lập trang và xem trước bản in',
  paperSize: 'Khổ giấy',
  orientation: 'Hướng giấy',
  portrait: 'Dọc',
  landscape: 'Ngang',
  fitMode: 'Tỉ lệ trang',
  fitColumns: 'Vừa tất cả cột trên 1 trang',
  fitSheet: 'Vừa toàn bảng trên 1 trang',
  actualSize: 'Kích thước gốc (100%)',
  repeatRows: 'Lặp dòng tiêu đề',
  showGridlines: 'In đường lưới',
  printNow: 'In / Xuất PDF',
  pageIndicator: 'Trang {0} / {1}',
  lanTitle: 'Chia sẻ cộng tác mạng LAN nội bộ',
  lanEndpoint: 'Máy chủ WebSocket LAN',
  lanRoom: 'Mã phòng',
  lanPin: 'Mã PIN 6 số',
  lanDisplayName: 'Tên hiển thị',
  lanConnect: 'Kết nối phiên',
  lanDisconnect: 'Ngắt kết nối',
  importError:
    'Không mở được tệp dữ liệu. Kiểm tra định dạng tệp (.csv, .xls, .xlsx) hoặc lưu sang .xlsx để nạp lại.',
  exportError:
    'Không xuất được tệp dữ liệu. Kiểm tra bộ nạp bảng tính và thực hiện xuất lại.',
  lanConnectError:
    'Không kết nối được phiên mạng LAN. Kiểm tra địa chỉ máy chủ, mã phòng, mã PIN, sau đó bấm "Kết nối phiên".',
  lanAdapterMissing:
    'Chưa nạp mô-đun đồng bộ mạng LAN (@rspreadsheet/collab). Đăng ký bộ đồng bộ trước khi bấm "Kết nối phiên".',
  pluginActionError:
    'Tác vụ tiện ích gặp lỗi. Kiểm tra cấu hình tiện ích và thực hiện lại thao tác.',
  editError: 'Không thực hiện được thao tác.',
  openCellList: 'Mở danh sách giá trị',
  emptyCellList: 'Danh sách nguồn không có giá trị',
  syncRejected: 'Máy chủ từ chối thay đổi. Kiểm tra quyền chỉnh sửa, sau đó kết nối lại phiên.',
  syncFailed: 'Không đồng bộ được với phòng. Kiểm tra ngày giờ của máy, sau đó kết nối lại phiên.',
  lanReplaceNotice:
    'Bảng tính của phòng thay thế bảng tính đang mở. Lưu tệp trước khi bấm "Kết nối phiên".',
});

export const EN_US_MESSAGES: ChromeMessages = Object.freeze({
  undo: 'Undo (Ctrl+Z)',
  redo: 'Redo (Ctrl+Y)',
  formatPainter: 'Format Painter (double-click to apply several times)',
  fontFamily: 'Font Family',
  fontSize: 'Font Size',
  bold: 'Bold (Ctrl+B)',
  italic: 'Italic (Ctrl+I)',
  underline: 'Underline (Ctrl+U)',
  strikethrough: 'Strikethrough',
  alignLeft: 'Align Left',
  alignCenter: 'Align Center',
  alignRight: 'Align Right',
  wrapText: 'Wrap Text',
  mergeCells: 'Merge or Unmerge Cells',
  borders: 'Cell Borders',
  borderAll: 'All Borders',
  borderOuter: 'Outside Borders',
  borderBottom: 'Bottom Border',
  borderNone: 'No Border',
  fillColor: 'Fill Color',
  textColor: 'Text Color',
  clearColor: 'Default',
  numberFormat: 'Number Format',
  fmtGeneral: 'General',
  fmtNumber: 'Number (1,234.56)',
  fmtPercent: 'Percent (0.0%)',
  fmtCurrency: 'Currency ($1,234)',
  fmtDate: 'Date (mm/dd/yyyy)',
  fmtText: 'Plain Text (@)',
  fmtCheckbox: 'Checkbox',
  freezePanes: 'Freeze Panes',
  freezeNone: 'Unfreeze Panes',
  freezeTopRow: 'Freeze Top Row',
  freezeFirstCol: 'Freeze First Column',
  freezeAtCell: 'Freeze at Active Cell',
  filter: 'Toggle Column Filter',
  filterDialogLabel: 'Column Filter',
  filterByColor: 'Filter by Color',
  filterByFillColor: 'Filter by Cell Color',
  filterByFontColor: 'Filter by Font Color',
  filterNoFill: 'No Fill',
  filterAutoFont: 'Automatic Font Color',
  clearFilterSearch: 'Clear search',
  filterTruncated: 'Showing {0} of {1} values. Type to narrow the list.',
  sortAsc: 'Sort A → Z',
  sortDesc: 'Sort Z → A',
  clearFilter: 'Clear Column Filter',
  filterSearchPlaceholder: 'Enter text to filter values',
  selectAll: 'Select All',
  blankValue: '(Blank)',
  noFilterMatch: 'No matching values. Clear the search box to show all entries.',
  quickSum: 'Insert SUM',
  findReplace: 'Find and Replace (Ctrl+F)',
  findPlaceholder: 'Find text',
  replacePlaceholder: 'Replace with',
  replaceOne: 'Replace',
  replaceAll: 'Replace All',
  importFile: 'Import CSV / XLS / XLSX',
  exportXlsx: 'Export XLSX',
  exportCsv: 'Export CSV',
  printPdf: 'Print Preview & PDF (Ctrl+P)',
  shareLan: 'LAN Collaboration',
  toggleTheme: 'Switch Light / Dark Theme',
  nameBoxLabel: 'Selection Address',
  cellEditorLabel: 'Spreadsheet Cell Editor',
  zoomLabel: 'Zoom',
  emptySelection: 'Empty',
  formulaPlaceholder: 'Enter value or formula starting with =',
  addSheet: 'Add Sheet',
  allSheets: 'All Sheets',
  renameSheet: 'Rename Sheet',
  deleteSheet: 'Delete Sheet',
  confirmDeleteSheet: 'Delete this sheet and all of its data?',
  copy: 'Copy',
  cut: 'Cut',
  paste: 'Paste',
  insertRowAbove: 'Insert Row Above',
  deleteRow: 'Delete Selected Rows',
  insertColLeft: 'Insert Column Left',
  deleteCol: 'Delete Selected Columns',
  clearContents: 'Clear Cell Contents',
  toggleCheckbox: 'Toggle Checkbox',
  statusCount: 'Count',
  statusSum: 'Sum',
  statusAvg: 'Average',
  syncOffline: 'Local',
  syncConnecting: 'Connecting LAN',
  syncConnected: 'LAN Synced',
  syncError: 'LAN Sync Error',
  cancel: 'Cancel',
  dataMenu: 'Data',
  insertMenu: 'Insert',
  formatMenu: 'Format',
  applyOk: 'OK',
  close: 'Close',
  printTitle: 'Page Setup & Print Preview',
  paperSize: 'Paper Size',
  orientation: 'Orientation',
  portrait: 'Portrait',
  landscape: 'Landscape',
  fitMode: 'Page Scaling',
  fitColumns: 'Fit All Columns on One Page',
  fitSheet: 'Fit Sheet on One Page',
  actualSize: 'Actual Size (100%)',
  repeatRows: 'Repeat Header Rows',
  showGridlines: 'Print Gridlines',
  printNow: 'Print / Save PDF',
  pageIndicator: 'Page {0} of {1}',
  lanTitle: 'Local LAN Collaboration Session',
  lanEndpoint: 'LAN WebSocket Endpoint',
  lanRoom: 'Room ID',
  lanPin: '6-Digit PIN',
  lanDisplayName: 'Display Name',
  lanConnect: 'Connect Session',
  lanDisconnect: 'Disconnect',
  importError:
    'Cannot open file. Verify the file format (.csv, .xls, .xlsx) or save as .xlsx to load again.',
  exportError:
    'Cannot export file. Check the spreadsheet engine and try exporting again.',
  lanConnectError:
    'Cannot connect to LAN session. Verify the endpoint, Room ID, and PIN, then click "Connect Session".',
  lanAdapterMissing:
    'LAN sync module (@rspreadsheet/collab) is not available. Register a sync adapter before clicking "Connect Session".',
  pluginActionError:
    'Plugin command failed. Check the plugin configuration and repeat the action.',
  editError: 'The action could not be completed.',
  openCellList: 'Open the list of values',
  emptyCellList: 'The source of the list has no values',
  syncRejected: 'The server rejected the change. Check your edit permission, then connect again.',
  syncFailed: 'Changes cannot be synchronized with the room. Check the date and time of this computer, then connect again.',
  lanReplaceNotice:
    'The workbook of the room replaces the open workbook. Save the file before clicking "Connect Session".',
});

export function getChromeMessages(localeId: SupportedLocaleId): ChromeMessages {
  return localeId.toLowerCase().startsWith('vi') ? VI_VN_MESSAGES : EN_US_MESSAGES;
}

/** Curated Warm-Stone & Semantic Swatches for Fill / Text Color Split Buttons. */
export const SWATCH_COLORS_FILL: readonly string[] = Object.freeze([
  '#FEF3C7',
  '#E3F3E9',
  '#EAF3FE',
  '#FAE8E8',
  '#F9F0DB',
  '#F6F3EF',
  '#EDE9E2',
  '#DBEAFE',
  '#DCFCE7',
  '#FCE7F3',
]);

export const SWATCH_COLORS_TEXT: readonly string[] = Object.freeze([
  '#22252A',
  '#565B62',
  '#1D6AD0',
  '#1F7A48',
  '#8C5E08',
  '#BE3B3B',
  '#8E24AA',
  '#008477',
  '#3949AB',
  '#D81B60',
]);

/* ============================================================================
 * 2. Built-in Excel 365 + PluginRegistry Formula Autocomplete Catalog
 * ============================================================================ */

interface BuiltinFnDoc {
  readonly name: string;
  readonly category: string;
  readonly syntax: string;
  readonly summaryVi: string;
  readonly summaryEn: string;
}

const BUILTIN_EXCEL_FUNCTIONS: readonly BuiltinFnDoc[] = Object.freeze([
  { name: 'SUM', category: 'Math', syntax: 'SUM(number1, [number2], ...)', summaryVi: 'Tính tổng các giá trị số trong vùng chọn', summaryEn: 'Adds all numbers in a range of cells' },
  { name: 'SUMIFS', category: 'Math', syntax: 'SUMIFS(sum_range, criteria_range1, criteria1, ...)', summaryVi: 'Tính tổng các ô thỏa mãn nhiều điều kiện', summaryEn: 'Adds cells specified by a given set of conditions' },
  { name: 'AVERAGE', category: 'Statistical', syntax: 'AVERAGE(number1, [number2], ...)', summaryVi: 'Tính trung bình cộng các giá trị số', summaryEn: 'Returns the arithmetic mean of numeric arguments' },
  { name: 'AVERAGEIFS', category: 'Statistical', syntax: 'AVERAGEIFS(avg_range, criteria_range1, criteria1, ...)', summaryVi: 'Tính trung bình các ô thỏa mãn nhiều điều kiện', summaryEn: 'Returns the average of cells meeting multiple criteria' },
  { name: 'COUNT', category: 'Statistical', syntax: 'COUNT(value1, [value2], ...)', summaryVi: 'Đếm số ô chứa giá trị số', summaryEn: 'Counts the number of cells that contain numbers' },
  { name: 'COUNTA', category: 'Statistical', syntax: 'COUNTA(value1, [value2], ...)', summaryVi: 'Đếm số ô không trống', summaryEn: 'Counts the number of non-empty cells' },
  { name: 'COUNTIFS', category: 'Statistical', syntax: 'COUNTIFS(criteria_range1, criteria1, ...)', summaryVi: 'Đếm số ô thỏa mãn nhiều điều kiện', summaryEn: 'Counts cells meeting multiple criteria' },
  { name: 'MIN', category: 'Statistical', syntax: 'MIN(number1, [number2], ...)', summaryVi: 'Trả về giá trị nhỏ nhất', summaryEn: 'Returns the smallest number in a set of values' },
  { name: 'MAX', category: 'Statistical', syntax: 'MAX(number1, [number2], ...)', summaryVi: 'Trả về giá trị lớn nhất', summaryEn: 'Returns the largest number in a set of values' },
  { name: 'IF', category: 'Logical', syntax: 'IF(logical_test, value_if_true, [value_if_false])', summaryVi: 'Kiểm tra điều kiện và trả về giá trị tương ứng', summaryEn: 'Checks a condition and returns one value if TRUE and another if FALSE' },
  { name: 'IFS', category: 'Logical', syntax: 'IFS(test1, value1, [test2, value2], ...)', summaryVi: 'Kiểm tra tuần tự nhiều điều kiện', summaryEn: 'Checks multiple conditions and returns the first matching value' },
  { name: 'IFERROR', category: 'Logical', syntax: 'IFERROR(value, value_if_error)', summaryVi: 'Trả về giá trị dự phòng khi biểu thức báo lỗi', summaryEn: 'Returns fallback value if expression evaluates to an error' },
  { name: 'XLOOKUP', category: 'Lookup', syntax: 'XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])', summaryVi: 'Tra cứu hiện đại theo dòng hoặc cột', summaryEn: 'Searches a range or array and returns corresponding item' },
  { name: 'XMATCH', category: 'Lookup', syntax: 'XMATCH(lookup_value, lookup_array, [match_mode])', summaryVi: 'Trả về vị trí tương đối của mục trong mảng', summaryEn: 'Returns the relative position of an item in an array' },
  { name: 'VLOOKUP', category: 'Lookup', syntax: 'VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])', summaryVi: 'Dò tìm theo cột đầu tiên của bảng', summaryEn: 'Looks for a value in the leftmost column of a table' },
  { name: 'INDEX', category: 'Lookup', syntax: 'INDEX(array, row_num, [column_num])', summaryVi: 'Lấy giá trị tại giao điểm dòng và cột', summaryEn: 'Returns a value at the intersection of row and column' },
  { name: 'MATCH', category: 'Lookup', syntax: 'MATCH(lookup_value, lookup_array, [match_type])', summaryVi: 'Tìm vị trí của giá trị trong dải ô', summaryEn: 'Returns the relative position of an item in a range' },
  { name: 'FILTER', category: 'Dynamic Array', syntax: 'FILTER(array, include, [if_empty])', summaryVi: 'Lọc mảng động theo điều kiện logic', summaryEn: 'Filters a range of data based on criteria you define' },
  { name: 'SORT', category: 'Dynamic Array', syntax: 'SORT(array, [sort_index], [sort_order])', summaryVi: 'Sắp xếp nội dung vùng hoặc mảng động', summaryEn: 'Sorts the contents of a range or array' },
  { name: 'UNIQUE', category: 'Dynamic Array', syntax: 'UNIQUE(array, [by_col], [exactly_once])', summaryVi: 'Trích danh sách các giá trị duy nhất', summaryEn: 'Returns a list of unique values in a list or range' },
  { name: 'SEQUENCE', category: 'Dynamic Array', syntax: 'SEQUENCE(rows, [columns], [start], [step])', summaryVi: 'Sinh mảng số tuần tự hai chiều', summaryEn: 'Generates a list of sequential numbers in an array' },
  { name: 'GROUPBY', category: 'Dynamic Array', syntax: 'GROUPBY(row_fields, values, function, ...)', summaryVi: 'Nhóm và tổng hợp dữ liệu bằng một công thức', summaryEn: 'Groups and aggregates rows using a summary function' },
  { name: 'PIVOTBY', category: 'Dynamic Array', syntax: 'PIVOTBY(row_fields, col_fields, values, function, ...)', summaryVi: 'Tổng hợp chéo hai chiều theo dòng và cột', summaryEn: 'Groups and aggregates data across row and column axes' },
  { name: 'LET', category: 'Lambda', syntax: 'LET(name1, name_value1, calculation_or_name2, ...)', summaryVi: 'Đặt tên biến trung gian trong công thức', summaryEn: 'Assigns names to calculation results inside a formula' },
  { name: 'LAMBDA', category: 'Lambda', syntax: 'LAMBDA([parameter1, ...], calculation)', summaryVi: 'Tạo hàm tùy chỉnh tái sử dụng', summaryEn: 'Creates a custom, reusable function value' },
  { name: 'TEXTSPLIT', category: 'Text', syntax: 'TEXTSPLIT(text, col_delimiter, [row_delimiter])', summaryVi: 'Tách chuỗi thành mảng ô theo dấu phân cách', summaryEn: 'Splits text strings by using column and row delimiters' },
  { name: 'TEXTJOIN', category: 'Text', syntax: 'TEXTJOIN(delimiter, ignore_empty, text1, ...)', summaryVi: 'Nối nhiều vùng văn bản kèm dấu phân cách', summaryEn: 'Combines text from multiple ranges with a delimiter' },
  { name: 'REGEXTEST', category: 'Text', syntax: 'REGEXTEST(text, pattern, [case_sensitivity])', summaryVi: 'Kiểm tra chuỗi khớp biểu thức chính quy', summaryEn: 'Tests whether any part of text matches a regex pattern' },
  { name: 'ROUND', category: 'Math', syntax: 'ROUND(number, num_digits)', summaryVi: 'Làm tròn số tới số chữ số thập phân chỉ định', summaryEn: 'Rounds a number to a specified number of digits' },
  { name: 'CONCAT', category: 'Text', syntax: 'CONCAT(text1, [text2], ...)', summaryVi: 'Ghép nối các chuỗi văn bản', summaryEn: 'Combines the text from multiple ranges or strings' },
]);

/** Extracts the active function identifier prefix immediately preceding `caretPos` inside a formula. */
export function extractFormulaFunctionPrefix(
  formulaText: string,
  caretPos: number,
): { readonly prefix: string; readonly tokenStart: number } | null {
  if (!formulaText.trimStart().startsWith('=')) {
    return null;
  }
  const head = formulaText.slice(0, Math.max(0, Math.min(formulaText.length, caretPos)));
  // Ensure caret is not inside a quoted string literal
  let quoteCount = 0;
  for (let i = 0; i < head.length; i++) {
    if (head[i] === '"') quoteCount++;
  }
  if (quoteCount % 2 === 1) return null;

  const m = /(?:^|[=+\-*/&(,;\s])([A-Za-z_][A-Za-z0-9_.]*)$/.exec(head);
  if (!m) return null;
  const prefix = m[1]!;
  // Do not trigger autocomplete on single letter + digits cell refs like `A1` or `B12`
  if (/^[A-Za-z]{1,3}\d+$/.test(prefix)) {
    return null;
  }
  return {
    prefix: prefix.toUpperCase(),
    tokenStart: head.length - prefix.length,
  };
}

/**
 * Merges built-in Excel 365 function suggestions with custom functions registered
 * in `PluginRegistry` (`@rspreadsheet/plugin-sdk`).
 */
export function queryFormulaAutocomplete(
  prefix: string,
  localeId: SupportedLocaleId,
  pluginRegistry?: PluginRegistry | null,
  limit = 10,
): readonly FunctionAutocompleteEntry[] {
  const needle = prefix.trim().toUpperCase();
  const isVi = localeId.toLowerCase().startsWith('vi');
  const byName = new Map<string, FunctionAutocompleteEntry>();

  if (pluginRegistry) {
    for (const entry of pluginRegistry.listFunctionAutocomplete(needle, localeId)) {
      byName.set(entry.name, entry);
    }
  }

  for (const fn of BUILTIN_EXCEL_FUNCTIONS) {
    if (needle.length > 0 && !fn.name.startsWith(needle)) continue;
    if (byName.has(fn.name)) continue;
    byName.set(fn.name, {
      pluginId: 'rspreadsheet.builtin',
      name: fn.name,
      category: fn.category,
      summary: isVi ? fn.summaryVi : fn.summaryEn,
      syntax: fn.syntax,
      examples: [],
      parameters: [],
      isAsync: false,
      volatile: false,
    });
  }

  return Array.from(byName.values())
    .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))
    .slice(0, Math.max(1, limit));
}

export function safeRenderIcon(iconNameOrText: string | undefined, size = 16): string {
  if (!iconNameOrText) return '';
  if (hasIcon(iconNameOrText)) {
    return renderIconSvg(iconNameOrText as IconName, { size, strokeWidth: 1.5 });
  }
  return renderIconSvg('settings', { size, strokeWidth: 1.5 });
}

/* ============================================================================
 * 3. Shadow DOM CSS Stylesheet Generator (Derived 100% from `@rspreadsheet/theme`)
 * ============================================================================ */

function emitThemeTokenVars(tokens: CanvasThemeTokens, isDark: boolean): string {
  const peerLines = PEER_PRESENCE_PALETTE.map((p) => {
    const border = isDark ? p.borderDark : p.borderLight;
    return `--rs-peer-${p.slot}:${border};--rs-peer-${p.slot}-tag:${p.tagFill};--rs-peer-${p.slot}-fill:${p.selectionFill};`;
  }).join('');

  const shadowE1 = isDark
    ? '0 1px 3px rgba(0,0,0,0.35), 0 1px 2px rgba(0,0,0,0.20)'
    : '0 1px 3px rgba(34,30,26,0.08), 0 1px 2px rgba(34,30,26,0.04)';
  const shadowE2 = isDark
    ? '0 8px 24px rgba(0,0,0,0.45), 0 1px 4px rgba(0,0,0,0.25)'
    : '0 8px 24px rgba(34,30,26,0.14), 0 1px 4px rgba(34,30,26,0.07)';
  const shadowE3 = isDark
    ? '0 16px 40px rgba(0,0,0,0.50), 0 2px 8px rgba(0,0,0,0.30)'
    : '0 16px 40px rgba(34,30,26,0.18), 0 2px 8px rgba(34,30,26,0.08)';

  return (
    `color-scheme:${tokens.mode};` +
    `--rs-bg-page:${tokens.pageBg};` +
    `--rs-bg-surface:${tokens.cellBg};` +
    `--rs-bg-header:${tokens.headerBg};` +
    `--rs-bg-subtle:${tokens.footerBg};` +
    `--rs-bg-hover:${tokens.hoverBg};` +
    `--rs-bg-active:${tokens.pressedBg};` +
    `--rs-text-primary:${tokens.cellText};` +
    `--rs-text-label:${tokens.labelText};` +
    `--rs-text-secondary:${tokens.secondaryText};` +
    `--rs-text-muted:${tokens.headerText};` +
    `--rs-text-disabled:${tokens.disabledText};` +
    `--rs-gridline:${tokens.gridLine};` +
    `--rs-border:${tokens.headBorder};` +
    `--rs-border-strong:${tokens.borderStrong};` +
    `--rs-border-control:${tokens.controlBorder};` +
    `--rs-separator:${tokens.separator};` +
    `--rs-accent:${tokens.accent};` +
    `--rs-accent-strong:${tokens.accentStrong};` +
    `--rs-accent-strong-hover:${tokens.accentStrongHover};` +
    `--rs-accent-text:${tokens.accentText};` +
    `--rs-accent-indicator:${tokens.accentIndicator};` +
    `--rs-accent-soft:${tokens.selectedHeaderBg};` +
    `--rs-on-accent:${tokens.onAccent};` +
    `--rs-success:${tokens.success};` +
    `--rs-success-soft:${tokens.successSoft};` +
    `--rs-warning:${tokens.warning};` +
    `--rs-warning-soft:${tokens.warningSoft};` +
    `--rs-error:${tokens.error};` +
    `--rs-error-soft:${tokens.errorSoft};` +
    `--rs-highlight-bg:${tokens.highlightBg};` +
    `--rs-highlight-text:${tokens.highlightText};` +
    `--rs-selection-fill:${tokens.selectionFill};` +
    `--rs-fill-handle-border:${tokens.fillHandleBorder};` +
    `--rs-marching-ants:${tokens.marchingAnts};` +
    `--rs-marching-ants-gap:${tokens.marchingAntsGap};` +
    `--rs-frozen-shadow:${tokens.frozenShadow};` +
    `--rs-scroll-thumb:${tokens.scrollThumb};` +
    `--rs-scroll-thumb-hover:${tokens.scrollThumbHover};` +
    `--rs-lead-triangle:${tokens.leadTriangle};` +
    `--rs-shadow-e1:${shadowE1};` +
    `--rs-shadow-e2:${shadowE2};` +
    `--rs-shadow-e3:${shadowE3};` +
    peerLines
  );
}

/**
 * Generates the complete self-contained Shadow DOM stylesheet for `<r-spreadsheet>`,
 * pulling every color directly from `@rspreadsheet/theme` and adhering strictly to
 * `docs/DESIGN.md` geometry, motion (`0ms` grid / `160ms` GPU popups), mobile `>= 16px` inputs (GD3),
 * and `prefers-reduced-motion`.
 */
export function buildSpreadsheetShadowCss(): string {
  return `
:host {
  display: block;
  width: 100%;
  height: 100%;
  min-height: 320px;
  box-sizing: border-box;
  --rs-font-ui: 'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, 'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', sans-serif;
  --rs-font-mono: 'JetBrains Mono', 'Cascadia Mono', 'Consolas', ui-monospace, monospace;
  --rs-radius-sm: 6px;
  --rs-radius-md: 8px;
  --rs-radius-menu: 10px;
  --rs-radius-lg: 12px;
  --rs-duration-press: 90ms;
  --rs-duration-hover: 140ms;
  --rs-duration-popup-in: 160ms;
  --rs-duration-popup-out: 110ms;
  --rs-duration-dialog-in: 220ms;
  --rs-ease-out: cubic-bezier(0.16, 1, 0.3, 1);
  ${emitThemeTokenVars(LIGHT_CANVAS_TOKENS, false)}
}

.rs-root[data-rs-theme="light"] {
  ${emitThemeTokenVars(LIGHT_CANVAS_TOKENS, false)}
}

.rs-root[data-rs-theme="dark"] {
  ${emitThemeTokenVars(DARK_CANVAS_TOKENS, true)}
}

.rs-root, .rs-root *, .rs-root *::before, .rs-root *::after {
  box-sizing: border-box;
}

.rs-root {
  position: relative;
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100%;
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  line-height: 18px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-lg);
  box-shadow: var(--rs-shadow-e1);
  overflow: hidden;
  user-select: none;
}

.rs-tabular-nums {
  font-variant-numeric: tabular-nums;
  font-feature-settings: "tnum" 1;
}

.rs-root button:focus-visible,
.rs-root select:focus-visible,
.rs-root input:focus-visible,
.rs-root textarea:focus-visible,
.rs-root [tabindex]:focus-visible {
  outline: 2px solid var(--rs-accent-indicator);
  outline-offset: 1px;
}

/* Toolbar (40px compact or wrapped multi-group Mac ribbon) */
.rs-toolbar {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 4px;
  min-height: 40px;
  padding: 6px 12px;
  background: var(--rs-bg-subtle);
  border-bottom: 1px solid var(--rs-border);
}

.rs-root[data-compact="true"] .rs-toolbar {
  flex-wrap: nowrap;
  height: 40px;
  overflow-x: auto;
  scrollbar-width: none;
}

.rs-tb-group {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.rs-tb-sep {
  width: 1px;
  height: 20px;
  margin: 0 4px;
  background: var(--rs-separator);
  flex: 0 0 auto;
}

.rs-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-width: 28px;
  height: 28px;
  padding: 0 6px;
  border: 1px solid transparent;
  border-radius: var(--rs-radius-sm);
  background: transparent;
  color: var(--rs-text-label);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  cursor: pointer;
  transition: background-color var(--rs-duration-hover) var(--rs-ease-out),
              color var(--rs-duration-hover) var(--rs-ease-out);
}

.rs-menu-btn {
  gap: 2px;
  padding: 0 4px 0 8px;
}

.rs-btn:hover:not(:disabled) {
  background: var(--rs-bg-hover);
  color: var(--rs-text-primary);
}

.rs-btn:active:not(:disabled) {
  background: var(--rs-bg-active);
}

.rs-btn[aria-pressed="true"],
.rs-btn[aria-pressed="true"]:hover:not(:disabled),
.rs-btn.rs-active {
  background: var(--rs-accent-soft);
  color: var(--rs-accent-text);
}

.rs-btn:disabled {
  color: var(--rs-text-disabled);
  cursor: not-allowed;
}

.rs-btn-primary {
  height: 30px;
  min-width: 76px;
  padding: 0 12px;
  background: var(--rs-accent-strong);
  color: var(--rs-on-accent);
  border-color: var(--rs-accent-strong);
  transition: background-color var(--rs-duration-hover) var(--rs-ease-out),
              transform var(--rs-duration-press) var(--rs-ease-out);
}

.rs-btn-primary:hover:not(:disabled) {
  background: var(--rs-accent-strong-hover);
  color: var(--rs-on-accent);
}

.rs-btn-primary:active:not(:disabled) {
  transform: scale(0.97);
}

.rs-btn-secondary {
  height: 30px;
  min-width: 76px;
  padding: 0 12px;
  background: var(--rs-bg-surface);
  color: var(--rs-text-label);
  border: 1px solid var(--rs-border-strong);
}

.rs-select {
  height: 28px;
  padding: 0 8px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  line-height: 18px;
  cursor: pointer;
  flex: 0 0 auto;
}

.rs-zoom-select {
  height: 24px;
}

/* Inline Alert Banner & Dialog Error Notice (B8 compliance) */
.rs-error-banner {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 6px 12px;
  background: var(--rs-error-soft);
  color: var(--rs-error);
  border-bottom: 1px solid var(--rs-error);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
}

.rs-error-banner[hidden] {
  display: none;
}

.rs-error-banner-text {
  flex: 1 1 auto;
  min-width: 0;
  user-select: text;
}

.rs-dialog-note {
  margin: 0;
  color: var(--rs-text-muted);
}
.rs-dialog-error {
  padding: 8px 10px;
  border-radius: var(--rs-radius-sm);
  background: var(--rs-error-soft);
  color: var(--rs-error);
  border: 1px solid var(--rs-error);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  user-select: text;
}

.rs-dialog-error[hidden] {
  display: none;
}

.rs-swatch-bar {
  display: block;
  width: 14px;
  height: 3px;
  border-radius: 1.5px;
  margin-top: 1px;
}

.rs-btn-swatch {
  flex-direction: column;
  gap: 1px;
  padding: 2px 6px;
}

/* Formula Bar (48px base, resizable 1-3 lines — docs/DESIGN.md §4.2) */
.rs-formula-bar {
  position: relative;
  display: flex;
  align-items: flex-start;
  gap: 8px;
  min-height: 48px;
  padding: 8px 16px;
  background: var(--rs-bg-surface);
  border-bottom: 1px solid var(--rs-border);
}

.rs-name-box {
  width: 88px;
  height: 32px;
  padding: 0 8px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-subtle);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-mono);
  font-size: 13px;
  font-weight: 600;
  line-height: 20px;
  text-align: center;
  flex: 0 0 auto;
}

.rs-fx-badge {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 32px;
  color: var(--rs-text-muted);
  font-family: var(--rs-font-mono);
  font-size: 15px;
  font-style: italic;
  font-weight: 600;
  flex: 0 0 auto;
}

.rs-formula-input-wrap {
  position: relative;
  flex: 1 1 auto;
  display: flex;
}

.rs-formula-input {
  width: 100%;
  min-height: 32px;
  max-height: 76px;
  padding: 5px 10px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-mono);
  font-size: 13px;
  line-height: 20px;
  resize: none;
}

.rs-formula-resizer {
  position: absolute;
  left: 0;
  right: 0;
  bottom: 0;
  height: 6px;
  cursor: ns-resize;
}

/* Formula Autocomplete Popup */
.rs-autocomplete {
  position: absolute;
  left: 0;
  top: calc(100% + 4px);
  z-index: 60;
  width: min(380px, 92vw);
  max-height: 240px;
  overflow-y: auto;
  padding: 4px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e2);
  transform-origin: top left;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-ac-item {
  display: flex;
  flex-direction: column;
  gap: 2px;
  padding: 6px 8px;
  border-radius: var(--rs-radius-sm);
  cursor: pointer;
}

.rs-ac-item:hover,
.rs-ac-item[aria-selected="true"] {
  background: var(--rs-accent-soft);
}

.rs-ac-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
}

.rs-ac-name {
  font-family: var(--rs-font-mono);
  font-size: 13px;
  font-weight: 600;
  color: var(--rs-accent-text);
}

.rs-ac-cat {
  font-size: 11px;
  font-weight: 600;
  color: var(--rs-text-muted);
}

.rs-ac-desc {
  font-size: 12px;
  line-height: 18px;
  color: var(--rs-text-secondary);
}

/* Find & Replace Floating Bar */
.rs-find-bar {
  position: absolute;
  top: 8px;
  right: 12px;
  z-index: 55;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  max-width: min(460px, calc(100% - 32px));
  padding: 8px 10px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e2);
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-input {
  height: 30px;
  padding: 0 8px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  line-height: 18px;
}

/* Main Workspace & Canvas Stage */
.rs-workspace {
  position: relative;
  display: flex;
  flex: 1 1 auto;
  min-width: 0;
  min-height: 160px;
  overflow: hidden;
}

.rs-canvas-stage {
  position: relative;
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  background: var(--rs-bg-surface);
}

.rs-canvas {
  position: absolute;
  inset: 0;
  display: block;
  width: 100%;
  height: 100%;
  touch-action: none;
}

.rs-cell-mirror {
  font-family: var(--rs-font-ui);
  font-size: 12px;
  line-height: 18px;
  border-radius: 2px;
}

.rs-sr-only {
  position: absolute;
  width: 1px;
  height: 1px;
  padding: 0;
  margin: -1px;
  overflow: hidden;
  clip: rect(0, 0, 0, 0);
  white-space: nowrap;
  border: 0;
}

/* Sheet Tabs & Status Footer (32px height, tabs 30px max 200px — docs/DESIGN.md §4.2) */
.rs-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  height: 32px;
  padding: 0 12px 0 8px;
  background: var(--rs-bg-subtle);
  border-top: 1px solid var(--rs-border);
  overflow: hidden;
}

.rs-tabs-strip {
  display: flex;
  align-items: center;
  gap: 4px;
  min-width: 0;
  flex: 1 1 auto;
  overflow-x: auto;
  scrollbar-width: none;
}

.rs-sheet-tab {
  display: inline-flex;
  align-items: center;
  flex: 0 0 auto;
  gap: 6px;
  height: 30px;
  max-width: 200px;
  padding: 0 12px;
  border: 1px solid transparent;
  border-bottom: 2px solid transparent;
  border-radius: 6px 6px 0 0;
  background: transparent;
  color: var(--rs-text-secondary);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  font-weight: 400;
  line-height: 18px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  cursor: pointer;
  transition: background-color var(--rs-duration-hover) var(--rs-ease-out);
}

.rs-sheet-tab:hover {
  background: var(--rs-bg-hover);
  color: var(--rs-text-primary);
}

.rs-sheet-tab[aria-selected="true"] {
  background: var(--rs-bg-surface);
  color: var(--rs-accent-text);
  font-weight: 600;
  border-color: var(--rs-border);
  border-bottom-color: var(--rs-accent);
}

.rs-tab-colored {
  box-shadow: inset 0 -4px 0 var(--rs-tab-color);
}

/* Where a dragged tab lands. */
.rs-tab-drop {
  flex: none;
  width: 2px;
  height: 22px;
  margin: 0 -3px;
  background: var(--rs-accent);
}

.rs-fill-options {
  position: absolute;
  z-index: 20;
  background: var(--rs-bg-surface);
  border-color: var(--rs-border);
  box-shadow: var(--rs-shadow-e2);
}

.rs-note {
  position: absolute;
  z-index: 20;
  max-width: 260px;
  max-height: 200px;
  overflow: hidden;
  padding: 8px 10px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: var(--rs-shadow-e2);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  line-height: 18px;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
  pointer-events: none;
}

.rs-note-link {
  color: var(--rs-accent-text, inherit);
  overflow-wrap: anywhere;
}
.rs-note-hint {
  opacity: 0.75;
}
.rs-note > strong {
  display: block;
}

.rs-peer-dot {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  flex: 0 0 auto;
}

.rs-status-right {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  flex: 0 0 auto;
  font-size: 12px;
  color: var(--rs-text-secondary);
}

.rs-status-divider {
  width: 1px;
  height: 14px;
  background: var(--rs-separator);
  flex: 0 0 auto;
}

.rs-agg-group {
  display: inline-flex;
  align-items: center;
  gap: 8px;
}

.rs-sync-chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 22px;
  padding: 0 8px;
  border-radius: var(--rs-radius-sm);
  font-size: 11px;
  font-weight: 600;
}

.rs-sync-chip[data-state="connected"] {
  background: var(--rs-success-soft);
  color: var(--rs-success);
}

.rs-sync-chip[data-state="connecting"],
.rs-sync-chip[data-state="reconnecting"] {
  background: var(--rs-warning-soft);
  color: var(--rs-warning);
}

.rs-sync-chip[data-state="error"] {
  background: var(--rs-error-soft);
  color: var(--rs-error);
}

.rs-sync-chip[data-state="disconnected"] {
  background: var(--rs-bg-hover);
  color: var(--rs-text-muted);
}

/* Context Menu (min-width 188px, 32px item height, 10px outer / 6px inner radius — docs/DESIGN.md §4.2) */
.rs-context-menu {
  position: absolute;
  z-index: 70;
  min-width: 188px;
  padding: 4px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-menu);
  box-shadow: var(--rs-shadow-e2);
  transform-origin: top left;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-menu-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  width: 100%;
  height: 32px;
  padding: 0 8px;
  border: 0;
  border-radius: var(--rs-radius-sm);
  background: transparent;
  color: var(--rs-text-primary);
  font-family: var(--rs-font-ui);
  font-size: 13px;
  line-height: 20px;
  text-align: left;
  cursor: pointer;
}

.rs-menu-item:hover:not(:disabled) {
  background: var(--rs-bg-hover);
}

.rs-menu-item:disabled {
  color: var(--rs-text-muted);
  opacity: 0.55;
  cursor: default;
}

.rs-menu-item[data-danger="true"] {
  color: var(--rs-error);
}

.rs-menu-item-left {
  display: inline-flex;
  align-items: center;
  gap: 12px;
}

.rs-menu-shortcut {
  color: var(--rs-text-muted);
  font-size: 12px;
}

.rs-menu-sep {
  height: 1px;
  margin: 4px 0;
  background: var(--rs-separator);
}

/* Filter Popup (exact 296px wide, rounded 8px, shadow E2 — docs/DESIGN.md §4.2) */
.rs-filter-popup {
  position: absolute;
  display: flex;
  flex-direction: column;
  max-height: calc(100% - 16px);
  overflow: hidden;
  z-index: 65;
  width: 296px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e2);
  transform-origin: top left;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-filter-top {
  flex: 0 1 auto;
  min-height: 0;
  overflow-y: auto;
  padding: 4px;
  border-bottom: 1px solid var(--rs-separator);
}

.rs-filter-search-wrap {
  flex: 0 0 auto;
  position: relative;
  padding: 8px 12px;
}

.rs-filter-search {
  width: 100%;
  height: 32px;
  padding: 0 28px 0 8px;
}

.rs-filter-clear-btn {
  position: absolute;
  right: 18px;
  top: 14px;
  width: 20px;
  height: 20px;
  min-width: 20px;
  padding: 0;
}

.rs-filter-clear-btn[hidden] {
  display: none;
}

.rs-filter-truncated {
  flex: 0 0 auto;
  padding: 4px 12px 6px 12px;
  font-size: 11px;
  color: var(--rs-text-muted);
}

.rs-filter-truncated[hidden] {
  display: none;
}

.rs-filter-color-toggle {
  justify-content: space-between;
}

.rs-filter-color-right {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  color: var(--rs-text-muted);
}

.rs-filter-color-dot {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 14px;
  height: 14px;
  border-radius: 3px;
  border: 1px solid var(--rs-border-strong);
  font-size: 10px;
  font-weight: 700;
  line-height: 1;
}

.rs-filter-color-panel {
  display: flex;
  flex-direction: column;
  gap: 8px;
  max-height: 140px;
  overflow-y: auto;
  padding: 8px 10px;
  margin: 4px 4px 2px 4px;
  background: var(--rs-bg-hover);
  border: 1px solid var(--rs-separator);
  border-radius: var(--rs-radius-sm);
}

.rs-filter-color-panel[hidden] {
  display: none;
}

.rs-filter-color-section {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.rs-filter-color-heading {
  font-size: 11px;
  font-weight: 600;
  color: var(--rs-text-muted);
}

.rs-filter-color-chips {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.rs-filter-color-chip {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 24px;
  padding: 0;
  border: 1px solid var(--rs-border-strong);
  border-radius: 4px;
  cursor: pointer;
  font-size: 12px;
  font-weight: 700;
  line-height: 1;
}

.rs-filter-color-chip:hover {
  border-color: var(--rs-accent-strong);
}

.rs-filter-color-chip[aria-pressed='true'] {
  outline: 2px solid var(--rs-accent-strong);
  outline-offset: 1px;
}

.rs-filter-color-text-btn {
  display: inline-flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  width: 100%;
  height: 28px;
  padding: 0 8px;
  border: 1px solid var(--rs-border);
  border-radius: 4px;
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-size: 12px;
  cursor: pointer;
  text-align: left;
}

.rs-filter-color-text-btn:hover {
  background: var(--rs-bg-pressed);
}

.rs-filter-color-text-btn[aria-pressed='true'] {
  border-color: var(--rs-accent-strong);
  background: var(--rs-selected-header-bg);
  color: var(--rs-text-primary);
}

.rs-filter-color-none-icon {
  display: inline-block;
  width: 14px;
  height: 14px;
  border-radius: 3px;
  border: 1px solid var(--rs-border-strong);
  background: linear-gradient(
    to top right,
    transparent calc(50% - 1px),
    var(--rs-error) calc(50% - 0.5px),
    var(--rs-error) calc(50% + 0.5px),
    transparent calc(50% + 1px)
  );
  flex: 0 0 auto;
}

.rs-filter-list {
  flex: 0 1000 auto;
  min-height: 84px;
  max-height: 224px;
  overflow-y: auto;
  padding: 0 8px 4px 8px;
}

.rs-filter-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  height: 28px;
  padding: 0 4px;
  border-radius: var(--rs-radius-sm);
  cursor: pointer;
}

.rs-filter-row:hover {
  background: var(--rs-bg-hover);
}

.rs-filter-row-left {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
  overflow: hidden;
}

.rs-filter-checkbox {
  width: 16px;
  height: 16px;
  accent-color: var(--rs-accent-strong);
}

.rs-filter-foot {
  flex: 0 0 auto;
  display: flex;
  justify-content: flex-end;
  gap: 8px;
  padding: 12px;
  border-top: 1px solid var(--rs-separator);
}

/* Swatch Popover */
.rs-swatch-popover {
  position: absolute;
  z-index: 68;
  display: grid;
  grid-template-columns: repeat(5, 24px);
  gap: 6px;
  padding: 8px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e2);
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-swatch-cell {
  width: 24px;
  height: 24px;
  border: 1px solid var(--rs-border-strong);
  border-radius: 4px;
  cursor: pointer;
}

/* Data validation at the active cell */
.rs-list-arrow {
  position: absolute;
  z-index: 21;
  display: flex;
  align-items: center;
  justify-content: center;
  width: 20px;
  min-height: 16px;
  padding: 0;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  cursor: pointer;
}

.rs-list-arrow:hover {
  background: var(--rs-bg-hover);
}

.rs-cell-message {
  position: absolute;
  z-index: 19;
  max-width: 260px;
  padding: 6px 10px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: var(--rs-shadow-e2);
  font-size: 12px;
  line-height: 18px;
  white-space: pre-line;
  overflow-wrap: anywhere;
  pointer-events: none;
}

.rs-cell-message > strong {
  display: block;
}

.rs-list-arrow[hidden],
.rs-cell-message[hidden] {
  display: none;
}

.rs-list-popup {
  position: absolute;
  z-index: 65;
  max-width: min(360px, calc(100% - 8px));
  padding: 4px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: var(--rs-shadow-e2);
  font-family: var(--rs-font-ui);
  font-size: 13px;
}

.rs-root .rs-list-popup:focus-visible {
  outline: none;
}

.rs-root:has(.rs-list-popup) .rs-cell-message {
  visibility: hidden;
}

.rs-list-popup > option {
  min-height: 20px;
  padding: 4px 8px;
  border-radius: var(--rs-radius-sm);
  line-height: 20px;
  cursor: pointer;
}

.rs-list-popup > option:hover:enabled {
  background: var(--rs-bg-hover);
}

.rs-list-popup > option:checked {
  background: var(--rs-accent-soft) linear-gradient(0deg, var(--rs-accent-soft), var(--rs-accent-soft));
  color: var(--rs-text-primary);
  /* Browsers give the chosen option their own text color. */
  -webkit-text-fill-color: var(--rs-text-primary);
}

/* Modal Scrim & Dialog (Print Preview / LAN Share) */
.rs-modal-scrim {
  position: absolute;
  inset: 0;
  z-index: 80;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 16px;
  background: rgba(20, 18, 16, 0.42);
}

.rs-dialog {
  display: flex;
  flex-direction: column;
  width: min(760px, 100%);
  max-height: calc(100% - 24px);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-lg);
  box-shadow: var(--rs-shadow-e3);
  overflow: hidden;
  animation: rs-popup-in var(--rs-duration-dialog-in) var(--rs-ease-out);
}

.rs-dialog-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 12px 16px;
  border-bottom: 1px solid var(--rs-border);
  font-size: 15px;
  font-weight: 600;
  line-height: 22px;
}

.rs-dialog-body {
  display: flex;
  flex-wrap: wrap;
  gap: 16px;
  padding: 16px;
  overflow-y: auto;
}

.rs-print-controls {
  display: flex;
  flex-direction: column;
  gap: 10px;
  min-width: 220px;
  flex: 0 0 230px;
}

.rs-field {
  display: flex;
  flex-direction: column;
  gap: 4px;
  font-size: 12px;
  color: var(--rs-text-label);
}

.rs-print-preview-pane {
  flex: 1 1 320px;
  min-height: 240px;
  background: #FAF8F5;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  padding: 12px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.rs-print-preview-frame {
  width: 100%;
  height: 260px;
  border: 1px solid #D8D2C9;
  background: #FFFFFF;
}

.rs-dialog-form {
  flex-direction: column;
  flex-wrap: nowrap;
  gap: 12px;
}

.rs-dialog > .rs-dialog-error {
  flex: none;
  margin: 0 16px 12px;
}

.rs-field-row {
  display: flex;
  gap: 12px;
}

.rs-field-row > * {
  flex: 1 1 0;
  min-width: 0;
}

.rs-choice {
  display: flex;
  flex-wrap: wrap;
  gap: 6px 16px;
  margin: 0;
  padding: 0;
  border: 0;
}

.rs-choice > legend {
  padding: 0 0 4px;
  font-size: 12px;
  color: var(--rs-text-label);
}

.rs-check {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  min-height: 24px;
  font-size: 13px;
  line-height: 20px;
}

.rs-check > input {
  margin: 0;
  accent-color: var(--rs-accent);
}

.rs-dialog-section {
  display: flex;
  flex: none;
  flex-direction: column;
  gap: 12px;
}

.rs-dialog-form [hidden] {
  display: none;
}

.rs-field-row > .rs-btn {
  flex: 0 0 auto;
  align-self: flex-end;
}

.rs-field-row > .rs-check {
  flex: 0 0 auto;
}

.rs-field-wrap {
  flex-wrap: wrap;
  gap: 6px 16px;
}

.rs-dialog-section > .rs-btn {
  align-self: flex-start;
}

.rs-row-remove {
  width: 30px;
  padding: 0;
}

.rs-check-list {
  max-height: 180px;
  gap: 2px;
  padding: 6px 8px;
  overflow-y: auto;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
}

.rs-check-list > .rs-check {
  flex: none;
}

.rs-dialog-table {
  max-height: 260px;
  overflow: auto;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
}

.rs-dialog-table table {
  border-collapse: collapse;
  font-size: 12px;
}

.rs-dialog-table th,
.rs-dialog-table td {
  height: 26px;
  min-width: 110px;
  padding: 2px 8px;
  border-right: 1px solid var(--rs-separator);
  border-bottom: 1px solid var(--rs-separator);
  text-align: left;
  white-space: pre;
}

.rs-dialog-table th {
  position: sticky;
  top: 0;
  padding: 4px;
  background: var(--rs-bg-surface);
}

.rs-dialog-table .rs-select {
  width: 100%;
}

.rs-dialog-warning {
  color: var(--rs-error);
}

.rs-split-ruler {
  max-height: 180px;
  padding: 8px;
  overflow: auto;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
}

.rs-split-ruler > pre {
  position: relative;
  width: max-content;
  min-width: 100%;
  margin: 0;
  font-family: var(--rs-font-mono, monospace);
  font-size: 13px;
  line-height: 20px;
  cursor: col-resize;
}

.rs-split-ruler i {
  position: absolute;
  top: 0;
  bottom: 0;
  border-left: 2px solid var(--rs-accent);
  pointer-events: none;
}

.rs-filter-current {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.rs-dialog-section:empty {
  display: none;
}

.rs-dialog-fold > summary {
  font-weight: 600;
  line-height: 24px;
  cursor: pointer;
}

.rs-dialog-fold > .rs-dialog-section {
  padding-top: 8px;
}

.rs-field :disabled {
  opacity: 0.45;
}

.rs-rule-icons {
  display: flex;
  align-items: center;
  gap: 8px;
  color: var(--rs-text-label);
}

.rs-rule-icons > canvas,
.rs-rule-sample > canvas {
  box-sizing: content-box;
  padding: 2px 4px;
  border-radius: var(--rs-radius-sm);
  background: #FFFFFF;
  vertical-align: middle;
}

.rs-rule-row > .rs-rule-sample {
  flex: 0 0 116px;
  padding: 0;
}

.rs-rule-sample {
  height: 28px;
  padding: 0 8px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
  background: #FFFFFF;
  color: #22252A;
  font-size: 13px;
  line-height: 26px;
  text-align: center;
}

.rs-rule-list {
  display: flex;
  flex-direction: column;
}

.rs-rule-list:empty {
  display: none;
}

.rs-rule-row {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 8px 0;
  border-bottom: 1px solid var(--rs-separator);
}

.rs-rule-row > .rs-check {
  flex: 0 0 116px;
}

.rs-rule-row > [data-command] {
  flex: none;
  width: 28px;
  min-width: 28px;
  padding: 0;
}

.rs-rule-row [data-command="up"] svg {
  transform: rotate(180deg);
}

.rs-rule-text {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  min-width: 0;
  font-size: 13px;
  line-height: 20px;
}

.rs-rule-text > * {
  overflow: hidden;
  text-overflow: ellipsis;
  overflow-wrap: anywhere;
}

/* A long rule keeps its row short: two lines, and the full text is in the tooltip. */
.rs-rule-text > strong {
  display: -webkit-box;
  -webkit-box-orient: vertical;
  -webkit-line-clamp: 2;
  line-clamp: 2;
}

.rs-rule-text > span {
  white-space: nowrap;
}

.rs-rule-text > span {
  color: var(--rs-text-muted);
  font-size: 12px;
}

.rs-textarea {
  height: auto;
  padding: 6px 8px;
  resize: vertical;
}

.rs-input-color {
  width: 56px;
  padding: 2px;
}

.rs-notice {
  position: absolute;
  left: 50%;
  bottom: 44px;
  z-index: 70;
  max-width: calc(100% - 32px);
  padding: 8px 14px;
  transform: translateX(-50%);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: var(--rs-shadow-e2);
  font-size: 13px;
  line-height: 20px;
}

.rs-dialog-secondary {
  margin-right: auto;
}

.rs-dialog-foot {
  display: flex;
  flex: none;
  justify-content: flex-end;
  gap: 8px;
  padding: 12px 16px;
  border-top: 1px solid var(--rs-border);
}

@keyframes rs-popup-in {
  from {
    opacity: 0;
    transform: scale(0.96);
  }
  to {
    opacity: 1;
    transform: scale(1);
  }
}

/* Touch targets & iOS Safari zoom prevention (GD3 & Mobile 44x44px hit targets) */
@media (pointer: coarse) {
  .rs-btn,
  .rs-select,
  .rs-zoom-select,
  .rs-sheet-tab,
  .rs-menu-item,
  .rs-filter-row {
    min-width: 44px;
    min-height: 44px;
  }
}

@media (max-width: 768px) {
  .rs-root input,
  .rs-root textarea,
  .rs-root select {
    font-size: max(16px, 1rem);
    line-height: 24px;
  }
  .rs-formula-input {
    min-height: 36px;
    white-space: nowrap;
    overflow-x: auto;
  }
  .rs-status-right .rs-agg-group,
  .rs-status-right .rs-agg-text {
    display: none;
  }
}

@media (max-width: 640px) {
  .rs-toolbar,
  .rs-root[data-compact="true"] .rs-toolbar {
    flex-wrap: nowrap;
    height: 52px;
    min-height: 52px;
    padding: 4px 8px;
    overflow-x: auto;
    overflow-y: hidden;
    -webkit-overflow-scrolling: touch;
    scrollbar-width: none;
  }
  .rs-toolbar::-webkit-scrollbar {
    display: none;
  }
  .rs-tb-group {
    flex: 0 0 auto;
  }
  .rs-btn {
    min-width: 44px;
    min-height: 44px;
    height: 44px;
    flex: 0 0 auto;
  }
  .rs-select,
  .rs-zoom-select {
    min-width: 44px;
    min-height: 44px;
    height: 44px;
  }
  .rs-zoom-select {
    padding: 0 4px;
  }
  .rs-formula-bar {
    min-height: 56px;
    padding: 6px 10px;
    align-items: center;
  }
  .rs-name-box {
    width: 76px;
    min-width: 44px;
    min-height: 44px;
    height: 44px;
  }
  .rs-fx-badge {
    height: 44px;
  }
  .rs-formula-input {
    min-height: 44px;
    padding: 9px 10px;
  }
  .rs-footer {
    height: 52px;
    min-height: 52px;
    padding: 4px 6px;
    gap: 4px;
  }
  .rs-tabs-strip {
    gap: 2px;
  }
  .rs-sheet-tab {
    flex: 0 0 auto;
    white-space: nowrap;
    min-width: 44px;
    min-height: 44px;
    height: 44px;
    max-width: none;
    padding: 0 8px;
  }
  .rs-status-right {
    gap: 4px;
  }
  .rs-sync-chip {
    padding: 0 6px;
  }
  .rs-input {
    min-height: 44px;
    height: 44px;
  }
  .rs-textarea {
    height: auto;
  }
  .rs-menu-item,
  .rs-filter-row {
    min-height: 44px;
    height: 44px;
  }
  .rs-filter-clear-btn {
    width: 44px;
    height: 44px;
    min-width: 44px;
    min-height: 44px;
    top: 8px;
    right: 12px;
  }
  .rs-swatch-popover {
    grid-template-columns: repeat(5, 44px);
  }
  .rs-swatch-cell {
    width: 44px;
    height: 44px;
  }
}

@media (max-width: 480px) {
  .rs-status-right .rs-sync-chip[data-state="disconnected"],
  .rs-status-right .rs-sync-chip[data-state="disconnected"] ~ .rs-status-divider {
    display: none;
  }
}

/* Reduced motion compliance (docs/DESIGN.md §5) */
@media (prefers-reduced-motion: reduce) {
  :host {
    --rs-duration-press: 0ms;
    --rs-duration-hover: 0ms;
    --rs-duration-popup-in: 110ms;
    --rs-duration-popup-out: 90ms;
    --rs-duration-dialog-in: 110ms;
  }
  @keyframes rs-popup-in {
    from { opacity: 0; }
    to { opacity: 1; }
  }
}
`;
}
