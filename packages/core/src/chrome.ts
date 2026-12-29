/**
 * @rspreadsheet/core — Chrome Tokens, Stylesheet, 3-Language I18n & Formula Autocomplete
 *
 * - Consumes `@rspreadsheet/theme` (`LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE`,
 *   `renderIconSvg`, `hasIcon`) directly as the single source of truth — 0 duplicated hex tokens or SVGs.
 * - Industrial 3-language UI copy (`vi-VN`, `en-US`, `zh-CN`) free of colloquial filler words.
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
import type { SupportedLocaleId } from './clipboard.js';
import {
  BUILTIN_FORMULA_CATALOG,
  extractFormulaFunctionPrefix,
  getFormulaParameterHint,
  parseActiveFormulaCall,
  queryFormulaAutocomplete,
} from './formula-catalog.js';

export {
  BUILTIN_FORMULA_CATALOG,
  extractFormulaFunctionPrefix,
  getFormulaParameterHint,
  parseActiveFormulaCall,
  queryFormulaAutocomplete,
};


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
  readonly findOnly: string;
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
  readonly copyFailed: string;
  readonly pasteBlockedHttp: string;
  readonly insertRowAbove: string;
  readonly deleteRow: string;
  readonly insertColLeft: string;
  readonly deleteCol: string;
  readonly clearContents: string;
  readonly toggleCheckbox: string;
  readonly statusCount: string;
  readonly statusNumericCount: string;
  readonly statusSum: string;
  readonly statusAvg: string;
  readonly statusAvgShort: string;
  readonly statusMin: string;
  readonly statusMax: string;
  readonly copiedStat: string;
  readonly copyStatTooltip: string;
  readonly syncOffline: string;
  readonly syncConnecting: string;
  readonly syncConnected: string;
  readonly syncError: string;
  readonly cancel: string;
  readonly dataMenu: string;
  readonly insertMenu: string;
  readonly formatMenu: string;
  readonly viewMenu: string;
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
  readonly searchCellList: string;
  readonly noCellListMatch: string;
  readonly filterViewBanner: string;
  readonly filterViewHidden: string;
  readonly exitFilterView: string;
  readonly syncRejected: string;
  readonly syncFrameTooLarge: string;
  readonly syncMalformedRejected: string;
  readonly syncUnsyncedChip: string;
  readonly syncUnsyncedStoredNotice: string;
  readonly syncRetryRejected: string;
  readonly syncDiscardRejected: string;
  readonly syncFailed: string;
  readonly syncVersionMismatchClient: string;
  readonly syncVersionMismatchServer: string;
  readonly syncVersionMismatchUnknown: string;
  readonly syncSaveFailed: string;
  readonly syncAttachmentsOmitted: string;
  readonly lanReplaceNotice: string;
  readonly loadingWorkbook: string;
  readonly loadingSharedStrings: string;
  readonly loadingWorksheets: string;
  readonly loadingFinalizing: string;
  readonly fileTooLargeError: string;
  readonly decompressionLimitError: string;
  readonly saveWarningTitle: string;
  readonly saveWarningLead: string;
  readonly saveWarningSheetProtection: string;
  readonly saveWarningExternalFormulas: string;
  readonly saveWarningControls: string;
  readonly saveWarningOleObjects: string;
  readonly saveWarningUnshiftedFormulas: string;
  readonly saveWarningHint: string;
  readonly saveWarningHintOverwriteOnly: string;
  readonly saveWarningSaveAs: string;
  readonly saveWarningContinue: string;
  readonly unshiftedFormulaNotice: string;
  readonly invalidExternalLinkError: string;
  readonly externalFormulaPastedAsValuesNotice: string;
  readonly staleExternalFormulaHint: string;
  readonly staleCachedFormulaHint: string;
  readonly staleCachedCellsBadge: string;
  readonly staleCachedCellsTooltip: string;
  readonly unparseableFormulaHint: string;
  readonly unshiftedFormulaHint: string;
  readonly ribbonCategoriesLabel: string;
  readonly ribbonHome: string;
  readonly ribbonInsert: string;
  readonly ribbonPageLayout: string;
  readonly ribbonFormulas: string;
  readonly ribbonData: string;
  readonly ribbonView: string;
  readonly fileMenu: string;
  readonly fileMenuTitle: string;
  readonly newWorkbook: string;
  readonly templateGallery: string;
  readonly openFile: string;
  readonly saveFile: string;
  readonly saveAsFile: string;
  readonly lanShareCta: string;
  readonly lanSharingActive: string;
  readonly lanSharingPeers: string;
  readonly collapseRibbon: string;
  readonly expandRibbon: string;
  readonly ribbonScrollLeft: string;
  readonly ribbonScrollRight: string;
  readonly tilePaste: string;
  readonly tileWrap: string;
  readonly tileMerge: string;
  readonly tileAutoSum: string;
  readonly tileFilter: string;
  readonly fontGrow: string;
  readonly fontShrink: string;
  readonly vAlignTop: string;
  readonly vAlignMiddle: string;
  readonly vAlignBottom: string;
  readonly indentDec: string;
  readonly indentInc: string;
  readonly quickCurrency: string;
  readonly quickPercent: string;
  readonly quickThousands: string;
  readonly decimalInc: string;
  readonly decimalDec: string;
  readonly fillMenuTitle: string;
  readonly clearMenuTitle: string;
  readonly clearAll: string;
  readonly clearFormats: string;
  readonly tilePivot: string;
  readonly tileCheckbox: string;
  readonly tileInsertRow: string;
  readonly tileInsertCol: string;
  readonly btnDeleteRow: string;
  readonly btnDeleteCol: string;
  readonly tileLink: string;
  readonly tileNote: string;
  readonly tileNewSheet: string;
  readonly tileDuplicateSheet: string;
  readonly tilePrintSetup: string;
  readonly tileGridlines: string;
  readonly tilePrintGridlines: string;
  readonly tileTabColor: string;
  readonly btnRowHeight: string;
  readonly btnFitRows: string;
  readonly btnColWidth: string;
  readonly btnFitCols: string;
  readonly tileNameManager: string;
  readonly tileShowFormulas: string;
  readonly tileGoalSeek: string;
  readonly insertFuncTip: string;
  readonly tileCustomSort: string;
  readonly btnClearFilter: string;
  readonly btnFilterViews: string;
  readonly tileTextToCols: string;
  readonly tileFlashFill: string;
  readonly tileRemoveDups: string;
  readonly tileValidation: string;
  readonly tileCleanup: string;
  readonly btnTrimSpace: string;
  readonly btnTextToNum: string;
  readonly tileColStats: string;
  readonly tileSubtotal: string;
  readonly tileFreeze: string;
  readonly tileCrosshair: string;
  readonly tileZoom100: string;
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
  findOnly: 'Tìm kiếm',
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
  copyFailed: 'Không thể sao chép vào bảng nhớ tạm. Bấm Ctrl+C.',
  pasteBlockedHttp: 'Trình duyệt chặn dán từ menu trên HTTP — bấm Ctrl+V.',
  insertRowAbove: 'Chèn dòng phía trên',
  deleteRow: 'Xóa dòng đang chọn',
  insertColLeft: 'Chèn cột bên trái',
  deleteCol: 'Xóa cột đang chọn',
  clearContents: 'Xóa nội dung ô',
  toggleCheckbox: 'Bật hoặc tắt hộp kiểm',
  statusCount: 'Đếm',
  statusNumericCount: 'Đếm số',
  statusSum: 'Tổng',
  statusAvg: 'Trung bình',
  statusAvgShort: 'TB',
  statusMin: 'Min',
  statusMax: 'Max',
  copiedStat: 'Đã sao chép {0}: {1}',
  copyStatTooltip: 'Bấm để sao chép {0}',
  syncOffline: 'Đơn lẻ',
  syncConnecting: 'Đang kết nối LAN',
  syncConnected: 'Đã đồng bộ LAN',
  syncError: 'Lỗi kết nối LAN',
  cancel: 'Hủy',
  dataMenu: 'Dữ liệu',
  insertMenu: 'Chèn',
  formatMenu: 'Định dạng',
  viewMenu: 'Hiển thị',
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
  searchCellList: 'Tìm giá trị…',
  noCellListMatch: 'Không có giá trị khớp.',
  filterViewBanner: 'Chế độ xem bộ lọc: {0}',
  filterViewHidden: 'ẩn {0} dòng',
  exitFilterView: 'Thoát chế độ xem',
  syncRejected:
    'Máy chủ từ chối thay đổi do thiếu quyền ghi. Thay đổi cục bộ chưa được lưu lên phòng; lưu bản sao .xlsx để tránh mất dữ liệu.',
  syncFrameTooLarge:
    'Thay đổi vượt giới hạn 16 MiB mỗi gói nên chưa được gửi lên phòng. Lưu bản sao .xlsx hoặc tách nhỏ thao tác, sau đó thử lại.',
  syncMalformedRejected:
    'Máy chủ từ chối gói thay đổi cục bộ. Dữ liệu trên màn hình chưa được lưu lên phòng; lưu bản sao .xlsx trước khi kết nối lại.',
  syncUnsyncedChip: '{0} thay đổi chưa đồng bộ',
  syncUnsyncedStoredNotice:
    'Còn {0} thay đổi cục bộ từng bị máy chủ từ chối đang giữ riêng trên máy. Xuất bản sao .xlsx, thử gửi lại hoặc bỏ qua.',
  syncRetryRejected: 'Gửi lại',
  syncDiscardRejected: 'Bỏ thay đổi bị từ chối',
  syncFailed: 'Không đồng bộ được với phòng. Kiểm tra ngày giờ của máy, sau đó kết nối lại phiên.',
  syncVersionMismatchClient:
    'Phiên bản ứng dụng ({0}) cũ hơn máy chủ cộng tác ({1}). Tải lại trang hoặc cập nhật ứng dụng.',
  syncVersionMismatchServer:
    'Phiên bản máy chủ cộng tác ({1}) cũ hơn ứng dụng ({0}). Cập nhật máy chủ cộng tác.',
  syncVersionMismatchUnknown:
    'Phiên bản giao thức cộng tác giữa ứng dụng và máy chủ không tương thích. Cập nhật ứng dụng hoặc máy chủ lên cùng phiên bản.',
  syncSaveFailed:
    'Máy chủ không lưu được tệp .xlsx. Kiểm tra dung lượng ổ đĩa hoặc quyền ghi trên máy chủ, hoặc xuất bản sao cục bộ.',
  syncAttachmentsOmitted:
    'Một số tệp đính kèm hoặc hình ảnh quá lớn không tải về trong phiên cộng tác; bản lưu trên máy chủ vẫn giữ nguyên.',
  lanReplaceNotice:
    'Bảng tính của phòng thay thế bảng tính đang mở. Lưu tệp trước khi bấm "Kết nối phiên".',
  loadingWorkbook: 'Đang mở bảng tính...',
  loadingSharedStrings: 'Đang đọc chuỗi dùng chung...',
  loadingWorksheets: 'Đang tải dữ liệu trang tính...',
  loadingFinalizing: 'Đang hoàn tất bảng tính...',
  fileTooLargeError:
    'Tệp quá lớn ({0} MiB), vượt giới hạn tối đa {1} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng không dùng, sau đó mở lại.',
  decompressionLimitError:
    'Dữ liệu giải nén của tệp vượt quá giới hạn tối đa {0} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.',
  saveWarningTitle: 'Cảnh báo mất dữ liệu khi lưu .xlsx',
  saveWarningLead:
    'Tệp này có thành phần mà RSpreadsheet chưa lưu lại được. Ghi đè lên tệp gốc sẽ làm mất các mục sau:',
  saveWarningSheetProtection:
    'Bảo vệ trang tính ({0} trang tính: {1}) — được giữ nguyên khi lưu .xlsx nhưng chưa khóa nhập liệu khi chỉnh sửa',
  saveWarningExternalFormulas:
    'Công thức tham chiếu tệp ngoài ({0} công thức trên {1}) — được giữ nguyên công thức khi lưu .xlsx; kiểm tra lại giá trị lưu đệm trong Excel',
  saveWarningControls:
    'Điều khiển biểu mẫu / ActiveX ({0} điều khiển trên {1}) — sẽ bị xóa',
  saveWarningOleObjects:
    'Đối tượng nhúng OLE ({0} đối tượng trên {1}) — sẽ bị xóa',
  saveWarningUnshiftedFormulas:
    'Công thức chưa cập nhật tham chiếu ({0} công thức trên {1}) — kiểm tra lại sau khi chèn/xóa dòng hoặc cột',
  saveWarningHint:
    'Chọn "Lưu bản khác" để giữ nguyên tệp gốc, hoặc "Tiếp tục" để ghi đè.',
  saveWarningHintOverwriteOnly:
    'Chọn "Tiếp tục" để lưu đè và chấp nhận mất các mục trên, hoặc "Hủy" để giữ nguyên tệp hiện tại.',
  saveWarningSaveAs: 'Lưu bản khác',
  saveWarningContinue: 'Tiếp tục',
  unshiftedFormulaNotice:
    'Có {0} công thức trên {1} không thể tự động cập nhật tham chiếu. Kiểm tra lại trước khi lưu.',
  invalidExternalLinkError:
    'Không tìm thấy liên kết tệp ngoài [{0}] trong bảng tính này (hiện có {1} liên kết ngoài).',
  externalFormulaPastedAsValuesNotice:
    'Đã dán giá trị cho {0} công thức tham chiếu tệp ngoài vì không thể chuyển liên kết tệp ngoài giữa hai bảng tính khác nhau.',
  staleExternalFormulaHint:
    'Giá trị cũ: thiếu bộ đệm tệp ngoài, công thức chưa tính lại',
  staleCachedFormulaHint:
    'Giá trị cũ: phụ thuộc công thức chưa hỗ trợ tính toán trực tiếp',
  staleCachedCellsBadge: '{0} ô dùng giá trị cũ',
  staleCachedCellsTooltip:
    'Một số ô đang hiển thị giá trị cũ do công thức chưa hỗ trợ hoặc thiếu bộ đệm tệp ngoài',
  unparseableFormulaHint:
    'Công thức giữ nguyên bản gốc (chưa hỗ trợ tính toán trực tiếp)',
  unshiftedFormulaHint:
    'Tham chiếu công thức chưa tự cập nhật sau khi chèn/xóa dòng hoặc cột',
  ribbonCategoriesLabel: 'Nhóm thanh công cụ',
  ribbonHome: 'Trang đầu',
  ribbonInsert: 'Chèn',
  ribbonPageLayout: 'Bố cục trang',
  ribbonFormulas: 'Công thức',
  ribbonData: 'Dữ liệu',
  ribbonView: 'Xem',
  fileMenu: 'Tệp',
  fileMenuTitle: 'Tệp và xuất bảng tính',
  newWorkbook: 'Tạo bảng tính mới',
  templateGallery: 'Mẫu mới…',
  openFile: 'Mở tệp…',
  saveFile: 'Lưu (Ctrl+S)',
  saveAsFile: 'Lưu thành… (Ctrl+Shift+S)',
  lanShareCta: 'Chia sẻ LAN',
  lanSharingActive: 'Đang chia sẻ',
  lanSharingPeers: 'Đang chia sẻ ({0})',
  collapseRibbon: 'Thu gọn thanh công cụ',
  expandRibbon: 'Mở rộng thanh công cụ',
  ribbonScrollLeft: 'Cuộn thanh công cụ sang trái',
  ribbonScrollRight: 'Cuộn thanh công cụ sang phải',
  tilePaste: 'Dán',
  tileWrap: 'Ngắt dòng',
  tileMerge: 'Gộp ô',
  tileAutoSum: 'Tổng nhanh',
  tileFilter: 'Bộ lọc',
  fontGrow: 'Phóng chữ lớn',
  fontShrink: 'Thu chữ nhỏ',
  vAlignTop: 'Căn đỉnh ô',
  vAlignMiddle: 'Căn tâm dọc',
  vAlignBottom: 'Căn đáy ô',
  indentDec: 'Giảm thụt lề',
  indentInc: 'Tăng thụt lề',
  quickCurrency: 'Định dạng tiền tệ',
  quickPercent: 'Định dạng phần trăm',
  quickThousands: 'Định dạng phân nhóm số',
  decimalInc: 'Tăng chữ số thập phân',
  decimalDec: 'Giảm chữ số thập phân',
  fillMenuTitle: 'Điền nhanh ô',
  clearMenuTitle: 'Xóa nội dung hoặc định dạng',
  clearAll: 'Xóa tất cả',
  clearFormats: 'Xóa định dạng',
  tilePivot: 'Bảng tổng hợp',
  tileCheckbox: 'Hộp kiểm',
  tileInsertRow: 'Chèn dòng',
  tileInsertCol: 'Chèn cột',
  btnDeleteRow: 'Xóa dòng',
  btnDeleteCol: 'Xóa cột',
  tileLink: 'Liên kết',
  tileNote: 'Ghi chú',
  tileNewSheet: 'Trang mới',
  tileDuplicateSheet: 'Nhân bản',
  tilePrintSetup: 'In & PDF',
  tileGridlines: 'Đường lưới',
  tilePrintGridlines: 'In lưới',
  tileTabColor: 'Màu thẻ',
  btnRowHeight: 'Chiều cao dòng…',
  btnFitRows: 'Tự khớp dòng',
  btnColWidth: 'Độ rộng cột…',
  btnFitCols: 'Tự khớp cột',
  tileNameManager: 'Quản lý tên',
  tileShowFormulas: 'Hiện CT',
  tileGoalSeek: 'Tìm mục tiêu',
  insertFuncTip: 'Chèn hàm {0}',
  tileCustomSort: 'Sắp xếp…',
  btnClearFilter: 'Xóa lọc',
  btnFilterViews: 'Chế độ lọc…',
  tileTextToCols: 'Tách cột',
  tileFlashFill: 'Điền nhanh',
  tileRemoveDups: 'Xóa trùng',
  tileValidation: 'Xác thực DL',
  tileCleanup: 'Làm sạch',
  btnTrimSpace: 'Cắt khoảng trắng',
  btnTextToNum: 'Chuyển sang số',
  tileColStats: 'Thống kê cột',
  tileSubtotal: 'Tổng nhóm',
  tileFreeze: 'Cố định ô',
  tileCrosshair: 'Tâm điểm ô',
  tileZoom100: '100%',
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
  findOnly: 'Find',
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
  copyFailed: 'Could not copy to clipboard — press Ctrl+C.',
  pasteBlockedHttp: 'Browser blocked menu paste — press Ctrl+V.',
  insertRowAbove: 'Insert Row Above',
  deleteRow: 'Delete Selected Rows',
  insertColLeft: 'Insert Column Left',
  deleteCol: 'Delete Selected Columns',
  clearContents: 'Clear Cell Contents',
  toggleCheckbox: 'Toggle Checkbox',
  statusCount: 'Count',
  statusNumericCount: 'Count numbers',
  statusSum: 'Sum',
  statusAvg: 'Average',
  statusAvgShort: 'Avg',
  statusMin: 'Min',
  statusMax: 'Max',
  copiedStat: 'Copied {0}: {1}',
  copyStatTooltip: 'Click to copy {0}',
  syncOffline: 'Local',
  syncConnecting: 'Connecting LAN',
  syncConnected: 'LAN Synced',
  syncError: 'LAN Sync Error',
  cancel: 'Cancel',
  dataMenu: 'Data',
  insertMenu: 'Insert',
  formatMenu: 'Format',
  viewMenu: 'View',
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
  searchCellList: 'Search values…',
  noCellListMatch: 'No matching values.',
  filterViewBanner: 'Filter view: {0}',
  filterViewHidden: '{0} rows hidden',
  exitFilterView: 'Exit view',
  syncRejected:
    'The server rejected this edit due to missing write permission. Local changes are not saved to the room; export a local .xlsx copy to avoid losing work.',
  syncFrameTooLarge:
    'This change exceeds the 16 MiB frame limit and was not sent to the room. Export a local .xlsx copy or split the edit into smaller steps.',
  syncMalformedRejected:
    'The server rejected a local change payload. On-screen edits are not saved to the room; export a local .xlsx copy before reconnecting.',
  syncUnsyncedChip: '{0} unsynced change(s)',
  syncUnsyncedStoredNotice:
    '{0} previously rejected local change(s) remain saved locally and unsynced. Export a .xlsx backup, retry sending, or discard.',
  syncRetryRejected: 'Retry',
  syncDiscardRejected: 'Discard rejected',
  syncFailed: 'Changes cannot be synchronized with the room. Check the date and time of this computer, then connect again.',
  syncVersionMismatchClient:
    'Client protocol version ({0}) is older than the collaboration server ({1}). Reload the page or update the application.',
  syncVersionMismatchServer:
    'Collaboration server protocol version ({1}) is older than this client ({0}). Update the collaboration server.',
  syncVersionMismatchUnknown:
    'Client and collaboration server protocol versions are incompatible. Update the client or server to matching versions.',
  syncSaveFailed:
    'The server failed to save the .xlsx file. Check server disk space or write permissions, or export a local copy.',
  syncAttachmentsOmitted:
    'Some oversized attachments or images were omitted from live collaboration sync; server saves still preserve them.',
  lanReplaceNotice:
    'The workbook of the room replaces the open workbook. Save the file before clicking "Connect Session".',
  loadingWorkbook: 'Opening workbook...',
  loadingSharedStrings: 'Reading shared strings...',
  loadingWorksheets: 'Loading worksheet data...',
  loadingFinalizing: 'Finalizing workbook...',
  fileTooLargeError:
    'File is too large ({0} MiB), exceeding the {1} MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.',
  decompressionLimitError:
    'Unpacked workbook data exceeds the {0} MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.',
  saveWarningTitle: 'Unsupported content will be lost on save',
  saveWarningLead:
    'This workbook contains features that RSpreadsheet does not preserve when saving. Overwriting the original file will lose:',
  saveWarningSheetProtection:
    'Sheet protection ({0} sheet(s): {1}) — preserved on .xlsx save, not enforced during editing',
  saveWarningExternalFormulas:
    'External workbook formulas ({0} formula(s) on {1}) — preserved on .xlsx save; verify cached values in Excel',
  saveWarningControls:
    'Form / ActiveX controls ({0} control(s) on {1}) — will be removed',
  saveWarningOleObjects:
    'Embedded OLE objects ({0} object(s) on {1}) — will be removed',
  saveWarningUnshiftedFormulas:
    'Formulas not shifted ({0} formula(s) on {1}) — review references after inserting/deleting rows or columns',
  saveWarningHint:
    'Choose "Save As" to keep the original file intact, or "Continue" to overwrite.',
  saveWarningHintOverwriteOnly:
    'Choose "Continue" to save and discard the items above, or "Cancel" to abort.',
  saveWarningSaveAs: 'Save As',
  saveWarningContinue: 'Continue',
  unshiftedFormulaNotice:
    '{0} formula(s) on {1} could not update references automatically. Review before saving.',
  invalidExternalLinkError:
    'External workbook link [{0}] does not exist in this workbook ({1} external link(s) available).',
  externalFormulaPastedAsValuesNotice:
    'Pasted cached values for {0} external workbook formula(s) because external workbook links cannot be transferred across workbooks.',
  staleExternalFormulaHint:
    'Outdated cached value: external cache missing, formula not recalculated',
  staleCachedFormulaHint:
    'Outdated cached value: depends on an unsupported formula (not recalculated)',
  staleCachedCellsBadge: '{0} outdated cached value(s)',
  staleCachedCellsTooltip:
    'Some cells display outdated cached values due to unsupported formulas or missing external workbook cache',
  unparseableFormulaHint:
    'Original formula preserved verbatim (not recalculated)',
  unshiftedFormulaHint:
    'Formula references were not shifted after row/column edit',
  ribbonCategoriesLabel: 'Ribbon Categories',
  ribbonHome: 'Home',
  ribbonInsert: 'Insert',
  ribbonPageLayout: 'Page Layout',
  ribbonFormulas: 'Formulas',
  ribbonData: 'Data',
  ribbonView: 'View',
  fileMenu: 'File',
  fileMenuTitle: 'File and Export',
  newWorkbook: 'New Workbook',
  templateGallery: 'Templates…',
  openFile: 'Open File…',
  saveFile: 'Save (Ctrl+S)',
  saveAsFile: 'Save As… (Ctrl+Shift+S)',
  lanShareCta: 'LAN Share',
  lanSharingActive: 'Sharing',
  lanSharingPeers: 'Sharing ({0})',
  collapseRibbon: 'Collapse Ribbon',
  expandRibbon: 'Expand Ribbon',
  ribbonScrollLeft: 'Scroll Ribbon Left',
  ribbonScrollRight: 'Scroll Ribbon Right',
  tilePaste: 'Paste',
  tileWrap: 'Wrap',
  tileMerge: 'Merge',
  tileAutoSum: 'AutoSum',
  tileFilter: 'Filter',
  fontGrow: 'Grow Text',
  fontShrink: 'Shrink Text',
  vAlignTop: 'Align Top',
  vAlignMiddle: 'Align Vertical Middle',
  vAlignBottom: 'Align Bottom',
  indentDec: 'Decrease Indent',
  indentInc: 'Increase Indent',
  quickCurrency: 'Currency Format',
  quickPercent: 'Percent Format',
  quickThousands: 'Number Grouping Format',
  decimalInc: 'Increase Decimal',
  decimalDec: 'Decrease Decimal',
  fillMenuTitle: 'Quick Fill',
  clearMenuTitle: 'Clear Cells or Formatting',
  clearAll: 'Clear All',
  clearFormats: 'Clear Formats',
  tilePivot: 'Pivot Table',
  tileCheckbox: 'Checkbox',
  tileInsertRow: 'Insert Row',
  tileInsertCol: 'Insert Column',
  btnDeleteRow: 'Delete Row',
  btnDeleteCol: 'Delete Column',
  tileLink: 'Link',
  tileNote: 'Note',
  tileNewSheet: 'New Sheet',
  tileDuplicateSheet: 'Duplicate',
  tilePrintSetup: 'Print & PDF',
  tileGridlines: 'Gridlines',
  tilePrintGridlines: 'Print Grid',
  tileTabColor: 'Tab Color',
  btnRowHeight: 'Row Height…',
  btnFitRows: 'AutoFit Rows',
  btnColWidth: 'Column Width…',
  btnFitCols: 'AutoFit Cols',
  tileNameManager: 'Name Manager',
  tileShowFormulas: 'Formulas',
  tileGoalSeek: 'Goal Seek',
  insertFuncTip: 'Insert {0} function',
  tileCustomSort: 'Custom Sort…',
  btnClearFilter: 'Clear Filter',
  btnFilterViews: 'Filter Views…',
  tileTextToCols: 'Split Text',
  tileFlashFill: 'Flash Fill',
  tileRemoveDups: 'Duplicates',
  tileValidation: 'Validation',
  tileCleanup: 'Cleanup',
  btnTrimSpace: 'Trim Spaces',
  btnTextToNum: 'Text to Number',
  tileColStats: 'Column Stats',
  tileSubtotal: 'Subtotal',
  tileFreeze: 'Freeze Panes',
  tileCrosshair: 'Crosshair',
  tileZoom100: '100%',
});

export const ZH_CN_MESSAGES: ChromeMessages = Object.freeze({
  undo: '撤销 (Ctrl+Z)',
  redo: '重做 (Ctrl+Y)',
  formatPainter: '格式刷（双击可多次应用）',
  fontFamily: '字体',
  fontSize: '字号',
  bold: '加粗 (Ctrl+B)',
  italic: '倾斜 (Ctrl+I)',
  underline: '下划线 (Ctrl+U)',
  strikethrough: '删除线',
  alignLeft: '左对齐',
  alignCenter: '居中对齐',
  alignRight: '右对齐',
  wrapText: '自动换行',
  mergeCells: '合并或取消合并单元格',
  borders: '单元格边框',
  borderAll: '所有框线',
  borderOuter: '外侧框线',
  borderBottom: '下框线',
  borderNone: '无框线',
  fillColor: '填充颜色',
  textColor: '字体颜色',
  clearColor: '默认',
  numberFormat: '数字格式',
  fmtGeneral: '常规',
  fmtNumber: '数值 (1,234.56)',
  fmtPercent: '百分比 (0.0%)',
  fmtCurrency: '货币 (¥1,234)',
  fmtDate: '日期 (yyyy/m/d)',
  fmtText: '纯文本 (@)',
  fmtCheckbox: '复选框',
  freezePanes: '冻结窗格',
  freezeNone: '取消冻结窗格',
  freezeTopRow: '冻结首行',
  freezeFirstCol: '冻结首列',
  freezeAtCell: '冻结当前单元格',
  filter: '开启或关闭筛选',
  filterDialogLabel: '列筛选',
  filterByColor: '按颜色筛选',
  filterByFillColor: '按单元格颜色筛选',
  filterByFontColor: '按字体颜色筛选',
  filterNoFill: '无填充',
  filterAutoFont: '自动字体颜色',
  clearFilterSearch: '清除搜索',
  filterTruncated: '当前显示 {0} / {1} 项，输入关键字以缩小范围。',
  sortAsc: '升序 A → Z',
  sortDesc: '降序 Z → A',
  clearFilter: '清除列筛选',
  filterSearchPlaceholder: '输入筛选内容',
  selectAll: '全选',
  blankValue: '（空白）',
  noFilterMatch: '无匹配项。清除搜索框以显示全部内容。',
  quickSum: '插入求和公式 SUM',
  findReplace: '查找和替换 (Ctrl+F)',
  findOnly: '查找',
  findPlaceholder: '输入查找内容',
  replacePlaceholder: '替换为',
  replaceOne: '替换',
  replaceAll: '全部替换',
  importFile: '打开 CSV / XLS / XLSX 文件',
  exportXlsx: '导出 XLSX',
  exportCsv: '导出 CSV',
  printPdf: '打印预览与导出 PDF (Ctrl+P)',
  shareLan: '局域网协作',
  toggleTheme: '切换浅色 / 深色主题',
  nameBoxLabel: '选区地址',
  cellEditorLabel: '电子表格单元格编辑器',
  zoomLabel: '缩放',
  emptySelection: '空',
  formulaPlaceholder: '输入数值或以 = 开头的公式',
  addSheet: '新建工作表',
  allSheets: '全部工作表',
  renameSheet: '重命名工作表',
  deleteSheet: '删除工作表',
  confirmDeleteSheet: '删除此工作表及其全部数据？',
  copy: '复制',
  cut: '剪切',
  paste: '粘贴',
  copyFailed: '无法复制到剪贴板，请按 Ctrl+C。',
  pasteBlockedHttp: '浏览器阻止菜单粘贴，请按 Ctrl+V。',
  insertRowAbove: '在上方插入行',
  deleteRow: '删除所选行',
  insertColLeft: '在左侧插入列',
  deleteCol: '删除所选列',
  clearContents: '清除单元格内容',
  toggleCheckbox: '切换复选框',
  statusCount: '计数',
  statusNumericCount: '数值计数',
  statusSum: '求和',
  statusAvg: '平均值',
  statusAvgShort: '平均值',
  statusMin: '最小值',
  statusMax: '最大值',
  copiedStat: '已复制{0}：{1}',
  copyStatTooltip: '点击复制{0}',
  syncOffline: '本地',
  syncConnecting: '正在连接局域网',
  syncConnected: '局域网已同步',
  syncError: '局域网同步异常',
  cancel: '取消',
  dataMenu: '数据',
  insertMenu: '插入',
  formatMenu: '格式',
  viewMenu: '视图',
  applyOk: '确定',
  close: '关闭',
  printTitle: '页面设置与打印预览',
  paperSize: '纸张大小',
  orientation: '纸张方向',
  portrait: '纵向',
  landscape: '横向',
  fitMode: '页面缩放',
  fitColumns: '将所有列调整为一页',
  fitSheet: '将工作表调整为一页',
  actualSize: '实际大小 (100%)',
  repeatRows: '重复标题行',
  showGridlines: '打印网格线',
  printNow: '打印 / 另存为 PDF',
  pageIndicator: '第 {0} 页 / 共 {1} 页',
  lanTitle: '局域网实时协作会话',
  lanEndpoint: '局域网 WebSocket 地址',
  lanRoom: '房间号',
  lanPin: '6 位 PIN 码',
  lanDisplayName: '显示名称',
  lanConnect: '连接会话',
  lanDisconnect: '断开连接',
  importError:
    '无法打开文件。请检查文件格式（.csv、.xls、.xlsx），或另存为 .xlsx 后重新打开。',
  exportError:
    '无法导出文件。请检查表格引擎状态后重试。',
  lanConnectError:
    '无法连接局域网会话。请检查地址、房间号与 PIN 码，然后点击“连接会话”。',
  lanAdapterMissing:
    '局域网同步模块（@rspreadsheet/collab）未加载。请先注册同步适配器再点击“连接会话”。',
  pluginActionError:
    '插件命令执行失败。请检查插件配置后重试。',
  editError: '操作未能完成。',
  openCellList: '打开值列表',
  emptyCellList: '列表来源无可用值',
  searchCellList: '搜索值…',
  noCellListMatch: '无匹配值。',
  filterViewBanner: '筛选视图：{0}',
  filterViewHidden: '已隐藏 {0} 行',
  exitFilterView: '退出视图',
  syncRejected:
    '由于缺少写入权限，服务器拒绝了此更改。本地更改尚未保存到房间；请导出本地 .xlsx 副本以免丢失数据。',
  syncFrameTooLarge:
    '此更改超出 16 MiB 单帧上限，未发送至房间。请导出本地 .xlsx 副本或拆分操作后重试。',
  syncMalformedRejected:
    '服务器拒绝了本地更改数据包。屏幕上的修改尚未保存到房间；请在重新连接前导出本地 .xlsx 副本。',
  syncUnsyncedChip: '{0} 项更改未同步',
  syncUnsyncedStoredNotice:
    '有 {0} 项此前被服务器拒绝的本地更改保留在本地且尚未同步。请导出 .xlsx 副本、尝试重发或放弃。',
  syncRetryRejected: '重试',
  syncDiscardRejected: '放弃被拒更改',
  syncFailed: '无法与房间同步更改。请检查本机日期时间后重新连接。',
  syncVersionMismatchClient:
    '客户端协议版本（{0}）低于协作服务器（{1}）。请刷新页面或更新应用程序。',
  syncVersionMismatchServer:
    '协作服务器协议版本（{1}）低于当前客户端（{0}）。请更新协作服务器。',
  syncVersionMismatchUnknown:
    '客户端与协作服务器的协议版本不兼容。请将客户端或服务器更新至相同版本。',
  syncSaveFailed:
    '服务器无法保存 .xlsx 文件。请检查服务器磁盘空间或写入权限，或导出本地副本。',
  syncAttachmentsOmitted:
    '部分过大的附件或图片未在实时协作中同步到客户端；服务器保存的文件仍会完整保留它们。',
  lanReplaceNotice:
    '房间内的工作簿将替换当前打开的工作簿。点击“连接会话”前请先保存文件。',
  loadingWorkbook: '正在打开工作簿...',
  loadingSharedStrings: '正在读取共享字符串...',
  loadingWorksheets: '正在加载工作表数据...',
  loadingFinalizing: '正在完成工作簿加载...',
  fileTooLargeError:
    '文件过大（{0} MiB），超出最大限制 {1} MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/行后重新打开。',
  decompressionLimitError:
    '文件解压后的数据超出最大限制 {0} MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/空行后重新打开。',
  saveWarningTitle: '保存为 .xlsx 时将丢失不受支持的内容',
  saveWarningLead:
    '此工作簿包含 RSpreadsheet 保存时无法保留的内容。覆盖原文件将丢失以下内容：',
  saveWarningSheetProtection:
    '工作表保护（{0} 个工作表：{1}）——保存为 .xlsx 时将保留，但编辑时不会强制锁定',
  saveWarningExternalFormulas:
    '外部工作簿公式（{0} 个公式，位于 {1}）——保存为 .xlsx 时将保留原公式；请在 Excel 中核对缓存值',
  saveWarningControls:
    '表单 / ActiveX 控件（{0} 个控件，位于 {1}）——将被移除',
  saveWarningOleObjects:
    '嵌入的 OLE 对象（{0} 个对象，位于 {1}）——将被移除',
  saveWarningUnshiftedFormulas:
    '未调整引用的公式（{0} 个公式，位于 {1}）——插入/删除行或列后请检查引用',
  saveWarningHint:
    '选择“另存为”以保留原文件，或选择“继续”以覆盖原文件。',
  saveWarningHintOverwriteOnly:
    '选择“继续”以保存并舍弃上述内容，或选择“取消”以中止保存。',
  saveWarningSaveAs: '另存为',
  saveWarningContinue: '继续',
  unshiftedFormulaNotice:
    '{1} 中有 {0} 个公式无法自动更新引用，请在保存前核对。',
  invalidExternalLinkError:
    '当前工作簿中不存在外部链接 [{0}]（可用外部链接数：{1}）。',
  externalFormulaPastedAsValuesNotice:
    '已将 {0} 个外部工作簿公式按值粘贴，因为无法在不同工作簿之间转移外部链接。',
  staleExternalFormulaHint:
    '过时缓存值：缺少外部缓存，未重新计算',
  staleCachedFormulaHint:
    '过时缓存值：依赖暂不支持直接计算的公式，未重新计算',
  staleCachedCellsBadge: '{0} 个单元格使用过时缓存值',
  staleCachedCellsTooltip:
    '部分单元格因公式暂不支持或缺少外部缓存而显示过时缓存值',
  unparseableFormulaHint:
    '已按原样保留公式（暂不支持直接计算）',
  unshiftedFormulaHint:
    '插入/删除行或列后该公式引用未自动调整',
  ribbonCategoriesLabel: '功能区选项卡',
  ribbonHome: '开始',
  ribbonInsert: '插入',
  ribbonPageLayout: '页面布局',
  ribbonFormulas: '公式',
  ribbonData: '数据',
  ribbonView: '视图',
  fileMenu: '文件',
  fileMenuTitle: '文件与导出',
  newWorkbook: '新建工作簿',
  templateGallery: '新建模板…',
  openFile: '打开文件…',
  saveFile: '保存 (Ctrl+S)',
  saveAsFile: '另存为… (Ctrl+Shift+S)',
  lanShareCta: '局域网协作',
  lanSharingActive: '协作中',
  lanSharingPeers: '协作中 ({0})',
  collapseRibbon: '折叠功能区',
  expandRibbon: '展开功能区',
  ribbonScrollLeft: '向左滚动功能区',
  ribbonScrollRight: '向右滚动功能区',
  tilePaste: '粘贴',
  tileWrap: '换行',
  tileMerge: '合并',
  tileAutoSum: '自动求和',
  tileFilter: '筛选',
  fontGrow: '放大文字',
  fontShrink: '缩小文字',
  vAlignTop: '顶端对齐',
  vAlignMiddle: '垂直居中',
  vAlignBottom: '底端对齐',
  indentDec: '减少缩进',
  indentInc: '增加缩进',
  quickCurrency: '货币格式',
  quickPercent: '百分比格式',
  quickThousands: '千位分隔样式',
  decimalInc: '增加小数位数',
  decimalDec: '减少小数位数',
  fillMenuTitle: '快速填充',
  clearMenuTitle: '清除内容或格式',
  clearAll: '全部清除',
  clearFormats: '清除格式',
  tilePivot: '数据透视表',
  tileCheckbox: '复选框',
  tileInsertRow: '插入行',
  tileInsertCol: '插入列',
  btnDeleteRow: '删除行',
  btnDeleteCol: '删除列',
  tileLink: '链接',
  tileNote: '批注',
  tileNewSheet: '新建工作表',
  tileDuplicateSheet: '复制工作表',
  tilePrintSetup: '打印与 PDF',
  tileGridlines: '网格线',
  tilePrintGridlines: '打印网格线',
  tileTabColor: '标签颜色',
  btnRowHeight: '行高…',
  btnFitRows: '自动行高',
  btnColWidth: '列宽…',
  btnFitCols: '自动列宽',
  tileNameManager: '名称管理器',
  tileShowFormulas: '显示公式',
  tileGoalSeek: '单变量求解',
  insertFuncTip: '插入 {0} 函数',
  tileCustomSort: '自定义排序…',
  btnClearFilter: '清除筛选',
  btnFilterViews: '筛选视图…',
  tileTextToCols: '分列',
  tileFlashFill: '智能填充',
  tileRemoveDups: '删除重复项',
  tileValidation: '数据验证',
  tileCleanup: '数据清理',
  btnTrimSpace: '清除空格',
  btnTextToNum: '文本转数值',
  tileColStats: '列统计',
  tileSubtotal: '分类汇总',
  tileFreeze: '冻结窗格',
  tileCrosshair: '焦点十字线',
  tileZoom100: '原始 100%',
});

/** Formats a list of sheet names compactly for warning dialogs. */
export function formatSheetNameList(sheets: readonly string[], maxShown = 4): string {
  if (sheets.length === 0) return '—';
  if (sheets.length <= maxShown) return sheets.join(', ');
  return `${sheets.slice(0, maxShown).join(', ')} (+${sheets.length - maxShown})`;
}

/** Builds localized bullet descriptions for every unsupported feature in a report. */
export function formatUnsupportedContentItems(
  report: {
    readonly protectedSheets: readonly string[];
    readonly externalFormulaCount: number;
    readonly externalFormulaSheets: readonly string[];
    readonly controlCount: number;
    readonly controlSheets: readonly string[];
    readonly oleObjectCount: number;
    readonly oleObjectSheets: readonly string[];
    readonly unshiftedFormulaCount?: number;
    readonly unshiftedFormulaSheets?: readonly string[];
  },
  msg: ChromeMessages,
): string[] {
  const items: string[] = [];
  if (report.protectedSheets.length > 0) {
    items.push(
      msg.saveWarningSheetProtection
        .replace('{0}', String(report.protectedSheets.length))
        .replace('{1}', formatSheetNameList(report.protectedSheets)),
    );
  }
  if (report.externalFormulaCount > 0) {
    items.push(
      msg.saveWarningExternalFormulas
        .replace('{0}', String(report.externalFormulaCount))
        .replace('{1}', formatSheetNameList(report.externalFormulaSheets)),
    );
  }
  if (report.controlCount > 0) {
    items.push(
      msg.saveWarningControls
        .replace('{0}', String(report.controlCount))
        .replace('{1}', formatSheetNameList(report.controlSheets)),
    );
  }
  if (report.oleObjectCount > 0) {
    items.push(
      msg.saveWarningOleObjects
        .replace('{0}', String(report.oleObjectCount))
        .replace('{1}', formatSheetNameList(report.oleObjectSheets)),
    );
  }
  if ((report.unshiftedFormulaCount ?? 0) > 0) {
    items.push(
      msg.saveWarningUnshiftedFormulas
        .replace('{0}', String(report.unshiftedFormulaCount))
        .replace('{1}', formatSheetNameList(report.unshiftedFormulaSheets ?? [])),
    );
  }
  return items;
}

export function getChromeMessages(localeId: SupportedLocaleId): ChromeMessages {
  const low = localeId.toLowerCase();
  if (low.startsWith('vi')) return VI_VN_MESSAGES;
  if (low.startsWith('zh')) return ZH_CN_MESSAGES;
  return EN_US_MESSAGES;
}

/**
 * Formats a collaboration protocol version mismatch error into actionable localized guidance
 * stating whether the client or collaboration server needs to be updated. Returns `null` if
 * `err` is not a protocol-version mismatch.
 */
export function formatCollabProtocolMismatchError(
  err: unknown,
  msg: ChromeMessages,
): string | null {
  const obj = err && typeof err === 'object' ? (err as Record<string, unknown>) : null;
  const rawMessage =
    typeof obj?.message === 'string'
      ? obj.message
      : typeof err === 'string'
        ? err
        : '';
  const code = obj?.code;
  const parsed = /Unsupported RSWS protocol version (\d+);\s*expected (\d+)/i.exec(rawMessage);
  const isVersionCode =
    code === 1001 ||
    code === '1001' ||
    code === 'INVALID_PROTOCOL' ||
    code === 'UNSUPPORTED_PROTOCOL_VERSION';

  if (!parsed && !isVersionCode) {
    return null;
  }

  let clientVer =
    typeof obj?.clientProtocolVersion === 'number' ? obj.clientProtocolVersion : undefined;
  let serverVer =
    typeof obj?.serverProtocolVersion === 'number' ? obj.serverProtocolVersion : undefined;
  if (parsed) {
    clientVer ??= Number(parsed[1]);
    serverVer ??= Number(parsed[2]);
  }

  let upgradeTarget =
    obj?.upgradeTarget === 'client' || obj?.upgradeTarget === 'server'
      ? obj.upgradeTarget
      : undefined;
  if (!upgradeTarget && clientVer !== undefined && serverVer !== undefined) {
    if (clientVer < serverVer) {
      upgradeTarget = 'client';
    } else if (clientVer > serverVer) {
      upgradeTarget = 'server';
    }
  }

  if (
    upgradeTarget === 'client' &&
    clientVer !== undefined &&
    serverVer !== undefined
  ) {
    return msg.syncVersionMismatchClient
      .replace('{0}', String(clientVer))
      .replace('{1}', String(serverVer));
  }
  if (
    upgradeTarget === 'server' &&
    clientVer !== undefined &&
    serverVer !== undefined
  ) {
    return msg.syncVersionMismatchServer
      .replace('{0}', String(clientVer))
      .replace('{1}', String(serverVer));
  }

  // Only treat generic INVALID_PROTOCOL (1001) as a version mismatch when version metadata
  // or wording is present; other 1001 errors (bad roomId, timeout) fall through normally.
  if (parsed || code === 'UNSUPPORTED_PROTOCOL_VERSION' || /protocol version/i.test(rawMessage)) {
    return msg.syncVersionMismatchUnknown;
  }
  return null;
}

/**
 * Formats server-rejected local collaboration edit errors (`FORBIDDEN_WRITE`,
 * `FRAME_TOO_LARGE`, `MALFORMED_FRAME`) into actionable localized copy instructing
 * the user to save a local `.xlsx` copy rather than misattributing to clock drift.
 */
export function formatCollabRejectedOpError(
  err: unknown,
  msg: ChromeMessages,
): string | null {
  const obj = err && typeof err === 'object' ? (err as Record<string, unknown>) : null;
  const code = obj?.code;
  if (code === 2004 || code === '2004' || code === 'FORBIDDEN_WRITE') {
    return msg.syncRejected;
  }
  if (
    code === 1003 ||
    code === '1003' ||
    code === 'FRAME_TOO_LARGE' ||
    code === 'PAYLOAD_TOO_LARGE'
  ) {
    return msg.syncFrameTooLarge;
  }
  if (code === 1002 || code === '1002' || code === 'MALFORMED_FRAME') {
    return msg.syncMalformedRejected;
  }
  return null;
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

export function safeRenderIcon(iconNameOrText: string | undefined, size = 16): string {
  if (!iconNameOrText) return '';
  if (hasIcon(iconNameOrText)) {
    return renderIconSvg(iconNameOrText as IconName, { size, strokeWidth: 1.5 });
  }
  return renderIconSvg('settings', { size, strokeWidth: 1.5 });
}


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
    `--rs-surface:${tokens.cellBg};` +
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
    `--rs-scrollbar-gutter:14px;` +
    `--rs-scroll-track:${tokens.scrollTrack};` +
    `--rs-scroll-track-border:${tokens.scrollTrackBorder};` +
    `--rs-scroll-thumb:${tokens.scrollThumb};` +
    `--rs-scroll-thumb-hover:${tokens.scrollThumbHover};` +
    `--rs-scroll-thumb-active:${tokens.scrollThumbActive};` +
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
 * `docs/DESIGN.md` geometry, motion (`0ms` grid / `160ms` GPU popups), mobile `>= 16px` inputs,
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
  --rs-font-ui: 'Segoe UI', 'Inter', 'Be Vietnam Pro', system-ui, -apple-system, 'Arial', 'Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans SC', sans-serif;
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
  font-size: 12.5px;
  font-weight: 500;
  line-height: 18px;
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
  text-rendering: optimizeLegibility;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-lg);
  box-shadow: var(--rs-shadow-e1);
  overflow: hidden;
  user-select: none;
}

:host([flat]) .rs-root,
.rs-root[data-flat="true"] {
  border: none;
  border-radius: 0;
  box-shadow: none;
}

:host([hide-app-actions]) .rs-tb-group[data-group="app-actions"],
.rs-root[data-hide-app-actions="true"] .rs-tb-group[data-group="app-actions"] {
  display: none;
}

:host([viewer]) .rs-toolbar,
:host([viewer]) .rs-formula-bar,
:host([mode="viewer"]) .rs-toolbar,
:host([mode="viewer"]) .rs-formula-bar,
.rs-root[data-viewer="true"] .rs-toolbar,
.rs-root[data-viewer="true"] .rs-formula-bar {
  display: none !important;
}

.rs-root[data-viewer="true"] .rs-sync-chip[data-state="disconnected"],
.rs-root[data-viewer="true"] .rs-sync-chip[data-state="disconnected"] ~ .rs-status-divider {
  display: none;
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

/* Toolbar: Full 2-tier Ribbon (Tier 2 .rs-ribbon-bar + Tier 3 .rs-ribbon-card) or 1-row 40px compact mode */
.rs-toolbar {
  display: flex;
  flex-direction: column;
  align-items: stretch;
  gap: 0;
  min-height: 0;
  padding: 0;
  background: var(--rs-bg-subtle);
  border-bottom: none;
}

.rs-root[data-compact="true"] .rs-toolbar {
  flex-direction: row;
  flex-wrap: nowrap;
  align-items: center;
  gap: 4px;
  height: 40px;
  min-height: 40px;
  padding: 0 12px;
  border-bottom: 1px solid var(--rs-border);
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.rs-root[data-compact="true"] .rs-toolbar::-webkit-scrollbar {
  display: none;
}

.rs-ribbon-bar {
  display: flex;
  align-items: center;
  gap: 6px;
  height: 36px;
  min-height: 36px;
  padding: 0 12px;
  background: var(--rs-bg-subtle);
  overflow: hidden;
}

.rs-ribbon-bar::-webkit-scrollbar {
  display: none;
}

.rs-root[data-ribbon-collapsed="true"] .rs-ribbon-bar {
  border-bottom: 1px solid var(--rs-border);
}

.rs-root[data-ribbon-collapsed="true"] .rs-ribbon-tab[aria-checked="true"] {
  color: var(--rs-text-secondary);
}

.rs-root[data-ribbon-collapsed="true"] .rs-ribbon-tab[aria-checked="true"]:hover {
  color: var(--rs-text-primary);
}

.rs-root[data-ribbon-collapsed="true"] .rs-ribbon-tab[aria-checked="true"]::after {
  display: none;
}

.rs-qat {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  flex: 0 0 auto;
}

.rs-btn.rs-qat-file-btn {
  height: 28px;
  padding: 0 10px 0 8px;
  gap: 5px;
  border-radius: var(--rs-radius-sm);
  font-size: 12.5px;
  font-weight: 600;
  color: var(--rs-text-primary);
}

.rs-qat-sep {
  width: 1px;
  height: 16px;
  margin: 0 4px;
  background: var(--rs-separator);
  flex: 0 0 auto;
}

.rs-ribbon-tabs-shell {
  display: flex;
  align-items: center;
  gap: 2px;
  flex: 1 1 auto;
  min-width: 0;
  height: 36px;
}

.rs-ribbon-tabs {
  position: relative;
  display: flex;
  align-items: stretch;
  gap: 2px;
  height: 36px;
  margin-left: 2px;
  flex: 1 1 auto;
  min-width: 0;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.rs-ribbon-tabs::-webkit-scrollbar {
  display: none;
}

.rs-ribbon-tab {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 36px;
  padding: 0 11px;
  color: var(--rs-text-secondary);
  font-family: var(--rs-font-ui);
  font-size: 12.5px;
  font-weight: 600;
  line-height: 20px;
  white-space: nowrap;
  cursor: pointer;
  transition: color var(--rs-duration-hover) var(--rs-ease-out),
              background-color var(--rs-duration-hover) var(--rs-ease-out);
}

.rs-ribbon-tab:hover {
  color: var(--rs-text-primary);
}

.rs-ribbon-tab[aria-checked="true"],
.rs-ribbon-tab[aria-selected="true"] {
  color: var(--rs-accent-text);
}

.rs-ribbon-tab[aria-checked="true"]::after,
.rs-ribbon-tab[aria-selected="true"]::after {
  content: "";
  position: absolute;
  left: 10px;
  right: 10px;
  bottom: 0;
  height: 2px;
  border-radius: 2px 2px 0 0;
  background: var(--rs-accent);
}

.rs-ribbon-right {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  margin-left: auto;
  flex: 0 0 auto;
}

.rs-lan-cta-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  height: 28px;
  padding: 0 12px;
  border: 1px solid var(--rs-accent-strong);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-accent-strong);
  color: var(--rs-on-accent);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color var(--rs-duration-hover) var(--rs-ease-out),
              border-color var(--rs-duration-hover) var(--rs-ease-out),
              transform var(--rs-duration-press) var(--rs-ease-out);
}

.rs-lan-cta-btn:hover:not(:disabled) {
  background: var(--rs-accent-strong-hover);
  border-color: var(--rs-accent-strong-hover);
  color: var(--rs-on-accent);
}

.rs-lan-cta-btn:active:not(:disabled) {
  transform: scale(0.98);
}

.rs-lan-cta-btn[data-lan-active="true"] {
  background: var(--rs-success-soft);
  border-color: var(--rs-success);
  color: var(--rs-success);
}

.rs-lan-cta-btn[data-lan-active="true"]:hover:not(:disabled) {
  background: var(--rs-success-soft);
  border-color: var(--rs-success);
  color: var(--rs-success);
}

.rs-lan-cta-dot {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: var(--rs-success);
  flex: 0 0 auto;
}

.rs-lan-cta-dot[hidden] {
  display: none;
}

.rs-btn.rs-ribbon-collapse-btn {
  width: 28px;
  min-width: 28px;
  height: 28px;
  padding: 0;
  flex: 0 0 auto;
}

.rs-ribbon-bar .rs-btn.rs-ribbon-collapse-btn,
.rs-root[data-compact="true"] .rs-btn.rs-ribbon-collapse-btn {
  position: sticky;
  right: 0;
  z-index: 2;
  background: var(--rs-bg-subtle);
  box-shadow: -8px 0 8px var(--rs-bg-subtle);
}

.rs-compact-spacer {
  flex: 1 1 auto;
  min-width: 4px;
}

.rs-ribbon-card {
  display: flex;
  align-items: center;
  gap: 4px;
  min-height: 76px;
  margin: 0 10px 6px 10px;
  padding: 8px 10px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e1);
  overflow: hidden;
}

.rs-ribbon-track {
  display: flex;
  align-items: center;
  gap: 0;
  flex: 1 1 auto;
  min-width: 0;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.rs-ribbon-track::-webkit-scrollbar {
  display: none;
}

.rs-btn.rs-ribbon-nav-btn {
  width: 22px;
  min-width: 22px;
  height: 52px;
  padding: 0;
  flex: 0 0 auto;
  border: 1px solid var(--rs-border);
  background: var(--rs-bg-subtle);
  color: var(--rs-text-secondary);
}

.rs-btn.rs-ribbon-nav-btn.rs-ribbon-tab-nav {
  width: 20px;
  min-width: 20px;
  height: 26px;
  border-color: transparent;
}

.rs-btn.rs-ribbon-nav-btn[hidden] {
  display: none;
}

.rs-btn.rs-ribbon-nav-btn[data-disabled="true"] {
  opacity: 0.35;
  cursor: default;
  pointer-events: none;
}

.rs-ribbon-group {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 60px;
  flex: 0 0 auto;
}

.rs-rb-pair-stack {
  display: inline-flex;
  flex-direction: row;
  align-items: center;
  gap: 4px;
  height: 60px;
  flex: 0 0 auto;
}

.rs-rb-sep {
  width: 1px;
  height: 48px;
  margin: 0 8px;
  background: var(--rs-separator);
  flex: 0 0 auto;
  align-self: center;
}

.rs-btn.rs-rb-tile {
  display: inline-flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-width: 48px;
  height: 60px;
  padding: 5px 6px;
  border-radius: var(--rs-radius-sm);
  flex: 0 0 auto;
}

.rs-rb-tile-icon {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 20px;
  height: 20px;
  flex: 0 0 auto;
}

.rs-rb-tile-label {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 2px;
  font-size: 11px;
  font-weight: 600;
  line-height: 14px;
  white-space: nowrap;
}

.rs-rb-matrix {
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 4px;
  height: 60px;
  flex: 0 0 auto;
}

.rs-rb-row {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 28px;
  flex: 0 0 auto;
}

.rs-btn.rs-rb-icon-cell {
  width: 28px;
  min-width: 28px;
  height: 28px;
  padding: 0;
  flex: 0 0 auto;
}

.rs-btn.rs-rb-swatch {
  width: 32px;
  min-width: 32px;
  height: 28px;
  padding: 2px 4px;
  flex: 0 0 auto;
}

.rs-select.rs-rb-font-family {
  width: 112px;
}

.rs-select.rs-rb-font-size {
  width: 54px;
  padding: 0 18px 0 7px;
}

.rs-select.rs-rb-num-format {
  width: 156px;
}

.rs-select.rs-tb-font-family {
  width: 110px;
}

.rs-select.rs-tb-font-size {
  width: 54px;
  padding: 0 18px 0 7px;
}

.rs-select.rs-tb-num-format {
  width: 132px;
}

.rs-rb-menu-grid {
  display: grid;
  grid-template-columns: repeat(2, max-content);
  gap: 4px;
  align-content: center;
}

.rs-btn.rs-rb-menu-pill {
  width: 100%;
  min-width: 82px;
  height: 28px;
  justify-content: flex-start;
  padding: 0 7px;
  gap: 5px;
  white-space: nowrap;
}

.rs-rb-menu-pill-icon {
  display: inline-flex;
  align-items: center;
  flex: 0 0 auto;
}

.rs-rb-menu-pill-text,
.rs-rb-pill-text {
  flex: 1 1 auto;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  text-align: left;
}

.rs-rb-menu-pill-chev {
  display: inline-flex;
  align-items: center;
  flex: 0 0 auto;
  opacity: 0.72;
}

/* Adaptive Ribbon Density Tiers (medium < 1200px, compact < 890px) */
.rs-toolbar[data-ribbon-density="medium"] .rs-ribbon-card {
  margin: 0 8px 6px 8px;
  padding: 6px 8px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-sep,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-sep {
  margin: 0 4px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-matrix,
.rs-toolbar[data-ribbon-density="medium"] .rs-rb-matrix-row,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-matrix,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-matrix-row {
  gap: 2px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-btn.rs-rb-icon-cell,
.rs-toolbar[data-ribbon-density="compact"] .rs-btn.rs-rb-icon-cell {
  width: 26px;
  height: 26px;
  min-width: 26px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-pair-stack,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-pair-stack {
  flex-direction: column;
  justify-content: center;
  align-items: center;
  gap: 2px;
  height: 56px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile {
  flex-direction: row;
  justify-content: center;
  width: 28px;
  height: 26px;
  min-width: 28px;
  padding: 0;
  gap: 0;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-label,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-label {
  display: none;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-icon,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-icon {
  width: 16px;
  height: 16px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-icon svg,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-pair-stack > .rs-btn.rs-rb-tile .rs-rb-tile-icon svg {
  width: 16px;
  height: 16px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-select.rs-rb-font-family {
  width: 88px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-select.rs-rb-font-size {
  width: 50px;
  padding: 0 16px 0 6px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-select.rs-rb-num-format {
  width: 138px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-rb-menu-grid,
.rs-toolbar[data-ribbon-density="compact"] .rs-rb-menu-grid {
  gap: 2px 4px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-btn.rs-rb-menu-pill {
  min-width: 76px;
  height: 26px;
  padding: 0 6px;
  gap: 4px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-select.rs-rb-page-sel-a {
  width: 120px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-select.rs-rb-page-sel-b {
  width: 132px;
}

.rs-toolbar[data-ribbon-density="medium"] .rs-btn.rs-rb-pill-lg {
  width: 124px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-qat-secondary {
  display: none;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-lan-cta-btn {
  padding: 0 8px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-lan-cta-label {
  display: none;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-ribbon-tab {
  padding: 0 8px;
  font-size: 12px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-ribbon-card {
  margin: 0 8px 6px 8px;
  padding: 6px 6px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-select.rs-rb-font-family {
  width: 88px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-select.rs-rb-font-size {
  width: 50px;
  padding: 0 16px 0 6px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-btn.rs-rb-menu-pill {
  min-width: 74px;
  height: 26px;
  padding: 0 6px;
  gap: 4px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-btn.rs-rb-pill-md {
  width: 100px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-btn.rs-rb-pill-lg {
  width: 112px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-select.rs-rb-page-sel-a {
  width: 88px;
}

.rs-toolbar[data-ribbon-density="compact"] .rs-select.rs-rb-page-sel-b {
  width: 96px;
}

.rs-toolbar[data-ribbon-narrow="true"] .rs-ribbon-bar {
  flex-wrap: wrap;
  height: auto;
  min-height: 66px;
  padding: 2px 8px 0 8px;
  row-gap: 2px;
}

.rs-toolbar[data-ribbon-narrow="true"] .rs-ribbon-right {
  margin-left: auto;
}

.rs-toolbar[data-ribbon-narrow="true"] .rs-ribbon-tabs-shell {
  order: 3;
  flex: 1 0 100%;
  width: 100%;
  height: 32px;
  border-top: 1px solid var(--rs-border);
}

.rs-toolbar[data-ribbon-narrow="true"] .rs-ribbon-tabs {
  height: 32px;
}

.rs-btn.rs-rb-pill-sm {
  width: 88px;
  height: 28px;
  justify-content: flex-start;
  padding: 0 8px;
  gap: 6px;
  white-space: nowrap;
}

.rs-btn.rs-rb-pill-md {
  width: 132px;
  height: 28px;
  justify-content: flex-start;
  padding: 0 8px;
  gap: 6px;
  white-space: nowrap;
}

.rs-btn.rs-rb-pill-lg {
  width: 148px;
  height: 28px;
  justify-content: flex-start;
  padding: 0 8px;
  gap: 6px;
  white-space: nowrap;
}

.rs-select.rs-rb-page-sel-a {
  width: 148px;
}

.rs-select.rs-rb-page-sel-b {
  width: 168px;
}

.rs-select.rs-rb-zoom-select {
  width: 132px;
}

.rs-tb-group {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  flex: 0 0 auto;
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
  padding: 0 22px 0 8px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background-color: var(--rs-bg-surface);
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%236B7280' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 6px center;
  background-size: 12px 12px;
  appearance: none;
  -webkit-appearance: none;
  color: var(--rs-text-primary);
  font-family: var(--rs-font-ui);
  font-size: 12px;
  font-weight: 500;
  line-height: 18px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  cursor: pointer;
  flex: 0 0 auto;
}

:host([theme="dark"]) .rs-select,
.rs-root[data-rs-theme="dark"] .rs-select {
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%239CA3AF' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E");
}

.rs-zoom-select {
  height: 24px;
}

/* Inline Alert Banner & Dialog Error Notice */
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

.rs-error-banner-actions {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  flex: 0 0 auto;
}

.rs-error-banner-actions[hidden] {
  display: none;
}

/* Delayed (> 300ms) Non-Blocking Workbook Loading Overlay */
.rs-loading-overlay {
  position: absolute;
  inset: 0;
  z-index: 40;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 24px;
  background: color-mix(in srgb, var(--rs-grid-bg, var(--rs-surface)) 78%, transparent);
  backdrop-filter: blur(2px);
}
.rs-loading-overlay[hidden] {
  display: none;
}
.rs-loading-card {
  width: min(360px, 100%);
  padding: 16px 18px;
  border-radius: var(--rs-radius-md, 8px);
  border: 1px solid var(--rs-border-strong);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: 0 8px 24px rgba(0, 0, 0, 0.14);
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.rs-loading-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
}
.rs-loading-title {
  font-size: 13px;
  font-weight: 600;
  line-height: 18px;
  color: var(--rs-text-primary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.rs-loading-pct {
  font-size: 12px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  color: var(--rs-text-muted);
  flex: 0 0 auto;
}
.rs-loading-track {
  position: relative;
  height: 6px;
  width: 100%;
  border-radius: 999px;
  background: var(--rs-bg-subtle, rgba(128, 120, 110, 0.18));
  overflow: hidden;
}
.rs-loading-bar {
  height: 100%;
  width: 0%;
  border-radius: 999px;
  background: var(--rs-accent-strong, #2e7de0);
  transition: width 80ms linear;
}
.rs-loading-bar[data-indeterminate="true"] {
  width: 36%;
  animation: rs-loading-slide 1.1s ease-in-out infinite;
}
@keyframes rs-loading-slide {
  0% { transform: translateX(-110%); }
  100% { transform: translateX(310%); }
}
.rs-loading-phase {
  font-size: 12px;
  line-height: 16px;
  color: var(--rs-text-muted);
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

/* Tier 4 Formula Bar (36px compact capsule aligned to exact 12px horizontal axis of .rs-ribbon-card) */
.rs-formula-bar {
  position: relative;
  display: flex;
  align-items: flex-start;
  gap: 8px;
  min-height: 36px;
  padding: 0 12px 6px 12px;
  background: var(--rs-bg-subtle);
  border-bottom: 1px solid var(--rs-border);
}

.rs-root[data-compact="true"] .rs-formula-bar,
.rs-root[data-ribbon-collapsed="true"] .rs-formula-bar {
  padding-top: 6px;
}

.rs-name-box {
  width: 96px;
  height: 30px;
  padding: 0 8px;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-mono);
  font-size: 12.5px;
  font-weight: 600;
  line-height: 20px;
  text-align: center;
  flex: 0 0 auto;
}

.rs-formula-capsule {
  position: relative;
  flex: 1 1 auto;
  min-width: 0;
  min-height: 30px;
  display: flex;
  align-items: stretch;
  border: 1px solid var(--rs-border-control);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-surface);
  transition: border-color var(--rs-duration-hover) var(--rs-ease-out),
              box-shadow var(--rs-duration-hover) var(--rs-ease-out);
}

.rs-formula-capsule:focus-within {
  border-color: var(--rs-accent);
  box-shadow: 0 0 0 2px var(--rs-accent-soft);
}

.rs-fx-badge {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 30px;
  min-height: 28px;
  border-right: 1px solid var(--rs-separator);
  color: var(--rs-text-muted);
  font-family: var(--rs-font-mono);
  font-size: 13.5px;
  font-style: italic;
  font-weight: 600;
  flex: 0 0 auto;
}

.rs-formula-input-wrap {
  position: relative;
  flex: 1 1 auto;
  min-width: 0;
  display: flex;
}

.rs-formula-input {
  width: 100%;
  min-height: 28px;
  max-height: 76px;
  padding: 4px 10px;
  border: 0;
  border-radius: 0 var(--rs-radius-sm) var(--rs-radius-sm) 0;
  background: transparent;
  color: var(--rs-text-primary);
  font-family: var(--rs-font-mono);
  font-size: 13px;
  font-weight: 500;
  line-height: 20px;
  resize: none;
}

.rs-root .rs-formula-input:focus-visible {
  outline: none;
}

.rs-formula-resizer {
  position: absolute;
  left: 0;
  right: 0;
  bottom: 0;
  height: 5px;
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

/* Formula Parameter Hint Tooltip & Colored Reference Chips */
.rs-param-hint {
  position: absolute;
  left: 0;
  top: calc(100% + 4px);
  z-index: 59;
  max-width: min(480px, 92vw);
  padding: 6px 10px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e2);
  pointer-events: none;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-param-hint[hidden] {
  display: none;
}

.rs-param-sig {
  font-family: var(--rs-font-mono);
  font-size: 12px;
  line-height: 18px;
  color: var(--rs-text-primary);
  word-break: break-word;
}

.rs-param-active {
  padding: 1px 4px;
  border-radius: 4px;
  background: var(--rs-accent-soft);
  color: var(--rs-accent-text);
  font-weight: 700;
}

.rs-param-desc {
  margin-top: 2px;
  font-size: 11px;
  line-height: 16px;
  color: var(--rs-text-secondary);
}

.rs-formula-refs-bar {
  position: absolute;
  left: 116px;
  top: 100%;
  z-index: 58;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 4px;
  width: fit-content;
  max-width: calc(100% - 132px);
  padding: 2px 8px 3px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-top: 0;
  border-radius: 0 0 var(--rs-radius-md) var(--rs-radius-md);
  box-shadow: var(--rs-shadow-e1);
}

.rs-formula-refs-bar[hidden] {
  display: none;
}

.rs-formula-status-badge {
  display: inline-flex;
  align-items: center;
  align-self: center;
  flex-shrink: 0;
  max-width: 320px;
  height: 22px;
  margin: 2px 6px 2px 0;
  padding: 0 8px;
  border-radius: 4px;
  border: 1px solid #d97706;
  background: rgba(245, 158, 11, 0.12);
  color: #92400e;
  font-size: 11px;
  font-weight: 500;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

:host([theme="dark"]) .rs-formula-status-badge,
.rs-root[data-rs-theme="dark"] .rs-formula-status-badge {
  border-color: #f59e0b;
  background: rgba(245, 158, 11, 0.18);
  color: #fcd34d;
}

.rs-formula-status-badge[hidden] {
  display: none;
}

.rs-stale-chip {
  display: inline-flex;
  align-items: center;
  height: 20px;
  padding: 0 7px;
  border-radius: 4px;
  border: 1px solid #d97706;
  background: rgba(245, 158, 11, 0.12);
  color: #92400e;
  font-size: 11px;
  font-weight: 500;
  white-space: nowrap;
}

:host([theme="dark"]) .rs-stale-chip,
.rs-root[data-rs-theme="dark"] .rs-stale-chip {
  border-color: #f59e0b;
  background: rgba(245, 158, 11, 0.18);
  color: #fcd34d;
}

.rs-stale-chip[hidden] {
  display: none;
}

.rs-formula-ref-chip {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 20px;
  padding: 0 8px;
  border: 1px solid var(--rs-border);
  border-radius: 999px;
  background: var(--rs-bg-subtle);
  color: var(--rs-text-primary);
  font-family: var(--rs-font-mono);
  font-size: 11px;
  font-weight: 600;
  cursor: pointer;
}

.rs-formula-ref-chip:hover {
  background: var(--rs-bg-hover);
}

.rs-formula-ref-dot {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  flex: 0 0 auto;
}

/* Local Filter View Active Indicator Bar */
.rs-filter-view-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  min-height: 32px;
  padding: 4px 12px;
  background: var(--rs-accent-soft);
  color: var(--rs-accent-text);
  border-bottom: 1px solid var(--rs-border);
  font-size: 12px;
  font-weight: 600;
}

.rs-filter-view-bar[hidden] {
  display: none;
}

.rs-filter-view-info {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.rs-filter-view-meta {
  font-weight: 400;
  color: var(--rs-text-secondary);
}

/* Find & Replace Floating Bar */
.rs-find-bar {
  position: absolute;
  top: 8px;
  right: 22px;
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
  font-size: 13.5px;
  line-height: 20px;
  border-radius: 2px;
  caret-color: transparent;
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
  min-width: 160px;
  flex: 1 1 auto;
  overflow-x: auto;
  scrollbar-width: none;
}

.rs-tabs-strip > .rs-btn {
  flex: 0 0 auto;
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
  font-weight: 500;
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
  flex: 0 1 auto;
  min-width: 0;
  font-size: 12px;
  font-weight: 500;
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
  gap: 4px;
  flex: 0 1 auto;
  min-width: 0;
  overflow-x: auto;
  scrollbar-width: none;
}

.rs-agg-group[hidden] {
  display: none;
}

.rs-agg-text {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.rs-agg-item {
  display: inline-flex;
  align-items: center;
  gap: 3px;
  height: 22px;
  padding: 0 6px;
  border: 1px solid transparent;
  border-radius: var(--rs-radius-sm);
  background: transparent;
  color: var(--rs-text-secondary);
  font-family: var(--rs-font-ui);
  font-size: 11px;
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color var(--rs-duration-hover) var(--rs-ease-out),
              color var(--rs-duration-hover) var(--rs-ease-out);
}

.rs-agg-item:hover {
  background: var(--rs-bg-hover);
  color: var(--rs-text-primary);
  border-color: var(--rs-border);
}

.rs-agg-item:active {
  background: var(--rs-bg-active);
}

.rs-agg-item strong {
  color: var(--rs-text-primary);
  font-weight: 600;
}

.rs-sync-chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  flex: 0 0 auto;
  height: 22px;
  padding: 0 8px;
  border-radius: var(--rs-radius-sm);
  font-size: 11px;
  font-weight: 600;
  white-space: nowrap;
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

/* Context Menu & Toolbar Dropdowns (min-width 188px, 32px item height, 10px outer / 6px inner radius — docs/DESIGN.md §4.2) */
.rs-context-menu,
.rs-menu-popup {
  position: absolute;
  z-index: 70;
  min-width: 188px;
  max-height: min(calc(100vh - 80px), calc(100% - 16px));
  overflow-y: auto;
  padding: 4px;
  background: var(--rs-bg-surface);
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-menu);
  box-shadow: var(--rs-shadow-e2);
  transform-origin: top left;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-menu-check {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 16px;
  height: 16px;
  color: var(--rs-accent-text);
  flex: 0 0 auto;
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
  background: var(--rs-bg-active);
}

.rs-filter-color-text-btn[aria-pressed='true'] {
  border-color: var(--rs-accent-strong);
  background: var(--rs-accent-soft);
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
  display: flex;
  flex-direction: column;
  max-width: min(320px, calc(100% - 12px));
  max-height: min(296px, calc(100% - 16px));
  padding: 6px;
  gap: 6px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-surface);
  color: var(--rs-text-primary);
  box-shadow: var(--rs-shadow-e2);
  font-family: var(--rs-font-ui);
  font-size: 13px;
  animation: rs-popup-in var(--rs-duration-popup-in) var(--rs-ease-out);
}

.rs-root .rs-list-popup:focus-visible {
  outline: none;
}

.rs-root:has(.rs-list-popup) .rs-cell-message {
  visibility: hidden;
}

.rs-list-search-wrap {
  position: relative;
  display: flex;
  align-items: center;
  flex: 0 0 auto;
}

.rs-list-search {
  width: 100%;
  height: 28px;
  padding: 0 26px 0 8px;
  font-size: 12px;
}

.rs-list-clear-btn {
  position: absolute;
  right: 4px;
  width: 20px;
  height: 20px;
  min-width: 20px;
  padding: 0;
}

.rs-list-clear-btn[hidden] {
  display: none;
}

.rs-list-items {
  display: flex;
  flex-direction: column;
  gap: 2px;
  overflow-y: auto;
  max-height: 224px;
}

.rs-list-option {
  display: flex;
  align-items: center;
  min-height: 28px;
  padding: 3px 6px;
  border-radius: var(--rs-radius-sm);
  line-height: 20px;
  cursor: pointer;
  user-select: none;
}

.rs-list-option:hover,
.rs-list-option-active {
  background: var(--rs-bg-hover);
}

.rs-list-option[aria-selected="true"] {
  background: var(--rs-accent-soft);
}

.rs-dv-chip {
  display: inline-flex;
  align-items: center;
  max-width: 100%;
  padding: 1px 9px;
  border: 1px solid transparent;
  border-radius: 999px;
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.rs-list-match {
  background: transparent;
  color: inherit;
  text-decoration: underline;
  text-decoration-thickness: 2px;
  text-underline-offset: 2px;
  font-weight: 700;
}

.rs-list-empty {
  padding: 10px 8px;
  font-size: 12px;
  color: var(--rs-text-muted);
  text-align: center;
}

/* Smart Data Cleanup, Column Stats & Filter Views Modals */
.rs-cleanup-meta,
.rs-stats-scope,
.rs-fv-range-hint {
  font-size: 12px;
  font-weight: 600;
  color: var(--rs-text-secondary);
}

.rs-cleanup-feedback {
  margin: 0;
  padding: 6px 10px;
  border-radius: var(--rs-radius-sm);
  background: var(--rs-success-soft);
  color: var(--rs-success);
  font-size: 12px;
  font-weight: 600;
}

.rs-cleanup-feedback[hidden] {
  display: none;
}

.rs-cleanup-clean {
  padding: 12px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-success-soft);
  color: var(--rs-success);
  font-size: 13px;
  font-weight: 600;
}

.rs-cleanup-list,
.rs-fv-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.rs-cleanup-row,
.rs-fv-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 10px 12px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-subtle);
}

.rs-fv-row[data-active="true"] {
  border-color: var(--rs-accent);
  background: var(--rs-accent-soft);
}

.rs-cleanup-info,
.rs-fv-info {
  display: flex;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
  flex: 1 1 auto;
}

.rs-cleanup-info strong,
.rs-fv-title-line strong {
  font-size: 13px;
  font-weight: 600;
  color: var(--rs-text-primary);
}

.rs-cleanup-info span,
.rs-fv-meta {
  font-size: 12px;
  color: var(--rs-text-secondary);
}

.rs-cleanup-actions,
.rs-fv-actions {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  flex: 0 0 auto;
}

.rs-cleanup-count {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 28px;
  height: 22px;
  padding: 0 8px;
  border-radius: 999px;
  background: var(--rs-warning-soft);
  color: var(--rs-warning);
  font-size: 12px;
  font-weight: 700;
}

.rs-cleanup-count[data-zero="true"] {
  background: var(--rs-bg-hover);
  color: var(--rs-text-muted);
}

.rs-fv-create-box {
  padding: 10px 12px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-md);
  background: var(--rs-bg-subtle);
}

.rs-fv-title-line {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
}

.rs-fv-active-badge {
  display: inline-flex;
  align-items: center;
  height: 18px;
  padding: 0 6px;
  border-radius: 999px;
  background: var(--rs-accent-strong);
  color: var(--rs-on-accent);
  font-size: 11px;
  font-weight: 600;
}

.rs-stats-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(112px, 1fr));
  gap: 8px;
}

.rs-stats-grid-3col {
  grid-template-columns: repeat(3, minmax(0, 1fr));
}

.rs-stats-grid-4col {
  grid-template-columns: repeat(4, minmax(0, 1fr));
}

.rs-stats-card {
  display: flex;
  flex-direction: column;
  gap: 2px;
  padding: 8px 10px;
  border: 1px solid var(--rs-border);
  border-radius: var(--rs-radius-sm);
  background: var(--rs-bg-subtle);
}

.rs-stats-label {
  font-size: 11px;
  color: var(--rs-text-muted);
}

.rs-stats-value {
  font-size: 14px;
  font-weight: 600;
  color: var(--rs-text-primary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.rs-stats-types {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.rs-stats-type-pill {
  padding: 2px 8px;
  border: 1px solid var(--rs-border);
  border-radius: 999px;
  background: var(--rs-bg-surface);
  color: var(--rs-text-secondary);
  font-size: 11px;
  font-weight: 600;
}

.rs-stats-chart-head {
  font-size: 12px;
  font-weight: 600;
  color: var(--rs-text-label);
}

.rs-stats-bars {
  display: flex;
  flex-direction: column;
  gap: 6px;
  max-height: 220px;
  overflow-y: auto;
  padding-right: 4px;
}

.rs-stats-bar-row {
  display: grid;
  grid-template-columns: minmax(80px, 140px) 1fr auto;
  align-items: center;
  gap: 8px;
  font-size: 12px;
}

.rs-stats-bar-label {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  color: var(--rs-text-primary);
}

.rs-stats-bar-track {
  height: 10px;
  border-radius: 999px;
  background: var(--rs-bg-hover);
  overflow: hidden;
}

.rs-stats-bar-fill {
  height: 100%;
  border-radius: 999px;
  background: var(--rs-accent-strong);
}

.rs-stats-bar-metric {
  color: var(--rs-text-secondary);
  font-size: 11px;
  white-space: nowrap;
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

.rs-notice[data-tone="error"] {
  background: var(--rs-error-soft);
  color: var(--rs-error);
  border-color: var(--rs-error);
  font-weight: 600;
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

/* 1280px..1360px compact density preserving exact Row 1 == Row 2 matrix parity (220px == 220px) */
@media (max-width: 1360px) {
  .rs-rb-sep {
    margin: 0 6px;
  }
  .rs-btn.rs-rb-tile {
    min-width: 46px;
    padding: 6px 5px;
  }
  .rs-select.rs-rb-font-family {
    width: 104px;
  }
  .rs-btn.rs-rb-swatch {
    width: 28px;
    min-width: 28px;
    padding: 2px 3px;
  }
}

/* Touch targets & iOS Safari zoom prevention (Mobile 44x44px hit targets) */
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

@media (max-width: 768px) and (pointer: coarse) {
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
  .rs-ribbon-bar {
    height: 44px;
    min-height: 44px;
    padding: 0 8px;
  }
  .rs-ribbon-card {
    margin: 0 8px 4px 8px;
    padding: 6px 8px;
  }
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
  .rs-root[data-compact="true"] .rs-btn {
    min-width: 44px;
    min-height: 44px;
    height: 44px;
    flex: 0 0 auto;
  }
  .rs-root[data-compact="true"] .rs-select,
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

.rs-save-warning-dialog {
  width: min(500px, calc(100vw - 32px));
}
.rs-save-warning-lead {
  margin: 0 0 12px;
  font-size: 13px;
  line-height: 20px;
  color: var(--rs-text-primary);
}
.rs-save-warning-list {
  margin: 0 0 12px;
  padding: 10px 14px 10px 28px;
  border-radius: 8px;
  border: 1px solid rgba(180, 83, 9, 0.28);
  background: rgba(245, 158, 11, 0.08);
  color: var(--rs-text-primary);
  font-size: 13px;
  line-height: 20px;
}
.rs-save-warning-list li + li {
  margin-top: 6px;
}
.rs-save-warning-hint {
  margin: 0;
  font-size: 12px;
  line-height: 18px;
  color: var(--rs-text-secondary);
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
