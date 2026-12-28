/**
 * RSpreadsheet Standalone Desktop UI Bridge (`apps/desktop/ui/desktop-bridge.js`)
 *
 * Connects the Warm Stone multi-tab Desktop shell + `<r-spreadsheet>` (`@rspreadsheet/core` +
 * `@rspreadsheet/wasm` 313 Excel 365 functions + `@rspreadsheet/collab` LAN CRDT) to the native
 * Rust `wry`/`tao` host over `window.ipc.postMessage(JSON.stringify(...))` and zero-copy
 * WebView2 `CoreWebView2SharedBuffer` (`sharedbufferreceived`), with automatic Web-Colleague
 * join fallback when opened over `http://<lan-ip>:<port>/s/<room>`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  WasmBackendAdapter,
  defineSpreadsheetElement,
  formatCollabProtocolMismatchError,
  getChromeMessages,
} from '@rspreadsheet/core';
import { LanCollabClient } from '@rspreadsheet/collab';

const DESKTOP_LOCALE_STORAGE_KEY = 'rs-desktop-locale';

function normalizeDesktopLocale(raw) {
  const value = String(raw || '').trim().toLowerCase();
  if (value.startsWith('zh')) return 'zh-CN';
  if (value.startsWith('en')) return 'en-US';
  return 'vi-VN';
}

const DESKTOP_MESSAGES = {
  'vi-VN': {
    tabsAria: 'Các bảng tính đang mở',
    newTabTitle: 'Tạo bảng tính mới (Ctrl+N)',
    newTabAria: 'Tạo bảng tính mới',
    actionsAria: 'Thao tác tệp và cộng tác',
    openTitle: 'Mở tệp .xlsx, .xls, .csv (Ctrl+O)',
    openLabel: 'Mở tệp',
    saveTitle: 'Lưu bảng tính (Ctrl+S)',
    saveLabel: 'Lưu',
    saveAsTitle: 'Lưu thành tệp mới .xlsx hoặc .csv (Ctrl+Shift+S)',
    saveAsLabel: 'Lưu thành...',
    printTitle: 'Thiết lập trang in và xuất PDF Vector (Ctrl+P)',
    printLabel: 'In & PDF',
    lanTitle: 'Chia sẻ cộng tác trực tiếp trong mạng LAN',
    lanLabel: 'Chia sẻ LAN',
    lanSharing: (n) => `Đang chia sẻ (${n})`,
    localeAria: 'Ngôn ngữ',
    themeTitle: 'Chuyển chế độ Sáng / Tối',
    recoveryTitle: 'Bản sao tự động chưa lưu:',
    recoveryDefault: 'Phát hiện dữ liệu từ phiên làm việc trước.',
    recoveryRestore: 'Khôi phục',
    recoveryDiscard: 'Bỏ qua',
    recoverySummary: (title, count) =>
      `"${title}" (${count} bản chưa lưu trong %LOCALAPPDATA%\\RSpreadsheet\\recovery).`,
    lanRecoveryBannerAria: 'Khôi phục phiên cộng tác LAN',
    lanRecoveryTitle: 'Nhật ký phiên cộng tác LAN chưa đóng:',
    lanRecoveryDefault: 'Phát hiện nhật ký phiên cộng tác LAN còn sót từ lần chạy trước.',
    lanRecoveryRestore: 'Khôi phục ra bản mới',
    lanRecoveryDiscard: 'Bỏ qua & dọn',
    lanRecoverySummary: (title, count, corrupt) =>
      corrupt
        ? `"${title}" (nhật ký phiên LAN bị hỏng — chọn "Bỏ qua & dọn" để xóa ${count} phiên sót).`
        : `"${title}" (${count} nhật ký phiên LAN chưa đóng — khôi phục sang thẻ mới, không ghi đè tệp gốc).`,
    lanRestoredToast: (title) =>
      `Đã khôi phục phiên LAN "${title}" sang thẻ mới. Chọn "Lưu thành..." để lưu ra tệp riêng.`,
    lanDiscardedToast: 'Đã bỏ qua và dọn nhật ký phiên LAN còn sót.',
    errLanRestore: 'Không khôi phục được nhật ký phiên cộng tác LAN.',
    errLanDiscard: 'Không dọn được nhật ký phiên cộng tác LAN.',
    errCorruptLanRecovery: 'Nhật ký phiên cộng tác LAN bị hỏng. Chọn "Bỏ qua & dọn" để xóa thư mục sót.',
    errInvalidLanSession: 'Phiên khôi phục LAN không hợp lệ hoặc đang hoạt động.',
    lanDialogTitle: 'Chia sẻ cộng tác mạng LAN',
    lanInactiveDesc:
      'Máy chủ cộng tác đang tắt (0 cổng mạng mở). Bấm "Bật chia sẻ LAN" để mở phòng đồng bộ thời gian thực ngay trên máy này kèm mã PIN 6 số bảo vệ.',
    close: 'Đóng',
    cancel: 'Hủy',
    collapse: 'Thu gọn',
    closeDialogAria: 'Đóng hộp thoại',
    recoveryBannerAria: 'Khôi phục bản sao tự động',
    lanQrAria: 'Mã QR địa chỉ phòng LAN',
    printPreviewAria: 'Xem trước trang in',
    printPreviewTitle: 'Xem trước bản in Vector',
    paperA4: 'A4 (210 × 297 mm)',
    paperLetter: 'Letter (215,9 × 279,4 mm)',
    paperA3: 'A3 (297 × 420 mm)',
    paperLegal: 'Legal (215,9 × 355,6 mm)',
    printFooterTemplate: 'Trang &P / &N',
    lanStart: 'Bật chia sẻ LAN',
    lanUrlLabel: 'Địa chỉ mở trên trình duyệt người tham gia',
    copy: 'Sao chép',
    lanPinLabel: 'Mã PIN phiên (6 chữ số)',
    copyPin: 'Sao chép PIN',
    lanPeerSummary: (peers) => `Đang mở trên mạng nội bộ · ${peers} kết nối đang hoạt động`,
    lanStop: 'Dừng chia sẻ & Lưu .xlsx',
    printDialogTitle: 'Thiết lập trang in & Xuất PDF Vector',
    paperSize: 'Khổ giấy',
    orientation: 'Hướng giấy',
    portrait: 'Dọc (Portrait)',
    landscape: 'Ngang (Landscape)',
    fitMode: 'Co giãn vừa trang',
    fitColumns: 'Vừa tất cả cột trên 1 trang',
    fitSheet: 'Vừa toàn bộ trang tính trên 1 trang',
    fitActual: 'Kích thước gốc (100%)',
    repeatRows: 'Lặp dòng tiêu đề ở đầu mỗi trang',
    printGridlines: 'In đường kẻ lưới ô',
    printHeadings: 'In tiêu đề dòng/cột (A, B, C / 1, 2, 3)',
    printNote:
      'Bản in và tệp PDF luôn xuất nền giấy trắng chữ đen sắc nét dạng vector, tách biệt hoàn toàn với chế độ Tối trên màn hình.',
    systemPrint: 'In hệ thống...',
    exportPdf: 'Xuất PDF Vector...',
    joinTitle: 'Tham gia bảng tính mạng LAN',
    joinNameLabel: 'Tên hiển thị trên con trỏ',
    joinNamePlaceholder: 'Ví dụ: Nguyễn Văn A',
    joinPinLabel: 'Mã PIN phiên (6 chữ số)',
    joinSubmit: 'Kết nối phòng',
    dirtyTooltip: 'Có thay đổi chưa lưu',
    closeTabAria: (title) => `Đóng thẻ ${title}`,
    confirmCloseTab: (title) =>
      `Bảng tính "${title}" có thay đổi chưa lưu. Đóng thẻ này và bỏ các thay đổi chưa lưu?`,
    confirmCloseApp: (count, names, extra) =>
      `Có ${count} bảng tính chưa lưu (${names}${extra}). Bản sao tự động đã được lưu tại thư mục phục hồi. Đóng ứng dụng ngay bây giờ?`,
    confirmCloseExtra: (n) => ` và ${n} bảng tính khác`,
    confirmCloseFallback: 'Có thay đổi chưa lưu trong bảng tính. Đóng ứng dụng ngay bây giờ?',
    savedToast: (title) => `Đã lưu "${title}".`,
    defaultWorkbookName: 'bảng tính',
    errSwitchTab: 'Không chuyển được thẻ tài liệu.',
    errCloseTab: 'Không đóng được thẻ tài liệu.',
    errNewTab: 'Không tạo được bảng tính mới.',
    errOpenFile: 'Không mở được tệp.',
    errFileTooLarge: (actualMib, maxMib) =>
      `Tệp quá lớn (${actualMib} MiB), vượt giới hạn tối đa ${maxMib} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng không dùng, sau đó mở lại.`,
    errDecompressionLimit: (maxMib) =>
      `Dữ liệu giải nén của tệp vượt quá giới hạn tối đa ${maxMib} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.`,
    errSaveFile: 'Không lưu được tệp bảng tính.',
    errEncryptedFile:
      'Tệp đang được bảo vệ bằng mật khẩu hoặc đã mã hóa. Gỡ mật khẩu trong Excel trước khi mở lại.',
    errCorruptFile:
      'Tệp bảng tính bị hỏng hoặc cấu trúc XML/ZIP không hợp lệ. Kiểm tra lại tệp gốc và thử mở lại.',
    errEmptyFile: 'Tệp trống (0 byte), không có dữ liệu bảng tính để mở.',
    errUnsupportedFormat: 'Định dạng tệp không được hỗ trợ. Chỉ hỗ trợ tệp .xlsx, .xls và .csv.',
    errFormatGeneric: 'Không đọc được nội dung bảng tính. Kiểm tra định dạng tệp và thử lại.',
    errFileIo: (fileName) =>
      fileName
        ? `Không đọc/ghi được tệp "${fileName}". Kiểm tra quyền truy cập hoặc đóng tệp ở ứng dụng khác rồi thử lại.`
        : 'Không đọc/ghi được tệp. Kiểm tra quyền truy cập hoặc đóng tệp ở ứng dụng khác rồi thử lại.',
    errSaveAsRequired: (format) =>
      format === 'xls'
        ? 'Tệp .xls cổ điển không ghi đè trực tiếp được. Chọn "Lưu thành..." để lưu sang định dạng .xlsx.'
        : 'Bảng tính này cần chọn đường dẫn mới. Dùng "Lưu thành..." để lưu tệp.',
    errForbiddenTempDir:
      'Không được lưu tệp dữ liệu bền vững trong thư mục tạm (%TEMP%). Chọn thư mục khác trên máy.',
    errMissingAppDataEnv:
      'Không xác định được thư mục dữ liệu người dùng (%LOCALAPPDATA%). Kiểm tra biến môi trường hệ thống.',
    errTabNotFound: (tabId) =>
      tabId ? `Không tìm thấy thẻ tài liệu #${tabId}. Chọn một thẻ đang mở.` : 'Không tìm thấy thẻ tài liệu đang chọn.',
    errCorruptRecovery: (tabId) =>
      tabId
        ? `Bản sao phục hồi của thẻ #${tabId} bị hỏng. Mở lại tệp gốc để tiếp tục.`
        : 'Bản sao phục hồi bị hỏng. Mở lại tệp gốc để tiếp tục.',
    errPrintBusy: 'Đang thực hiện thao tác in hoặc xuất PDF khác. Chờ hoàn tất rồi thử lại.',
    errDialogSpawn: 'Không mở được hộp thoại hệ thống. Thử lại sau.',
    errIpcOffline: 'Chế độ trình duyệt web không có kênh IPC Desktop gốc.',
    errIpcTimeout: (method) => `Quá thời gian phản hồi cho thao tác "${method}".`,
    errIpcGeneric: 'Không thực hiện được yêu cầu với ứng dụng Desktop.',
    errXlsLoader: 'Không nạp được bộ giải mã tệp .xls.',
    saveWarningTitle: 'Cảnh báo mất dữ liệu khi lưu .xlsx',
    saveWarningLead:
      'Tệp này có thành phần mà RSpreadsheet chưa lưu lại được. Ghi đè lên tệp gốc sẽ làm mất các mục sau:',
    saveWarningSheetProtection: (count, sheets) =>
      `Bảo vệ trang tính (${count} trang tính: ${sheets}) — cấu hình bảo vệ gốc vẫn được giữ khi lưu .xlsx`,
    saveWarningExternalFormulas: (count, sheets) =>
      `Công thức tham chiếu tệp ngoài (${count} công thức trên ${sheets}) — công thức gốc và giá trị lưu sẵn vẫn được giữ khi lưu .xlsx`,
    saveWarningControls: (count, sheets) =>
      `Điều khiển biểu mẫu / ActiveX (${count} điều khiển trên ${sheets}) — sẽ bị xóa`,
    saveWarningOleObjects: (count, sheets) =>
      `Đối tượng nhúng OLE (${count} đối tượng trên ${sheets}) — sẽ bị xóa`,
    saveWarningUnshiftedFormulas: (count, sheets) =>
      `Công thức chưa cập nhật tham chiếu (${count} công thức trên ${sheets}) — kiểm tra lại sau khi chèn/xóa dòng hoặc cột`,
    saveWarningHint:
      'Chọn "Lưu bản khác" để giữ nguyên tệp gốc, hoặc "Tiếp tục" để ghi đè.',
    saveWarningSaveAs: 'Lưu bản khác',
    saveWarningContinue: 'Tiếp tục',
    errSaveRecovery:
      'Không lưu được bản sao phục hồi của thẻ hiện tại trước khi chuyển thẻ. Bấm Lưu (Ctrl+S) để tránh mất dữ liệu.',
    errLanReconnect:
      'Không kết nối lại được phiên cộng tác LAN của thẻ này. Mở hộp thoại Chia sẻ LAN để kiểm tra kết nối.',
    errAutosaveRecovery:
      'Lưu bản sao phục hồi tự động gặp lỗi liên tiếp. Dùng Lưu (Ctrl+S) để bảo toàn dữ liệu.',
    errInvalidLanRoomUrl: 'Địa chỉ phòng cộng tác LAN không hợp lệ.',
    errCopyClipboard: 'Không sao chép được vào bộ nhớ tạm. Chọn nội dung và sao chép thủ công (Ctrl+C).',
    printEscapeRegion: 'Điều khiển chế độ in',
    printEscapeText:
      'Chế độ trang in giấy trắng đang hiển thị. Sau khi hoàn tất hoặc hủy hộp thoại in, nhấn Esc hoặc bấm nút bên phải để quay lại bảng tính.',
    printExitBtn: 'Quay lại bảng tính (Esc)',
    pdfExported: (p) => `Đã xuất PDF Vector: ${p}`,
    errExportPdf: 'Không xuất được tệp PDF.',
    errBrowserPrint: 'Không mở được hộp thoại in của trình duyệt.',
    errSystemPrint: 'Không mở được hộp thoại in hệ thống.',
    hostDisplayName: 'Chủ phòng (Desktop)',
    lanStarted: 'Đã bật máy chủ chia sẻ mạng LAN kèm mã PIN 6 số.',
    errLanStart: 'Không bật được máy chủ chia sẻ LAN.',
    lanStopped: 'Đã dừng chia sẻ LAN và lưu tệp .xlsx nguyên tử.',
    errLanStop: 'Không dừng được máy chủ chia sẻ LAN.',
    errGenericApp: 'Đã xảy ra lỗi trên ứng dụng.',
    errSharedBuf: 'Không nạp được dữ liệu bảng tính từ bộ đệm chia sẻ.',
    copiedLanUrl: 'Đã sao chép địa chỉ phòng chia sẻ LAN.',
    copiedLanPin: 'Đã sao chép mã PIN 6 số.',
    restoredToast: (title) => `Đã khôi phục "${title}". Bấm Lưu để ghi tệp chính thức.`,
    errRestore: 'Không khôi phục được bản sao tự động.',
    lanRoomTitle: (id) => `Phòng LAN: ${id}`,
    colleagueDefault: 'Người tham gia',
    joinedLan: (id) => `Đã kết nối phòng cộng tác "${id}".`,
    errJoinLan: 'Mã PIN không đúng hoặc phòng đã đóng. Kiểm tra lại mã PIN 6 số.',
    errBootstrap: (msg) => `Không khởi tạo được giao diện bảng tính: ${msg}`,
  },
  'en-US': {
    tabsAria: 'Open spreadsheets',
    newTabTitle: 'New spreadsheet (Ctrl+N)',
    newTabAria: 'New spreadsheet',
    actionsAria: 'File and collaboration actions',
    openTitle: 'Open .xlsx, .xls, .csv file (Ctrl+O)',
    openLabel: 'Open',
    saveTitle: 'Save workbook (Ctrl+S)',
    saveLabel: 'Save',
    saveAsTitle: 'Save as new .xlsx or .csv file (Ctrl+Shift+S)',
    saveAsLabel: 'Save As...',
    printTitle: 'Page setup and vector PDF export (Ctrl+P)',
    printLabel: 'Print & PDF',
    lanTitle: 'Live LAN collaboration sharing',
    lanLabel: 'LAN Share',
    lanSharing: (n) => `Sharing (${n})`,
    localeAria: 'Language',
    themeTitle: 'Toggle Light / Dark theme',
    recoveryTitle: 'Unsaved autosave copy:',
    recoveryDefault: 'Recovered data from a previous session.',
    recoveryRestore: 'Restore',
    recoveryDiscard: 'Discard',
    recoverySummary: (title, count) =>
      `"${title}" (${count} unsaved recovery file(s) in %LOCALAPPDATA%\\RSpreadsheet\\recovery).`,
    lanRecoveryBannerAria: 'LAN collaboration session recovery',
    lanRecoveryTitle: 'Unclosed LAN collaboration log:',
    lanRecoveryDefault: 'Leftover LAN collaboration logs were found from a previous run.',
    lanRecoveryRestore: 'Restore as New Copy',
    lanRecoveryDiscard: 'Discard & Clean',
    lanRecoverySummary: (title, count, corrupt) =>
      corrupt
        ? `"${title}" (corrupt LAN log — choose "Discard & Clean" to remove ${count} leftover session(s)).`
        : `"${title}" (${count} unclosed LAN session(s) — restores into a new unsaved tab without overwriting the original file).`,
    lanRestoredToast: (title) =>
      `Restored LAN session "${title}" into a new tab. Use "Save As..." to save to a separate file.`,
    lanDiscardedToast: 'Discarded and cleaned leftover LAN session log.',
    errLanRestore: 'Could not restore leftover LAN collaboration session.',
    errLanDiscard: 'Could not clean leftover LAN collaboration session.',
    errCorruptLanRecovery: 'Leftover LAN collaboration log is corrupt. Choose "Discard & Clean" to remove it.',
    errInvalidLanSession: 'Invalid or active LAN recovery session.',
    lanDialogTitle: 'LAN Collaboration Sharing',
    lanInactiveDesc:
      'Collaboration server is off (0 open ports). Click "Start LAN Share" to open a live room on this machine protected by a 6-digit PIN.',
    close: 'Close',
    cancel: 'Cancel',
    collapse: 'Minimize',
    closeDialogAria: 'Close dialog',
    recoveryBannerAria: 'Crash recovery banner',
    lanQrAria: 'LAN room URL QR code',
    printPreviewAria: 'Print preview',
    printPreviewTitle: 'Vector print preview',
    paperA4: 'A4 (210 × 297 mm)',
    paperLetter: 'Letter (215.9 × 279.4 mm)',
    paperA3: 'A3 (297 × 420 mm)',
    paperLegal: 'Legal (215.9 × 355.6 mm)',
    printFooterTemplate: 'Page &P / &N',
    lanStart: 'Start LAN Share',
    lanUrlLabel: 'Browser URL for teammates',
    copy: 'Copy',
    lanPinLabel: 'Session PIN (6 digits)',
    copyPin: 'Copy PIN',
    lanPeerSummary: (peers) => `Live on local network · ${peers} active connection(s)`,
    lanStop: 'Stop Sharing & Save .xlsx',
    printDialogTitle: 'Print Setup & Vector PDF Export',
    paperSize: 'Paper size',
    orientation: 'Orientation',
    portrait: 'Portrait',
    landscape: 'Landscape',
    fitMode: 'Page scaling',
    fitColumns: 'Fit all columns on 1 page',
    fitSheet: 'Fit entire sheet on 1 page',
    fitActual: 'Actual size (100%)',
    repeatRows: 'Repeat header rows on each page',
    printGridlines: 'Print gridlines',
    printHeadings: 'Print row/column headings (A, B, C / 1, 2, 3)',
    printNote:
      'Printed pages and PDF files always render crisp vector dark ink on white paper, independent of screen Dark Mode.',
    systemPrint: 'System Print...',
    exportPdf: 'Export Vector PDF...',
    joinTitle: 'Join LAN Spreadsheet',
    joinNameLabel: 'Cursor display name',
    joinNamePlaceholder: 'e.g. Alex Chen',
    joinPinLabel: 'Session PIN (6 digits)',
    joinSubmit: 'Join Room',
    dirtyTooltip: 'Unsaved changes',
    closeTabAria: (title) => `Close tab ${title}`,
    confirmCloseTab: (title) =>
      `Workbook "${title}" has unsaved changes. Close this tab and discard unsaved changes?`,
    confirmCloseApp: (count, names, extra) =>
      `${count} unsaved workbook(s) (${names}${extra}). Autosave copies were written to recovery storage. Close the app now?`,
    confirmCloseExtra: (n) => ` and ${n} more`,
    confirmCloseFallback: 'There are unsaved workbook changes. Close the app now?',
    savedToast: (title) => `Saved "${title}".`,
    defaultWorkbookName: 'workbook',
    errSwitchTab: 'Could not switch document tab.',
    errCloseTab: 'Could not close document tab.',
    errNewTab: 'Could not create a new workbook.',
    errOpenFile: 'Could not open file.',
    errFileTooLarge: (actualMib, maxMib) =>
      `File is too large (${actualMib} MiB), exceeding the ${maxMib} MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.`,
    errDecompressionLimit: (maxMib) =>
      `Unpacked workbook data exceeds the ${maxMib} MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.`,
    errSaveFile: 'Could not save workbook.',
    errEncryptedFile:
      'This workbook is password-protected or encrypted. Remove encryption in Excel before opening.',
    errCorruptFile:
      'The spreadsheet file is corrupted or has invalid ZIP/XML structure. Verify the file and try again.',
    errEmptyFile: 'The file is empty (0 bytes) and cannot be opened.',
    errUnsupportedFormat: 'Unsupported file format. Please open an .xlsx, .xls, or .csv file.',
    errFormatGeneric: 'Could not read spreadsheet content. Check the file format and try again.',
    errFileIo: (fileName) =>
      fileName
        ? `Could not read or write "${fileName}". Check file permissions or close it in other apps and retry.`
        : 'Could not read or write the file. Check permissions or close it in other apps and retry.',
    errSaveAsRequired: (format) =>
      format === 'xls'
        ? 'Legacy .xls files cannot be overwritten directly. Use "Save As..." to save as .xlsx.'
        : 'A destination path is required. Use "Save As..." to save this workbook.',
    errForbiddenTempDir:
      'Saving persistent workbook data inside a temporary directory (%TEMP%) is not allowed. Choose another folder.',
    errMissingAppDataEnv:
      'Could not locate the user application data folder (%LOCALAPPDATA%). Check system environment variables.',
    errTabNotFound: (tabId) =>
      tabId ? `Document tab #${tabId} was not found. Select an open tab.` : 'The selected document tab was not found.',
    errCorruptRecovery: (tabId) =>
      tabId
        ? `Autosave recovery data for tab #${tabId} is corrupted. Reopen the original file.`
        : 'Autosave recovery data is corrupted. Reopen the original file.',
    errPrintBusy: 'Another print or PDF export is already in progress. Wait for it to finish and retry.',
    errDialogSpawn: 'Could not open the system file dialog. Please try again.',
    errIpcOffline: 'Native Desktop IPC channel is unavailable in web browser mode.',
    errIpcTimeout: (method) => `Timed out waiting for Desktop operation "${method}".`,
    errIpcGeneric: 'Desktop IPC operation failed.',
    errXlsLoader: 'Could not load legacy .xls decoder module.',
    saveWarningTitle: 'Unsupported content will be lost on save',
    saveWarningLead:
      'This workbook contains features that RSpreadsheet does not preserve when saving. Overwriting the original file will lose:',
    saveWarningSheetProtection: (count, sheets) =>
      `Sheet protection (${count} sheet(s): ${sheets}) — original protection settings are preserved on .xlsx save`,
    saveWarningExternalFormulas: (count, sheets) =>
      `External workbook formulas (${count} formula(s) on ${sheets}) — original formulas and cached values are preserved on .xlsx save`,
    saveWarningControls: (count, sheets) =>
      `Form / ActiveX controls (${count} control(s) on ${sheets}) — will be removed`,
    saveWarningOleObjects: (count, sheets) =>
      `Embedded OLE objects (${count} object(s) on ${sheets}) — will be removed`,
    saveWarningUnshiftedFormulas: (count, sheets) =>
      `Formulas not shifted (${count} formula(s) on ${sheets}) — review references after inserting/deleting rows or columns`,
    saveWarningHint:
      'Choose "Save As" to keep the original file intact, or "Continue" to overwrite.',
    saveWarningSaveAs: 'Save As',
    saveWarningContinue: 'Continue',
    errSaveRecovery:
      'Could not save the recovery copy of the current tab before switching tabs. Use Save (Ctrl+S) to protect your changes.',
    errLanReconnect:
      'Could not reconnect to the live LAN collaboration session for this tab. Open LAN Share to check the connection.',
    errAutosaveRecovery:
      'Background recovery autosave failed repeatedly. Use Save (Ctrl+S) to protect your changes.',
    errInvalidLanRoomUrl: 'Invalid LAN collaboration room URL.',
    errCopyClipboard: 'Could not copy to clipboard. Select the content and copy manually (Ctrl+C).',
    printEscapeRegion: 'Print mode controls',
    printEscapeText:
      'Light-paper print preview is active. After printing or canceling, press Esc or click the button to return to the grid.',
    printExitBtn: 'Back to Grid (Esc)',
    pdfExported: (p) => `Exported vector PDF: ${p}`,
    errExportPdf: 'Could not export PDF file.',
    errBrowserPrint: 'Could not open browser print dialog.',
    errSystemPrint: 'Could not open system print dialog.',
    hostDisplayName: 'Host (Desktop)',
    lanStarted: 'Started LAN sharing server with a 6-digit PIN.',
    errLanStart: 'Could not start LAN sharing server.',
    lanStopped: 'Stopped LAN sharing and saved .xlsx atomically.',
    errLanStop: 'Could not stop LAN sharing server.',
    errGenericApp: 'An application error occurred.',
    errSharedBuf: 'Could not load workbook data from shared buffer.',
    copiedLanUrl: 'Copied LAN room URL.',
    copiedLanPin: 'Copied 6-digit PIN.',
    restoredToast: (title) => `Restored "${title}". Click Save to write the file.`,
    errRestore: 'Could not restore autosave copy.',
    lanRoomTitle: (id) => `LAN Room: ${id}`,
    colleagueDefault: 'Teammate',
    joinedLan: (id) => `Connected to collaboration room "${id}".`,
    errJoinLan: 'Invalid PIN or room is closed. Check the 6-digit PIN.',
    errBootstrap: (msg) => `Failed to initialize spreadsheet UI: ${msg}`,
  },
  'zh-CN': {
    tabsAria: '已打开的工作簿',
    newTabTitle: '新建工作簿 (Ctrl+N)',
    newTabAria: '新建工作簿',
    actionsAria: '文件与协作操作',
    openTitle: '打开 .xlsx、.xls、.csv 文件 (Ctrl+O)',
    openLabel: '打开文件',
    saveTitle: '保存工作簿 (Ctrl+S)',
    saveLabel: '保存',
    saveAsTitle: '另存为新的 .xlsx 或 .csv 文件 (Ctrl+Shift+S)',
    saveAsLabel: '另存为...',
    printTitle: '页面设置与导出矢量 PDF (Ctrl+P)',
    printLabel: '打印与 PDF',
    lanTitle: '局域网实时协作共享',
    lanLabel: '局域网共享',
    lanSharing: (n) => `共享中 (${n})`,
    localeAria: '界面语言',
    themeTitle: '切换浅色 / 深色主题',
    recoveryTitle: '未保存的自动恢复副本：',
    recoveryDefault: '检测到上次会话未保存的数据。',
    recoveryRestore: '恢复',
    recoveryDiscard: '忽略',
    recoverySummary: (title, count) =>
      `“${title}”（%LOCALAPPDATA%\\RSpreadsheet\\recovery 中有 ${count} 份未保存副本）。`,
    lanRecoveryBannerAria: '局域网协作会话恢复',
    lanRecoveryTitle: '未关闭的局域网协作日志：',
    lanRecoveryDefault: '检测到上次运行遗留的局域网协作日志。',
    lanRecoveryRestore: '恢复为新副本',
    lanRecoveryDiscard: '忽略并清理',
    lanRecoverySummary: (title, count, corrupt) =>
      corrupt
        ? `“${title}”（局域网日志已损坏——选择“忽略并清理”以删除 ${count} 个遗留会话）。`
        : `“${title}”（共 ${count} 个未关闭的局域网会话——恢复到新标签页，不会覆盖原文件）。`,
    lanRestoredToast: (title) =>
      `已将局域网会话“${title}”恢复到新标签页。请使用“另存为...”保存为新文件。`,
    lanDiscardedToast: '已忽略并清理遗留的局域网会话日志。',
    errLanRestore: '无法恢复遗留的局域网协作会话。',
    errLanDiscard: '无法清理遗留的局域网协作会话。',
    errCorruptLanRecovery: '局域网协作日志已损坏。请选择“忽略并清理”以删除遗留目录。',
    errInvalidLanSession: '局域网恢复会话无效或正在运行中。',
    lanDialogTitle: '局域网协作共享',
    lanInactiveDesc:
      '协作服务器当前已关闭（未监听网络端口）。点击“开启局域网共享”即可在本机启动实时同步房间并生成 6 位 PIN 码保护。',
    close: '关闭',
    cancel: '取消',
    collapse: '收起',
    closeDialogAria: '关闭对话框',
    recoveryBannerAria: '自动恢复横幅',
    lanQrAria: '局域网房间地址二维码',
    printPreviewAria: '打印预览',
    printPreviewTitle: '矢量打印预览',
    paperA4: 'A4 (210 × 297 mm)',
    paperLetter: 'Letter (215.9 × 279.4 mm)',
    paperA3: 'A3 (297 × 420 mm)',
    paperLegal: 'Legal (215.9 × 355.6 mm)',
    printFooterTemplate: '第 &P / &N 页',
    lanStart: '开启局域网共享',
    lanUrlLabel: '同事浏览器访问地址',
    copy: '复制',
    lanPinLabel: '会话 PIN 码（6 位数字）',
    copyPin: '复制 PIN',
    lanPeerSummary: (peers) => `局域网运行中 · ${peers} 个在线连接`,
    lanStop: '停止共享并保存 .xlsx',
    printDialogTitle: '页面设置与导出矢量 PDF',
    paperSize: '纸张大小',
    orientation: '纸张方向',
    portrait: '纵向 (Portrait)',
    landscape: '横向 (Landscape)',
    fitMode: '页面缩放',
    fitColumns: '所有列缩为一页宽',
    fitSheet: '整个工作表缩为一页',
    fitActual: '原始大小 (100%)',
    repeatRows: '每页顶部重复标题行',
    printGridlines: '打印单元格网格线',
    printHeadings: '打印行号与列标 (A, B, C / 1, 2, 3)',
    printNote:
      '打印件与导出的 PDF 始终采用白纸黑字矢量排版，不受屏幕深色模式影响。',
    systemPrint: '系统打印...',
    exportPdf: '导出矢量 PDF...',
    joinTitle: '加入局域网工作簿',
    joinNameLabel: '光标显示名称',
    joinNamePlaceholder: '例如：张明',
    joinPinLabel: '会话 PIN 码（6 位数字）',
    joinSubmit: '加入房间',
    dirtyTooltip: '有未保存的更改',
    closeTabAria: (title) => `关闭标签页 ${title}`,
    confirmCloseTab: (title) =>
      `工作簿“${title}”有未保存的更改。是否关闭此标签页并放弃未保存更改？`,
    confirmCloseApp: (count, names, extra) =>
      `有 ${count} 个工作簿尚未保存（${names}${extra}）。自动副本已写入恢复目录。是否立即关闭应用？`,
    confirmCloseExtra: (n) => ` 等另外 ${n} 个工作簿`,
    confirmCloseFallback: '当前工作簿有未保存的更改。是否立即关闭应用？',
    savedToast: (title) => `已保存“${title}”。`,
    defaultWorkbookName: '工作簿',
    errSwitchTab: '无法切换文档标签页。',
    errCloseTab: '无法关闭文档标签页。',
    errNewTab: '无法新建工作簿。',
    errOpenFile: '无法打开文件。',
    errFileTooLarge: (actualMib, maxMib) =>
      `文件过大（${actualMib} MiB），超出最大限制 ${maxMib} MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/行后重新打开。`,
    errDecompressionLimit: (maxMib) =>
      `文件解压后的数据超出最大限制 ${maxMib} MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/空行后重新打开。`,
    errSaveFile: '无法保存工作簿文件。',
    errEncryptedFile: '工作簿受密码保护或已加密，请先在 Excel 中取消密码保护后再打开。',
    errCorruptFile: '表格文件已损坏或 ZIP/XML 结构无效，请核对原文件后重试。',
    errEmptyFile: '文件为空（0 字节），无法打开。',
    errUnsupportedFormat: '不支持的文件格式，请打开 .xlsx、.xls 或 .csv 文件。',
    errFormatGeneric: '无法读取表格内容，请检查文件格式后重试。',
    errFileIo: (fileName) =>
      fileName
        ? `无法读写文件“${fileName}”。请检查访问权限或确认文件未被其他程序占用后重试。`
        : '无法读写文件。请检查访问权限或确认文件未被其他程序占用后重试。',
    errSaveAsRequired: (format) =>
      format === 'xls'
        ? '旧版 .xls 文件不支持直接覆盖保存，请使用“另存为...”保存为 .xlsx 格式。'
        : '当前工作簿需要指定保存路径，请使用“另存为...”保存。',
    errForbiddenTempDir: '禁止将持久化数据保存到临时目录（%TEMP%），请选择其他目录。',
    errMissingAppDataEnv: '无法定位用户数据目录（%LOCALAPPDATA%），请检查系统环境变量。',
    errTabNotFound: (tabId) =>
      tabId ? `未找到文档标签页 #${tabId}，请选择已打开的标签页。` : '未找到所选文档标签页。',
    errCorruptRecovery: (tabId) =>
      tabId
        ? `标签页 #${tabId} 的自动恢复数据已损坏，请重新打开原文件。`
        : '自动恢复数据已损坏，请重新打开原文件。',
    errPrintBusy: '当前有正在进行的打印或 PDF 导出任务，请等待完成后重试。',
    errDialogSpawn: '无法打开系统文件对话框，请稍后重试。',
    errIpcOffline: '浏览器协作模式不支持本地桌面 IPC 通道。',
    errIpcTimeout: (method) => `等待桌面端操作“${method}”响应超时。`,
    errIpcGeneric: '桌面端处理指令失败。',
    errXlsLoader: '无法加载旧版 .xls 解码模块。',
    saveWarningTitle: '保存为 .xlsx 时将丢失不受支持的内容',
    saveWarningLead:
      '此工作簿包含 RSpreadsheet 保存时无法保留的内容。覆盖原文件将丢失以下内容：',
    saveWarningSheetProtection: (count, sheets) =>
      `工作表保护（${count} 个工作表：${sheets}）——保存 .xlsx 时将保留原始保护设置`,
    saveWarningExternalFormulas: (count, sheets) =>
      `外部工作簿公式（${count} 个公式，位于 ${sheets}）——保存 .xlsx 时将保留原始公式及缓存值`,
    saveWarningControls: (count, sheets) =>
      `表单 / ActiveX 控件（${count} 个控件，位于 ${sheets}）——将被移除`,
    saveWarningOleObjects: (count, sheets) =>
      `嵌入的 OLE 对象（${count} 个对象，位于 ${sheets}）——将被移除`,
    saveWarningUnshiftedFormulas: (count, sheets) =>
      `未调整引用的公式（${count} 个公式，位于 ${sheets}）——插入/删除行或列后请检查引用`,
    saveWarningHint:
      '选择“另存为”以保留原文件，或选择“继续”以覆盖原文件。',
    saveWarningSaveAs: '另存为',
    saveWarningContinue: '继续',
    errSaveRecovery: '切换标签页前无法保存当前标签页的恢复副本，请使用保存 (Ctrl+S) 以免丢失数据。',
    errLanReconnect: '无法重新连接到此标签页的局域网实时协作会话，请打开局域网共享检查连接状态。',
    errAutosaveRecovery: '后台自动恢复保存连续失败，请使用保存 (Ctrl+S) 以免丢失数据。',
    errInvalidLanRoomUrl: '局域网协作房间地址无效。',
    errCopyClipboard: '无法复制到剪贴板，请手动选中并复制 (Ctrl+C)。',
    printEscapeRegion: '打印模式控制栏',
    printEscapeText:
      '当前处于白纸打印预览模式。完成或取消打印后，按 Esc 或点击右侧按钮返回表格。',
    printExitBtn: '返回表格 (Esc)',
    pdfExported: (p) => `已导出矢量 PDF：${p}`,
    errExportPdf: '无法导出 PDF 文件。',
    errBrowserPrint: '无法打开浏览器打印对话框。',
    errSystemPrint: '无法打开系统打印对话框。',
    hostDisplayName: '主持人 (桌面端)',
    lanStarted: '已开启局域网共享服务器并生成 6 位 PIN 码。',
    errLanStart: '无法启动局域网共享服务器。',
    lanStopped: '已停止局域网共享并原子保存 .xlsx 文件。',
    errLanStop: '无法停止局域网共享服务器。',
    errGenericApp: '应用程序发生错误。',
    errSharedBuf: '无法从共享缓冲区加载工作簿数据。',
    copiedLanUrl: '已复制局域网房间地址。',
    copiedLanPin: '已复制 6 位 PIN 码。',
    restoredToast: (title) => `已恢复“${title}”。请点击保存以写入正式文件。`,
    errRestore: '无法恢复自动保存副本。',
    lanRoomTitle: (id) => `局域网房间：${id}`,
    colleagueDefault: '协作成员',
    joinedLan: (id) => `已连接至协作房间“${id}”。`,
    errJoinLan: 'PIN 码错误或房间已关闭，请核对 6 位 PIN 码。',
    errBootstrap: (msg) => `初始化表格界面失败：${msg}`,
  },
};

function detectInitialDesktopLocale(hostEl) {
  try {
    if (typeof URLSearchParams === 'function' && typeof window.location?.search === 'string') {
      const param = new URLSearchParams(window.location.search).get('locale');
      if (param && param.trim().length > 0) {
        return normalizeDesktopLocale(param);
      }
    }
  } catch {
    // Ignore URLSearchParams errors in restricted environments
  }
  try {
    const saved = window.localStorage?.getItem(DESKTOP_LOCALE_STORAGE_KEY);
    if (saved && saved.trim().length > 0) {
      return normalizeDesktopLocale(saved);
    }
  } catch {
    // Ignore unavailable localStorage
  }
  return normalizeDesktopLocale(hostEl?.getAttribute?.('locale') || 'vi-VN');
}

const nativeIpc = window.ipc ?? null;
const webview = window.chrome?.webview ?? null;
const isNativeDesktopHost = Boolean(nativeIpc && typeof nativeIpc.postMessage === 'function');

let rpcSeq = 0;
const pendingRequests = new Map();

function uint8ToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(bytes.length, i + chunkSize));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function base64ToUint8(base64) {
  if (!base64) return new Uint8Array(0);
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

/**
 * Calls a JSON-RPC method on the Rust `IpcRouter`.
 * IMPORTANT: `wry` on Windows reads `TryGetWebMessageAsString`, so we MUST always pass a JSON string!
 */
function callHostRpc(method, params = {}, timeoutMs = 30000) {
  if (!isNativeDesktopHost) {
    const err = new Error('Native Desktop IPC channel is unavailable.');
    err.code = 'IPC_OFFLINE';
    return Promise.reject(err);
  }
  rpcSeq += 1;
  const requestId = `req-${rpcSeq}`;
  const payload = JSON.stringify({ requestId, method, params });

  return new Promise((resolve, reject) => {
    const timer =
      timeoutMs > 0
        ? setTimeout(() => {
            if (pendingRequests.delete(requestId)) {
              const err = new Error(`IPC timeout for ${method}`);
              err.code = 'IPC_TIMEOUT';
              err.details = { method };
              reject(err);
            }
          }, timeoutMs)
        : null;

    pendingRequests.set(requestId, { resolve, reject, timer });
    nativeIpc.postMessage(payload);
  });
}

async function createDesktopWasmBackend(localeId) {
  try {
    const wasmMod = await import('@rspreadsheet/wasm');
    const initOut = typeof wasmMod.default === 'function' ? await wasmMod.default() : null;
    const memory = wasmMod?.memory ?? initOut?.memory ?? null;
    if (!wasmMod?.WorkbookEngine || !memory) {
      return null;
    }

    // Legacy `.xls` BIFF8/BIFF5 conversion runs in native Rust (`rspreadsheet-io-xls`) on Desktop
    // and falls back to the lazy `@rspreadsheet/wasm-xls` WASM chunk for browser LAN colleagues.
    const xlsLazyLoader = async (ole2Bytes) => {
      if (isNativeDesktopHost) {
        const res = await callHostRpc('file.convertXlsBase64', {
          base64: uint8ToBase64(ole2Bytes),
        });
        return {
          kind: 'xlsx-bytes',
          bytes: base64ToUint8(res.xlsxBase64),
        };
      }
      const xlsMod = await import('@rspreadsheet/wasm-xls');
      if (typeof xlsMod.default === 'function') {
        await xlsMod.default();
      }
      if (typeof xlsMod.convertXlsToXlsx === 'function') {
        const bytes = await xlsMod.convertXlsToXlsx(ole2Bytes);
        return { kind: 'xlsx-bytes', bytes };
      }
      if (typeof xlsMod.decodeXlsSheetsTsv === 'function') {
        const sheets = await xlsMod.decodeXlsSheetsTsv(ole2Bytes);
        return { kind: 'sheets-tsv', sheets };
      }
      const xlsErr = new Error('Legacy .xls decoder unavailable');
      xlsErr.code = 'XLS_LOADER_FAILED';
      throw xlsErr;
    };

    const adapter = new WasmBackendAdapter({
      localeId,
      wasmModule: {
        WorkbookEngine: wasmMod.WorkbookEngine,
        WorkbookLoadSession: wasmMod.WorkbookLoadSession,
        memory,
      },
      xlsLazyLoader,
    });
    await adapter.init();
    return adapter;
  } catch {
    return null;
  }
}

async function bootstrap() {
  defineSpreadsheetElement('r-spreadsheet');

  const el = document.getElementById('rs-host');
  const printHost = document.getElementById('rs-print-host');
  const tabListEl = document.getElementById('rs-doc-tabs');
  const toastEl = document.getElementById('rs-toast');

  const recoveryBanner = document.getElementById('rs-recovery-banner');
  const recoverySummary = document.getElementById('rs-recovery-summary');
  const lanRecoveryBanner = document.getElementById('rs-lan-recovery-banner');
  const lanRecoverySummary = document.getElementById('rs-lan-recovery-summary');

  const lanDialog = document.getElementById('rs-lan-dialog');
  const lanInactivePanel = document.getElementById('lan-inactive-panel');
  const lanActivePanel = document.getElementById('lan-active-panel');
  const lanQrBox = document.getElementById('lan-qr-box');
  const lanUrlInput = document.getElementById('lan-url-input');
  const lanPinDisplay = document.getElementById('lan-pin-display');
  const lanPeerSummary = document.getElementById('lan-peer-summary');
  const lanBtn = document.getElementById('btn-share-lan');
  const lanBtnLabel = document.getElementById('lan-btn-label');
  const lanLiveDot = document.getElementById('lan-live-dot');

  const printDialog = document.getElementById('rs-print-dialog');
  const printPreviewFrame = document.getElementById('rs-print-preview-frame');
  const saveWarningDialog = document.getElementById('rs-save-warning-dialog');
  const saveWarningList = document.getElementById('save-warning-list');
  const localeSelectEl = document.getElementById('rs-locale-select');

  let currentLocale = detectInitialDesktopLocale(el);
  const l10n = () => DESKTOP_MESSAGES[currentLocale] || DESKTOP_MESSAGES['vi-VN'];

  let currentTheme = 'light';
  let lastLanStatus = null;
  let tabs = [];
  let activeTabId = null;
  let loadedTabId = null;
  let suppressDirtyDepth = 0;
  let tabTransitionChain = Promise.resolve();
  let tabLoadGeneration = 0;
  let consecutiveAutosaveFailures = 0;
  let autosaveTimer = null;
  let autosaveIdleId = null;
  let toastTimer = null;
  let lastPersistentErrorPayload = null;
  let hostLoadingDepth = 0;
  let lanPollTimer = null;
  let lanPollInFlight = false;
  let dialogInFlight = false;
  let hostWindowFocused = true;
  let inPrintMode = false;
  let activeCollabClient = null;
  let detachCollabFn = null;
  let lanSharedSession = null;
  let closeInFlight = false;
  let recoverableSessions = [];
  let recoverableLanSessions = [];
  let ipcToken = null;
  let lastExportMs = 0;
  const tabSavedContentVersion = new Map();
  const tabSnapshotSeq = new Map();
  const tabUnsupportedReports = new Map();
  const tabViewFlagsSnapshot = new Map();
  let activeSaveWarningReport = null;
  let activeSaveWarningCancel = null;
  let inFlightRecoveryUpload = null; // { tabId, seq, versionAtExport, controller, promise }

  function mergeSheetLists(a, b) {
    const out = [];
    const seen = new Set();
    for (const list of [a, b]) {
      if (!Array.isArray(list)) continue;
      for (const name of list) {
        const s = String(name || '');
        if (s && !seen.has(s)) {
          seen.add(s);
          out.push(s);
        }
      }
    }
    return out;
  }

  function mergeUnsupportedReports(a, b) {
    if (!a?.hasUnsupported && !b?.hasUnsupported) return null;
    if (!a?.hasUnsupported) return b;
    if (!b?.hasUnsupported) return a;
    const protectedSheets = mergeSheetLists(a.protectedSheets, b.protectedSheets);
    const externalFormulaSheets = mergeSheetLists(a.externalFormulaSheets, b.externalFormulaSheets);
    const controlSheets = mergeSheetLists(a.controlSheets, b.controlSheets);
    const oleObjectSheets = mergeSheetLists(a.oleObjectSheets, b.oleObjectSheets);
    const unshiftedFormulaSheets = mergeSheetLists(a.unshiftedFormulaSheets, b.unshiftedFormulaSheets);
    const externalFormulaCount = Math.max(a.externalFormulaCount || 0, b.externalFormulaCount || 0);
    const controlCount = Math.max(a.controlCount || 0, b.controlCount || 0);
    const oleObjectCount = Math.max(a.oleObjectCount || 0, b.oleObjectCount || 0);
    const unshiftedFormulaCount = Math.max(a.unshiftedFormulaCount || 0, b.unshiftedFormulaCount || 0);
    return {
      hasUnsupported:
        protectedSheets.length > 0 ||
        externalFormulaCount > 0 ||
        controlCount > 0 ||
        oleObjectCount > 0 ||
        unshiftedFormulaCount > 0,
      protectedSheets,
      externalFormulaCount,
      externalFormulaSheets,
      controlCount,
      controlSheets,
      oleObjectCount,
      oleObjectSheets,
      unshiftedFormulaCount,
      unshiftedFormulaSheets,
    };
  }

  function snapshotTabUnsupportedReport(tabId) {
    if (typeof tabId !== 'number') return;
    const live = el.getUnsupportedContent?.();
    if (live?.hasUnsupported) {
      const merged = mergeUnsupportedReports(tabUnsupportedReports.get(tabId) || null, live);
      if (merged?.hasUnsupported) {
        tabUnsupportedReports.set(tabId, merged);
      }
    }
  }

  function snapshotActiveViewFlags() {
    try {
      const sheets = el.backend?.listSheets?.();
      if (!Array.isArray(sheets)) return '';
      return sheets
        .map((s) => {
          const flags = el.backend?.getSheetViewFlags?.(s.index) || {
            showGridlines: true,
            showFormulas: false,
          };
          return `${s.id}:${flags.showGridlines ? 1 : 0}:${flags.showFormulas ? 1 : 0}`;
        })
        .join('|');
    } catch {
      return '';
    }
  }

  function syncAnimationsPaused() {
    const paused = dialogInFlight || !hostWindowFocused || inPrintMode;
    el.setAnimationsPaused?.(paused);
  }

  window.__rsHostSetFocused = (focused) => {
    hostWindowFocused = Boolean(focused);
    syncAnimationsPaused();
  };

  function currentContentVersion() {
    const v = el.backend?.getContentVersion?.();
    return typeof v === 'number' && Number.isFinite(v) ? v : null;
  }

  function advanceTabSavedContentVersion(tabId, version) {
    if (typeof tabId !== 'number' || typeof version !== 'number' || !Number.isFinite(version)) {
      return;
    }
    const prev = tabSavedContentVersion.get(tabId);
    if (prev === undefined || version > prev) {
      tabSavedContentVersion.set(tabId, version);
    }
  }

  function nextTabSnapshotSeq(tabId) {
    const next = (tabSnapshotSeq.get(tabId) || 0) + 1;
    tabSnapshotSeq.set(tabId, next);
    return next;
  }

  async function settleInFlightRecoveryUpload({ tabId = null, abort = false } = {}) {
    const active = inFlightRecoveryUpload;
    if (!active) return;
    if (tabId !== null && active.tabId !== tabId) return;
    if (abort) {
      try {
        active.controller?.abort();
      } catch {
        // Ignore abort errors
      }
    }
    try {
      await active.promise;
    } catch {
      // Ignore aborted or failed background upload
    }
  }

  function hasUnsavedVersionChange(tabId) {
    const ver = currentContentVersion();
    if (ver === null) return true;
    return tabSavedContentVersion.get(tabId) !== ver;
  }

  function cancelScheduledAutosave() {
    if (autosaveTimer !== null) {
      clearTimeout(autosaveTimer);
      autosaveTimer = null;
    }
    if (autosaveIdleId !== null) {
      if (typeof window.cancelIdleCallback === 'function') {
        window.cancelIdleCallback(autosaveIdleId);
      } else {
        clearTimeout(autosaveIdleId);
      }
      autosaveIdleId = null;
    }
  }

  function setElementText(id, text) {
    const node = document.getElementById(id);
    if (node) node.textContent = text;
  }

  function setButtonLabelAndTitle(id, label, title) {
    const btn = document.getElementById(id);
    if (!btn) return;
    if (title !== undefined) btn.title = title;
    const span = btn.querySelector?.('span');
    if (span) span.textContent = label;
  }

  function setSelectOptionText(selectId, value, text) {
    const sel = document.getElementById(selectId);
    const opt = sel?.querySelector?.(`option[value="${value}"]`);
    if (opt) opt.textContent = text;
  }

  function isSuppressingDirty() {
    return suppressDirtyDepth > 0;
  }

  function enqueueTabTransition(task) {
    const run = tabTransitionChain.then(task, task);
    tabTransitionChain = run.catch(() => {});
    return run;
  }

  function applyLocale(nextLocale, persist = true, notifyHost = true) {
    currentLocale = normalizeDesktopLocale(nextLocale);
    const m = l10n();
    if (el && el.getAttribute?.('locale') !== currentLocale) {
      el.setAttribute('locale', currentLocale);
    }
    if (document.documentElement) {
      document.documentElement.lang = currentLocale;
    }
    if (localeSelectEl) {
      localeSelectEl.value = currentLocale;
      localeSelectEl.setAttribute?.('aria-label', m.localeAria);
      localeSelectEl.title = m.localeAria;
    }
    if (persist) {
      try {
        window.localStorage?.setItem(DESKTOP_LOCALE_STORAGE_KEY, currentLocale);
      } catch {
        // Ignore unavailable localStorage
      }
    }
    if (notifyHost && isNativeDesktopHost) {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    }

    tabListEl?.setAttribute?.('aria-label', m.tabsAria);
    document.getElementById('rs-desktop-actions')?.setAttribute?.('aria-label', m.actionsAria);
    const newTabBtn = document.getElementById('btn-new-tab');
    if (newTabBtn) {
      newTabBtn.title = m.newTabTitle;
      newTabBtn.setAttribute?.('aria-label', m.newTabAria);
    }
    setButtonLabelAndTitle('btn-open-file', m.openLabel, m.openTitle);
    setButtonLabelAndTitle('btn-save-file', m.saveLabel, m.saveTitle);
    setButtonLabelAndTitle('btn-save-as', m.saveAsLabel, m.saveAsTitle);
    setButtonLabelAndTitle('btn-print-pdf', m.printLabel, m.printTitle);
    if (lanBtn) lanBtn.title = m.lanTitle;
    const themeBtn = document.getElementById('btn-toggle-theme');
    if (themeBtn) {
      themeBtn.title = m.themeTitle;
      themeBtn.setAttribute?.('aria-label', m.themeTitle);
    }

    recoveryBanner?.setAttribute?.('aria-label', m.recoveryBannerAria);
    const recoveryStrong = recoveryBanner?.querySelector?.('strong');
    if (recoveryStrong) recoveryStrong.textContent = m.recoveryTitle;
    if (recoverySummary && recoverableSessions.length === 0) {
      recoverySummary.textContent = m.recoveryDefault;
    }
    setElementText('btn-recovery-restore', m.recoveryRestore);
    setElementText('btn-recovery-discard', m.recoveryDiscard);

    lanRecoveryBanner?.setAttribute?.('aria-label', m.lanRecoveryBannerAria);
    setElementText('rs-lan-recovery-title', m.lanRecoveryTitle);
    if (lanRecoverySummary && recoverableLanSessions.length === 0) {
      lanRecoverySummary.textContent = m.lanRecoveryDefault;
    }
    setElementText('btn-lan-recovery-restore', m.lanRecoveryRestore);
    setElementText('btn-lan-recovery-discard', m.lanRecoveryDiscard);

    setElementText('lan-dialog-title', m.lanDialogTitle);
    const lanDesc = lanInactivePanel?.querySelector?.('.rs-dialog-desc');
    if (lanDesc) lanDesc.textContent = m.lanInactiveDesc;
    setElementText('btn-lan-inactive-close', m.close);
    setElementText('btn-lan-start', m.lanStart);
    lanQrBox?.setAttribute?.('aria-label', m.lanQrAria);
    const lanUrlLabel = lanActivePanel?.querySelector?.('label[for="lan-url-input"]');
    if (lanUrlLabel) lanUrlLabel.textContent = m.lanUrlLabel;
    setElementText('btn-copy-lan-url', m.copy);
    const lanPinLabel = lanActivePanel?.querySelectorAll?.('.rs-field-group label')?.[1];
    if (lanPinLabel) lanPinLabel.textContent = m.lanPinLabel;
    setElementText('btn-copy-lan-pin', m.copyPin);
    setElementText('btn-lan-active-collapse', m.collapse);
    setElementText('btn-lan-stop', m.lanStop);

    setElementText('print-dialog-title', m.printDialogTitle);
    const setForLabel = (forId, text) => {
      const label = document.querySelector?.(`label[for="${forId}"]`);
      if (label) label.textContent = text;
    };
    setForLabel('print-paper-size', m.paperSize);
    setSelectOptionText('print-paper-size', 'A4', m.paperA4);
    setSelectOptionText('print-paper-size', 'Letter', m.paperLetter);
    setSelectOptionText('print-paper-size', 'A3', m.paperA3);
    setSelectOptionText('print-paper-size', 'Legal', m.paperLegal);
    setForLabel('print-orientation', m.orientation);
    setSelectOptionText('print-orientation', 'portrait', m.portrait);
    setSelectOptionText('print-orientation', 'landscape', m.landscape);
    setForLabel('print-fit-mode', m.fitMode);
    setSelectOptionText('print-fit-mode', 'fit-columns', m.fitColumns);
    setSelectOptionText('print-fit-mode', 'fit-sheet', m.fitSheet);
    setSelectOptionText('print-fit-mode', 'actual', m.fitActual);
    setForLabel('print-repeat-rows', m.repeatRows);
    const gridlinesSpan = document.getElementById('print-gridlines')?.parentElement?.querySelector?.('span');
    if (gridlinesSpan) gridlinesSpan.textContent = m.printGridlines;
    const headingsSpan = document.getElementById('print-headings')?.parentElement?.querySelector?.('span');
    if (headingsSpan) headingsSpan.textContent = m.printHeadings;
    const printNoteEl = printDialog?.querySelector?.('.rs-print-note');
    if (printNoteEl) printNoteEl.textContent = m.printNote;
    document.getElementById('rs-print-preview-pane')?.setAttribute?.('aria-label', m.printPreviewAria);
    if (printPreviewFrame) printPreviewFrame.title = m.printPreviewTitle;
    setElementText('btn-print-cancel', m.cancel);
    setElementText('btn-system-print', m.systemPrint);
    setElementText('btn-export-pdf', m.exportPdf);

    for (const closeBtn of document.querySelectorAll?.('[data-close-dialog]') ?? []) {
      if (closeBtn.classList?.contains?.('rs-icon-btn')) {
        closeBtn.setAttribute?.('aria-label', m.closeDialogAria);
      }
    }
    document.getElementById('btn-save-warning-close')?.setAttribute?.('aria-label', m.closeDialogAria);

    setElementText('join-lan-title', m.joinTitle);
    setForLabel('join-display-name', m.joinNameLabel);
    const joinNameInput = document.getElementById('join-display-name');
    if (joinNameInput) joinNameInput.placeholder = m.joinNamePlaceholder;
    setForLabel('join-pin-input', m.joinPinLabel);
    setElementText('btn-join-lan-submit', m.joinSubmit);

    setElementText('save-warning-title', m.saveWarningTitle);
    setElementText('save-warning-lead', m.saveWarningLead);
    setElementText('save-warning-hint', m.saveWarningHint);
    setElementText('btn-save-warning-cancel', m.cancel);
    setElementText('btn-save-warning-continue', m.saveWarningContinue);
    setElementText('btn-save-warning-save-as', m.saveWarningSaveAs);
    if (activeSaveWarningReport && saveWarningDialog?.open) {
      populateSaveWarningItems(activeSaveWarningReport);
    }

    renderTabBar();
    updateRecoveryBanner();
    updateLanRecoveryBanner();
    updateLanUi(lastLanStatus || { active: false });
    hideToast();
    if (lastPersistentErrorPayload) {
      const bannerVisible = el?.shadowRoot?.querySelector?.('.rs-error-banner')?.hidden === false;
      if (bannerVisible) {
        const formatted = formatDesktopError(lastPersistentErrorPayload, l10n().errGenericApp);
        if (formatted.persistent) {
          el.showErrorMessage?.(formatted.text);
        }
      } else {
        lastPersistentErrorPayload = null;
      }
    }
  }

  if (el && el.getAttribute?.('locale') !== currentLocale) {
    el.setAttribute('locale', currentLocale);
  }
  const wasmBackend = await createDesktopWasmBackend(currentLocale);
  if (wasmBackend) {
    el.backend = wasmBackend;
  }
  applyLocale(currentLocale, false, false);
  syncAnimationsPaused();

  function formatDesktopError(payloadOrErr, fallback) {
    const code = payloadOrErr?.code || '';
    const details = payloadOrErr?.details || null;
    const rawMsg = typeof payloadOrErr?.message === 'string' ? payloadOrErr.message : '';
    const m = l10n();
    if (code === 'FILE_TOO_LARGE' || code === 'WASM_INPUT_TOO_LARGE') {
      const actualBytes =
        typeof details?.actualBytes === 'number' ? details.actualBytes : NaN;
      const maxBytes =
        typeof details?.maxBytes === 'number' ? details.maxBytes : 128 * 1024 * 1024;
      const actualMib = Number.isFinite(actualBytes)
        ? (actualBytes / (1024 * 1024)).toFixed(1)
        : '>128';
      const maxMib = String(Math.round(maxBytes / (1024 * 1024)));
      return { text: m.errFileTooLarge(actualMib, maxMib), persistent: true };
    }
    if (
      code === 'DECOMPRESSION_LIMIT_EXCEEDED' ||
      code === 'WASM_DECOMPRESSION_LIMIT' ||
      /ZIP decompression limit/i.test(rawMsg)
    ) {
      const maxBytes =
        typeof details?.maxBytes === 'number' ? details.maxBytes : 1536 * 1024 * 1024;
      const maxMib = String(Math.max(1, Math.round(maxBytes / (1024 * 1024))));
      return { text: m.errDecompressionLimit(maxMib), persistent: true };
    }
    if (code === 'SPREADSHEET_FORMAT_ERROR' || code === 'WASM_ENCRYPTED' || code === 'WASM_EMPTY_INPUT') {
      const reason = typeof details?.reason === 'string' ? details.reason.toLowerCase() : '';
      if (code === 'WASM_ENCRYPTED' || reason === 'encrypted' || /password|encrypt/i.test(rawMsg)) {
        return { text: m.errEncryptedFile, persistent: true };
      }
      if (code === 'WASM_EMPTY_INPUT' || reason === 'empty' || /empty input|\b0 bytes?\b/i.test(rawMsg)) {
        return { text: m.errEmptyFile, persistent: true };
      }
      if (reason === 'unsupported_format' || /unsupported.*format|format mismatch/i.test(rawMsg)) {
        return { text: m.errUnsupportedFormat, persistent: true };
      }
      if (
        reason === 'corrupt' ||
        /invalid zip|corrupt|end of central directory|missing required part|xml/i.test(rawMsg)
      ) {
        return { text: m.errCorruptFile, persistent: true };
      }
      return { text: m.errFormatGeneric, persistent: true };
    }
    if (code === 'FILE_IO_ERROR') {
      const fileName = typeof details?.fileName === 'string' ? details.fileName : '';
      return { text: m.errFileIo(fileName), persistent: false };
    }
    if (code === 'SAVE_AS_REQUIRED') {
      const fmt = typeof details?.format === 'string' ? details.format.toLowerCase() : '';
      return { text: m.errSaveAsRequired(fmt), persistent: false };
    }
    if (code === 'FORBIDDEN_TEMP_DIR') {
      return { text: m.errForbiddenTempDir, persistent: false };
    }
    if (code === 'MISSING_APPDATA_ENV') {
      return { text: m.errMissingAppDataEnv, persistent: false };
    }
    if (code === 'TAB_NOT_FOUND') {
      const tabId = typeof details?.tabId === 'number' ? details.tabId : null;
      return { text: m.errTabNotFound(tabId), persistent: false };
    }
    if (code === 'CORRUPT_RECOVERY') {
      const tabId = typeof details?.tabId === 'number' ? details.tabId : null;
      return { text: m.errCorruptRecovery(tabId), persistent: false };
    }
    if (code === 'CORRUPT_LAN_RECOVERY') {
      return { text: m.errCorruptLanRecovery, persistent: false };
    }
    if (code === 'INVALID_LAN_SESSION') {
      return { text: m.errInvalidLanSession, persistent: false };
    }
    if (code === 'OPEN_FILE_FAILED') {
      return { text: m.errOpenFile, persistent: false };
    }
    if (code === 'SAVE_FAILED') {
      return { text: m.errSaveFile, persistent: false };
    }
    if (code === 'EXPORT_BUSY') {
      return { text: m.errPrintBusy, persistent: false };
    }
    if (
      code === 'PRINT_ERROR' ||
      code === 'PRINT_GENERATE_FAILED' ||
      code === 'PDF_EXPORT_FAILED' ||
      code === 'PRINT_UI_FAILED'
    ) {
      return {
        text: code === 'PRINT_UI_FAILED' ? m.errSystemPrint : m.errExportPdf,
        persistent: false,
      };
    }
    if (code === 'LAN_START_FAILED') {
      return { text: m.errLanStart, persistent: false };
    }
    if (code === 'LAN_STOP_FAILED') {
      return { text: m.errLanStop, persistent: false };
    }
    if (code === 'DIALOG_SPAWN_FAILED') {
      return { text: m.errDialogSpawn, persistent: false };
    }
    if (code === 'IPC_OFFLINE') {
      return { text: m.errIpcOffline, persistent: false };
    }
    if (code === 'IPC_TIMEOUT') {
      return { text: m.errIpcTimeout(details?.method || ''), persistent: false };
    }
    if (code === 'XLS_LOADER_FAILED') {
      return { text: m.errXlsLoader, persistent: false };
    }
    return { text: fallback || m.errGenericApp, persistent: false };
  }

  function hideToast() {
    if (toastTimer) {
      clearTimeout(toastTimer);
      toastTimer = null;
    }
    if (toastEl) {
      toastEl.hidden = true;
    }
  }

  function formatDesktopSheetList(sheets, maxShown = 4) {
    if (!Array.isArray(sheets) || sheets.length === 0) return '—';
    if (sheets.length <= maxShown) return sheets.join(', ');
    return `${sheets.slice(0, maxShown).join(', ')} (+${sheets.length - maxShown})`;
  }

  function populateSaveWarningItems(report) {
    if (!saveWarningList) return;
    const m = l10n();
    saveWarningList.innerHTML = '';
    const items = [];
    if (Array.isArray(report?.protectedSheets) && report.protectedSheets.length > 0) {
      items.push(
        m.saveWarningSheetProtection(
          report.protectedSheets.length,
          formatDesktopSheetList(report.protectedSheets),
        ),
      );
    }
    if (report?.externalFormulaCount > 0) {
      items.push(
        m.saveWarningExternalFormulas(
          report.externalFormulaCount,
          formatDesktopSheetList(report.externalFormulaSheets),
        ),
      );
    }
    if (report?.controlCount > 0) {
      items.push(
        m.saveWarningControls(
          report.controlCount,
          formatDesktopSheetList(report.controlSheets),
        ),
      );
    }
    if (report?.oleObjectCount > 0) {
      items.push(
        m.saveWarningOleObjects(
          report.oleObjectCount,
          formatDesktopSheetList(report.oleObjectSheets),
        ),
      );
    }
    if (report?.unshiftedFormulaCount > 0) {
      items.push(
        m.saveWarningUnshiftedFormulas(
          report.unshiftedFormulaCount,
          formatDesktopSheetList(report.unshiftedFormulaSheets),
        ),
      );
    }
    for (const line of items) {
      const li = document.createElement('li');
      li.textContent = line;
      saveWarningList.appendChild(li);
    }
  }

  function promptDesktopSaveWarning(report) {
    if (!saveWarningDialog || typeof saveWarningDialog.showModal !== 'function') {
      return Promise.resolve('cancel');
    }
    const m = l10n();
    setElementText('save-warning-title', m.saveWarningTitle);
    setElementText('save-warning-lead', m.saveWarningLead);
    setElementText('save-warning-hint', m.saveWarningHint);
    setElementText('btn-save-warning-cancel', m.cancel);
    setElementText('btn-save-warning-continue', m.saveWarningContinue);
    setElementText('btn-save-warning-save-as', m.saveWarningSaveAs);
    activeSaveWarningReport = report;
    populateSaveWarningItems(report);

    return new Promise((resolve) => {
      let settled = false;
      const closeBtn = document.getElementById('btn-save-warning-close');
      const cancelBtn = document.getElementById('btn-save-warning-cancel');
      const continueBtn = document.getElementById('btn-save-warning-continue');
      const saveAsBtn = document.getElementById('btn-save-warning-save-as');

      const finish = (choice) => {
        if (settled) return;
        settled = true;
        if (activeSaveWarningCancel === onCancel) {
          activeSaveWarningCancel = null;
        }
        activeSaveWarningReport = null;
        closeBtn?.removeEventListener('click', onCancel);
        cancelBtn?.removeEventListener('click', onCancel);
        continueBtn?.removeEventListener('click', onContinue);
        saveAsBtn?.removeEventListener('click', onSaveAs);
        saveWarningDialog.removeEventListener('cancel', onDialogCancel);
        if (saveWarningDialog.open) {
          saveWarningDialog.close();
        }
        resolve(choice);
      };

      const onCancel = () => finish('cancel');
      const onContinue = () => finish('continue');
      const onSaveAs = () => finish('save-as');
      const onDialogCancel = (ev) => {
        ev.preventDefault();
        finish('cancel');
      };
      activeSaveWarningCancel = onCancel;

      closeBtn?.addEventListener('click', onCancel);
      cancelBtn?.addEventListener('click', onCancel);
      continueBtn?.addEventListener('click', onContinue);
      saveAsBtn?.addEventListener('click', onSaveAs);
      saveWarningDialog.addEventListener('cancel', onDialogCancel);

      saveWarningDialog.showModal();
      saveAsBtn?.focus();
    });
  }

  function showToast(message, tone = 'info', durationMs = 3800) {
    if (!toastEl) return;
    if (toastTimer) clearTimeout(toastTimer);
    toastEl.textContent = message;
    toastEl.dataset.tone = tone;
    toastEl.hidden = false;
    toastTimer = setTimeout(() => {
      toastEl.hidden = true;
    }, durationMs);
  }

  function beginHostLoadingIndicator(fileName) {
    hostLoadingDepth += 1;
    el.beginLoadingIndicator?.(fileName);
  }

  function releaseHostLoadingIndicator(all = false) {
    if (all) {
      while (hostLoadingDepth > 0) {
        hostLoadingDepth -= 1;
        el.endLoadingIndicator?.(false);
      }
      return;
    }
    if (hostLoadingDepth > 0) {
      hostLoadingDepth -= 1;
      el.endLoadingIndicator?.(false);
    }
  }

  function presentDesktopError(payloadOrErr, fallback) {
    const formatted = formatDesktopError(payloadOrErr, fallback);
    if (formatted.persistent) {
      lastPersistentErrorPayload = {
        code: payloadOrErr?.code,
        details: payloadOrErr?.details,
        message: payloadOrErr?.message,
      };
      hideToast();
      el.showErrorMessage?.(formatted.text);
    } else {
      showToast(formatted.text, 'error');
    }
  }

  function applyTheme(nextTheme, notifyHost = true) {
    currentTheme = nextTheme === 'dark' ? 'dark' : 'light';
    if (!document.documentElement.classList.contains('rs-print-mode')) {
      document.documentElement.setAttribute('data-rs-theme', currentTheme);
    }
    el.setAttribute('theme', currentTheme);

    const sun = document.getElementById('icon-theme-sun');
    const moon = document.getElementById('icon-theme-moon');
    if (sun && moon) {
      const hideSun = currentTheme !== 'dark';
      const hideMoon = currentTheme === 'dark';
      sun.hidden = hideSun;
      moon.hidden = hideMoon;
      if (hideSun) sun.setAttribute('hidden', '');
      else if (typeof sun.removeAttribute === 'function') sun.removeAttribute('hidden');
      if (hideMoon) moon.setAttribute('hidden', '');
      else if (typeof moon.removeAttribute === 'function') moon.removeAttribute('hidden');
    }

    if (notifyHost && isNativeDesktopHost) {
      void callHostRpc('app.setTheme', { theme: currentTheme }).catch(() => {});
    }
  }

  function renderTabBar() {
    if (!tabListEl) return;
    tabListEl.innerHTML = '';
    let activeBtn = null;

    for (const tab of tabs) {
      const isSelected = tab.tabId === activeTabId;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-doc-tab';
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', isSelected ? 'true' : 'false');
      btn.dataset.tabId = String(tab.tabId);
      btn.title = tab.filePath || tab.title;

      const badge = document.createElement('span');
      badge.className = 'rs-tab-badge';
      badge.textContent = tab.formatBadge || 'XLSX';

      const titleSpan = document.createElement('span');
      titleSpan.className = 'rs-tab-title';
      titleSpan.textContent = tab.title;

      btn.append(badge, titleSpan);

      if (tab.dirty) {
        const dot = document.createElement('span');
        dot.className = 'rs-tab-dirty';
        dot.title = l10n().dirtyTooltip;
        btn.appendChild(dot);
      }

      const closeSpan = document.createElement('span');
      closeSpan.className = 'rs-tab-close';
      closeSpan.setAttribute('role', 'button');
      closeSpan.setAttribute('tabindex', '0');
      closeSpan.setAttribute('aria-label', l10n().closeTabAria(tab.title));
      closeSpan.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';

      closeSpan.addEventListener('click', (ev) => {
        ev.stopPropagation();
        if (dialogInFlight) return;
        void closeTab(tab.tabId);
      });
      closeSpan.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          ev.stopPropagation();
          if (dialogInFlight) return;
          void closeTab(tab.tabId);
        }
      });

      btn.addEventListener('click', () => {
        if (dialogInFlight) return;
        if (tab.tabId !== activeTabId) {
          void switchToTab(tab.tabId);
        }
      });

      btn.appendChild(closeSpan);
      tabListEl.appendChild(btn);
      if (isSelected) {
        activeBtn = btn;
      }
    }

    activeBtn?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
  }

  async function exportCurrentXlsxBytes() {
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    const t0 = now();
    const bytes = await el.saveXlsx();
    lastExportMs = Math.max(0, now() - t0);
    return bytes;
  }

  async function exportCurrentXlsxBase64() {
    const bytes = await exportCurrentXlsxBytes();
    return uint8ToBase64(bytes);
  }

  async function uploadRecoveryBytes(tabId, bytes, seq, versionAtExport = null) {
    if (inFlightRecoveryUpload && inFlightRecoveryUpload.tabId === tabId) {
      await settleInFlightRecoveryUpload({ tabId, abort: true });
    }
    const controller = typeof AbortController === 'function' ? new AbortController() : null;
    const signal = controller ? controller.signal : undefined;

    const runUpload = async () => {
      if (ipcToken && typeof fetch === 'function' && window.location?.protocol !== 'file:') {
        try {
          const url = `/__ipc/recovery-save?tabId=${encodeURIComponent(String(tabId))}&seq=${encodeURIComponent(String(seq))}`;
          const fetchOpts = {
            method: 'POST',
            headers: {
              'Content-Type': 'application/octet-stream',
              'X-RS-IPC-Token': ipcToken,
            },
            body: bytes,
          };
          if (signal) {
            fetchOpts.signal = signal;
          }
          const resp = await fetch(url, fetchOpts);
          if (resp.ok) {
            return await resp.json().catch(() => ({ ok: true }));
          }
          const errBody = await resp.json().catch(() => null);
          const errCode = typeof errBody?.error?.code === 'string' ? errBody.error.code : null;
          if (errCode === 'TAB_NOT_FOUND' || resp.status === 410) {
            const tabGoneErr = new Error(errBody?.error?.message || `Không tìm thấy thẻ #${tabId}.`);
            tabGoneErr.code = 'TAB_NOT_FOUND';
            tabGoneErr.isHttpFailure = true;
            throw tabGoneErr;
          }
          // Fall back to JSON-RPC `recovery.save` ONLY when the binary endpoint itself is absent
          // (plain non-IPC 404/405/501 without a structured IPC error code — `#44-8`).
          const isMissingEndpoint =
            !errCode && (resp.status === 404 || resp.status === 405 || resp.status === 501);
          if (!isMissingEndpoint) {
            const msg = errBody?.error?.message || `Recovery upload failed (${resp.status})`;
            const uploadErr = new Error(msg);
            uploadErr.code = errCode || 'RECOVERY_UPLOAD_FAILED';
            uploadErr.isHttpFailure = true;
            throw uploadErr;
          }
        } catch (err) {
          if (err && (err.isHttpFailure || err.name === 'AbortError' || signal?.aborted)) {
            throw err;
          }
          // Fallback to JSON-RPC when custom-protocol binary endpoint is unavailable (e.g. headless harness)
        }
      }
      if (signal?.aborted) {
        const abortErr = new Error('Recovery upload aborted');
        abortErr.name = 'AbortError';
        throw abortErr;
      }
      return callHostRpc('recovery.save', {
        tabId,
        snapshotSeq: seq,
        xlsxBase64: uint8ToBase64(bytes),
      });
    };

    const uploadPromise = runUpload();
    const entry = { tabId, seq, versionAtExport, controller, promise: uploadPromise };
    inFlightRecoveryUpload = entry;
    try {
      return await uploadPromise;
    } finally {
      if (inFlightRecoveryUpload === entry) {
        inFlightRecoveryUpload = null;
      }
    }
  }

  async function flushActiveTabRecoveryIfChanged(targetTabId) {
    if (!isNativeDesktopHost || targetTabId === null) return false;
    snapshotTabUnsupportedReport(targetTabId);
    cancelScheduledAutosave();
    if (inFlightRecoveryUpload && inFlightRecoveryUpload.tabId === targetTabId) {
      const sameVersion =
        inFlightRecoveryUpload.versionAtExport !== null &&
        inFlightRecoveryUpload.versionAtExport === currentContentVersion();
      await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: !sameVersion });
    }
    const tab = tabs.find((t) => t.tabId === targetTabId);
    if (!tab || !tab.dirty || !hasUnsavedVersionChange(targetTabId)) {
      return false;
    }
    const versionAtExport = currentContentVersion();
    const seq = nextTabSnapshotSeq(targetTabId);
    const bytes = await exportCurrentXlsxBytes();
    if (seq < (tabSnapshotSeq.get(targetTabId) || 0)) {
      return false;
    }
    const res = await uploadRecoveryBytes(targetTabId, bytes, seq, versionAtExport);
    if (!res?.staleIgnored && versionAtExport !== null) {
      advanceTabSavedContentVersion(targetTabId, versionAtExport);
    }
    return true;
  }

  async function performLoadWorkbookBytesIntoGrid(bytes, tabId, expectedGen) {
    if (expectedGen !== tabLoadGeneration) {
      return;
    }
    // Cancel any open overwrite warning modal if an external open replaces the active grid!
    if (
      activeSaveWarningCancel &&
      typeof tabId === 'number' &&
      (tabId !== activeTabId || (loadedTabId !== null && tabId !== loadedTabId))
    ) {
      activeSaveWarningCancel();
    }
    // Preserve unsaved edits and unsupported-content flags of the previously loaded tab before swapping bytes
    const prevLoadedId = loadedTabId !== null ? loadedTabId : activeTabId;
    if (
      isNativeDesktopHost &&
      prevLoadedId !== null &&
      typeof tabId === 'number' &&
      tabId !== prevLoadedId
    ) {
      snapshotTabUnsupportedReport(prevLoadedId);
      try {
        await flushActiveTabRecoveryIfChanged(prevLoadedId);
      } catch (flushErr) {
        console.warn('[desktop-bridge] recovery flush failed before loading new tab bytes', flushErr);
        presentDesktopError(flushErr, l10n().errSaveRecovery);
      }
      if (expectedGen !== tabLoadGeneration) {
        return;
      }
    }

    // If switching away from a LAN-shared tab on Desktop, detach the grid's live WS binding
    // so remote deltas for the shared tab never mutate another tab's view!
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      typeof tabId === 'number' &&
      tabId !== lanSharedSession.tabId &&
      activeCollabClient
    ) {
      await disconnectLocalCollabClient();
      if (expectedGen !== tabLoadGeneration) {
        return;
      }
    }

    suppressDirtyDepth += 1;
    try {
      await el.loadBytes(bytes, false);
      if (expectedGen !== tabLoadGeneration) {
        return;
      }
      lastPersistentErrorPayload = null;
      if (typeof tabId === 'number') {
        activeTabId = tabId;
        loadedTabId = tabId;
        const ver = currentContentVersion();
        if (ver !== null) {
          tabSavedContentVersion.set(tabId, ver);
        }
        snapshotTabUnsupportedReport(tabId);
        tabViewFlagsSnapshot.set(tabId, snapshotActiveViewFlags());
      }
      renderTabBar();
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }

    // Re-attach live LAN session when switching back to the actively shared tab
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      activeTabId === lanSharedSession.tabId &&
      !activeCollabClient &&
      lanSharedSession.localWsUrl &&
      lanSharedSession.roomId &&
      lanSharedSession.pin
    ) {
      try {
        await connectGridToLanRoom(
          lanSharedSession.localWsUrl,
          lanSharedSession.roomId,
          lanSharedSession.pin,
          l10n().hostDisplayName,
        );
      } catch (err) {
        console.warn('[desktop-bridge] LAN live reconnect failed after tab switch', err);
        presentDesktopError(err, l10n().errLanReconnect);
      }
    }
  }

  function loadWorkbookBytesIntoGrid(bytes, tabId) {
    const gen = ++tabLoadGeneration;
    return enqueueTabTransition(() => performLoadWorkbookBytesIntoGrid(bytes, tabId, gen));
  }

  function switchToTab(nextTabId) {
    if (dialogInFlight) return Promise.resolve();
    const switchGen = ++tabLoadGeneration;
    return enqueueTabTransition(async () => {
      if (dialogInFlight || switchGen !== tabLoadGeneration) return;
      try {
        const prevTabId = activeTabId;
        if (prevTabId !== null && prevTabId !== nextTabId) {
          snapshotTabUnsupportedReport(prevTabId);
          try {
            await flushActiveTabRecoveryIfChanged(prevTabId);
            await settleInFlightRecoveryUpload({ tabId: prevTabId, abort: false });
          } catch (flushErr) {
            console.warn('[desktop-bridge] recovery flush failed on tab switch; aborting switch', flushErr);
            presentDesktopError(flushErr, l10n().errSaveRecovery);
            return;
          }
          if (switchGen !== tabLoadGeneration) return;
        }
        const switchParams = { tabId: nextTabId };
        if (prevTabId !== null && prevTabId !== nextTabId && tabSnapshotSeq.has(prevTabId)) {
          switchParams.previousTabId = prevTabId;
          switchParams.previousSnapshotSeq = tabSnapshotSeq.get(prevTabId);
        }
        const res = await callHostRpc('tab.switch', switchParams);
        if (switchGen !== tabLoadGeneration) return;
        syncTabStateFromResult(res);
        if (res.delivery === 'inline-base64' && res.xlsxBase64) {
          await performLoadWorkbookBytesIntoGrid(
            base64ToUint8(res.xlsxBase64),
            res.activeTabId,
            switchGen,
          );
        }
      } catch (err) {
        presentDesktopError(err, l10n().errSwitchTab);
      }
    });
  }

  async function closeTab(targetTabId) {
    if (dialogInFlight) return;
    const tab = tabs.find((t) => t.tabId === targetTabId);
    if (tab && tab.dirty) {
      const ok = window.confirm(l10n().confirmCloseTab(tab.title));
      if (!ok) return;
    }
    try {
      if (targetTabId === activeTabId) {
        cancelScheduledAutosave();
      }
      await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: true });
      if (loadedTabId === targetTabId) {
        loadedTabId = null;
      }
      const closingLanSharedTab =
        Boolean(lanSharedSession && lanSharedSession.tabId === targetTabId);
      if (closingLanSharedTab) {
        lanSharedSession = null;
        await disconnectLocalCollabClient();
      }
      const res = await callHostRpc('tab.close', {
        tabId: targetTabId,
        discardRecovery: true,
      });
      tabSavedContentVersion.delete(targetTabId);
      tabSnapshotSeq.delete(targetTabId);
      tabUnsupportedReports.delete(targetTabId);
      tabViewFlagsSnapshot.delete(targetTabId);
      if (closingLanSharedTab) {
        updateLanUi({ active: false });
      }
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
    } catch (err) {
      presentDesktopError(err, l10n().errCloseTab);
    }
  }

  function syncTabStateFromResult(res) {
    if (!res || typeof res !== 'object') return;
    const prevActive = activeTabId;
    if (Array.isArray(res.tabs)) {
      tabs = res.tabs;
    }
    if (typeof res.activeTabId === 'number') {
      activeTabId = res.activeTabId;
    } else if (res.tab && typeof res.tab.tabId === 'number') {
      activeTabId = res.tab.tabId;
    }
    if (activeSaveWarningCancel && activeTabId !== prevActive) {
      activeSaveWarningCancel();
    }
    renderTabBar();
  }

  function scheduleCrashRecoveryAutosave() {
    if (!isNativeDesktopHost || activeTabId === null) return;
    cancelScheduledAutosave();
    const scheduledTabId = activeTabId;
    const delayMs = Math.min(10000, Math.max(1800, Math.round(lastExportMs * 25)));
    autosaveTimer = setTimeout(() => {
      autosaveTimer = null;
      const runCheckpoint = async () => {
        autosaveIdleId = null;
        if (activeTabId !== scheduledTabId || closeInFlight || dialogInFlight) return;
        if (!hasUnsavedVersionChange(scheduledTabId)) return;
        try {
          const versionAtExport = currentContentVersion();
          const seq = nextTabSnapshotSeq(scheduledTabId);
          const bytes = await exportCurrentXlsxBytes();
          if (activeTabId !== scheduledTabId || closeInFlight || dialogInFlight) return;
          if (seq < (tabSnapshotSeq.get(scheduledTabId) || 0)) return;
          if (!hasUnsavedVersionChange(scheduledTabId)) return;
          const res = await uploadRecoveryBytes(scheduledTabId, bytes, seq, versionAtExport);
          consecutiveAutosaveFailures = 0;
          if (!res?.staleIgnored && versionAtExport !== null) {
            advanceTabSavedContentVersion(scheduledTabId, versionAtExport);
          }
        } catch (err) {
          if (err && (err.name === 'AbortError' || err.code === 'TAB_NOT_FOUND')) {
            return;
          }
          consecutiveAutosaveFailures += 1;
          console.warn('[desktop-bridge] background recovery autosave failed', err);
          if (consecutiveAutosaveFailures >= 2) {
            showToast(l10n().errAutosaveRecovery, 'error', 6000);
          }
        }
      };
      if (typeof window.requestIdleCallback === 'function') {
        autosaveIdleId = window.requestIdleCallback(
          () => {
            void runCheckpoint();
          },
          { timeout: 600 },
        );
      } else {
        void runCheckpoint();
      }
    }, delayMs);
  }

  async function handleHostCloseRequested() {
    if (!isNativeDesktopHost || closeInFlight) return;
    closeInFlight = true;
    try {
      const hadPendingUpload = inFlightRecoveryUpload !== null;
      const hadPendingDebounce =
        autosaveTimer !== null || autosaveIdleId !== null || hadPendingUpload;
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ abort: true });

      const closingTabId = activeTabId;
      const currentTab = tabs.find((t) => t.tabId === closingTabId);
      const activeIsDirty = Boolean((currentTab && currentTab.dirty) || hadPendingDebounce);
      const snapshotSeq = closingTabId !== null ? nextTabSnapshotSeq(closingTabId) : null;
      let latestB64 = null;
      if (activeIsDirty && closingTabId !== null) {
        try {
          latestB64 = await exportCurrentXlsxBase64();
        } catch {
          latestB64 = null;
        }
      }

      const prepParams = {
        tabId: closingTabId,
        dirty: activeIsDirty,
        xlsxBase64: latestB64,
      };
      if (snapshotSeq !== null) {
        prepParams.snapshotSeq = snapshotSeq;
      }
      const prep = await callHostRpc('app.prepareClose', prepParams);

      if (prep?.canCloseImmediately) {
        await callHostRpc('app.confirmClose', { confirm: true, discardRecovery: false });
        return;
      }

      const dirtyList = Array.isArray(prep?.dirtyTabs)
        ? prep.dirtyTabs
        : tabs.filter((t) => t.dirty);
      const previewNames = dirtyList
        .slice(0, 3)
        .map((t) => `"${t.title}"`)
        .join(', ');
      const extraSuffix =
        dirtyList.length > 3 ? l10n().confirmCloseExtra(dirtyList.length - 3) : '';
      const confirmed = window.confirm(
        l10n().confirmCloseApp(dirtyList.length, previewNames, extraSuffix),
      );
      await callHostRpc('app.confirmClose', {
        confirm: Boolean(confirmed),
        discardRecovery: false,
      });
    } catch {
      try {
        const anyDirty = tabs.some((t) => t.dirty);
        const ok = !anyDirty || window.confirm(l10n().confirmCloseFallback);
        await callHostRpc('app.confirmClose', {
          confirm: Boolean(ok),
          discardRecovery: false,
        });
      } catch {
        // Host watchdog handles fatal transport disconnect
      }
    } finally {
      closeInFlight = false;
    }
  }

  function markActiveTabDirty() {
    if (isSuppressingDirty() || !isNativeDesktopHost || activeTabId === null) return;
    const current = tabs.find((t) => t.tabId === activeTabId);
    if (current && !current.dirty) {
      current.dirty = true;
      renderTabBar();
      void callHostRpc('tab.markDirty', {
        tabId: activeTabId,
        dirty: true,
        activeSheetIndex: el.backend.getActiveSheetIndex(),
      }).catch(() => {});
    }
    scheduleCrashRecoveryAutosave();
  }

  // Mark active tab dirty & schedule %LOCALAPPDATA%\RSpreadsheet\recovery checkpoint on user edits
  el.addEventListener('rs-cell-change', (ev) => {
    if (isSuppressingDirty() || !isNativeDesktopHost || activeTabId === null) return;
    if (ev.detail?.kind === 'load') return;
    if (
      ev.detail?.kind === 'sheet' ||
      ev.detail?.kind === 'undo' ||
      ev.detail?.kind === 'redo' ||
      ev.detail?.kind === 'remote-delta'
    ) {
      tabViewFlagsSnapshot.set(activeTabId, snapshotActiveViewFlags());
    }
    markActiveTabDirty();
  });

  // Persisted sheet view flags (`showGridlines`, `showFormulas`) also mark the tab dirty & autosave
  el.addEventListener('rs-view-change', () => {
    if (isSuppressingDirty() || !isNativeDesktopHost || activeTabId === null) return;
    const nextSnap = snapshotActiveViewFlags();
    const prevSnap = tabViewFlagsSnapshot.get(activeTabId);
    if (prevSnap === undefined || nextSnap === prevSnap) return;
    tabViewFlagsSnapshot.set(activeTabId, nextSnap);
    markActiveTabDirty();
  });

  /* --- File Operations --- */

  async function handleNewTab() {
    if (dialogInFlight) return;
    try {
      if (activeTabId !== null) {
        await flushActiveTabRecoveryIfChanged(activeTabId);
      }
      const res = await callHostRpc('tab.new', {});
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
    } catch (err) {
      presentDesktopError(err, l10n().errNewTab);
    }
  }

  async function handleOpenDialog() {
    if (dialogInFlight) return;
    dialogInFlight = true;
    syncAnimationsPaused();
    try {
      const res = await callHostRpc('file.openDialog', {}, 0);
      if (!res.cancelled) {
        syncTabStateFromResult(res);
      }
    } catch (err) {
      presentDesktopError(err, l10n().errOpenFile);
    } finally {
      dialogInFlight = false;
      syncAnimationsPaused();
    }
  }

  async function handleSave(forceSaveAs = false, explicitTabId = null) {
    if (!isNativeDesktopHost || dialogInFlight) return false;
    const savingTabId = typeof explicitTabId === 'number' ? explicitTabId : activeTabId;
    if (savingTabId === null || savingTabId !== activeTabId) return false;
    if (loadedTabId !== null && loadedTabId !== savingTabId) return false;
    const currentTab = tabs.find((t) => t.tabId === savingTabId);
    const liveReport = el.getUnsupportedContent?.();
    const unsupportedReport = mergeUnsupportedReports(
      tabUnsupportedReports.get(savingTabId) || null,
      liveReport?.hasUnsupported ? liveReport : null,
    );
    const isOverwriteXlsx =
      !forceSaveAs &&
      Boolean(currentTab?.filePath) &&
      (currentTab?.formatBadge === 'XLSX' || /\.xls[xm]$/i.test(String(currentTab?.filePath || '')));

    if (isOverwriteXlsx && unsupportedReport?.hasUnsupported) {
      dialogInFlight = true;
      syncAnimationsPaused();
      let decision = 'cancel';
      try {
        decision = await promptDesktopSaveWarning(unsupportedReport);
      } finally {
        dialogInFlight = false;
        syncAnimationsPaused();
      }
      if (
        decision === 'cancel' ||
        activeTabId !== savingTabId ||
        (loadedTabId !== null && loadedTabId !== savingTabId)
      ) {
        return false;
      }
      if (decision === 'save-as') {
        return handleSave(true, savingTabId);
      }
    }

    if (activeTabId !== savingTabId || (loadedTabId !== null && loadedTabId !== savingTabId)) {
      return false;
    }

    dialogInFlight = true;
    syncAnimationsPaused();
    let didSave = false;
    try {
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: savingTabId, abort: true });
      if (activeTabId !== savingTabId || (loadedTabId !== null && loadedTabId !== savingTabId)) {
        return false;
      }
      const versionAtExport = currentContentVersion();
      const snapshotSeq = nextTabSnapshotSeq(savingTabId);
      const xlsxBase64 = await exportCurrentXlsxBase64();
      if (activeTabId !== savingTabId || (loadedTabId !== null && loadedTabId !== savingTabId)) {
        return false;
      }
      const method = forceSaveAs ? 'file.saveAs' : 'file.save';
      const params = forceSaveAs
        ? { tabId: savingTabId, xlsxBase64, snapshotSeq }
        : { tabId: savingTabId, xlsxBase64, snapshotSeq, promptIfSaveAsRequired: true };
      const res = await callHostRpc(method, params, 0);
      if (res && res.saved) {
        didSave = true;
        el.clearUnsupportedContent?.();
        tabUnsupportedReports.delete(savingTabId);
        tabViewFlagsSnapshot.set(savingTabId, snapshotActiveViewFlags());
        if (versionAtExport !== null) {
          advanceTabSavedContentVersion(savingTabId, versionAtExport);
        }
        syncTabStateFromResult(res);
        showToast(l10n().savedToast(res.tab?.title || l10n().defaultWorkbookName), 'success');
      }
    } catch (err) {
      presentDesktopError(err, l10n().errSaveFile);
    } finally {
      dialogInFlight = false;
      syncAnimationsPaused();
    }
    return didSave;
  }

  /* --- Vector Print Preview & Light-Paper PDF Export --- */

  function readPrintSetupControls() {
    const paperSize = document.getElementById('print-paper-size')?.value || 'A4';
    const orientation = document.getElementById('print-orientation')?.value || 'portrait';
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const repeatRowsRaw = Number(document.getElementById('print-repeat-rows')?.value || 0);
    const repeatHeaderRows = Number.isFinite(repeatRowsRaw) ? Math.max(0, Math.min(20, Math.trunc(repeatRowsRaw))) : 0;
    const showGridlines = Boolean(document.getElementById('print-gridlines')?.checked);
    const showHeadings = Boolean(document.getElementById('print-headings')?.checked);

    return {
      paperSize,
      orientation,
      fitMode,
      scalePercent: 100,
      marginsMm: {
        top: 19.05,
        right: 17.78,
        bottom: 19.05,
        left: 17.78,
        header: 7.62,
        footer: 7.62,
      },
      repeatHeaderRows,
      repeatHeaderCols: 0,
      showGridlines,
      showHeadings,
      locale: currentLocale,
      footerTemplate: l10n().printFooterTemplate,
    };
  }

  function renderCurrentPrintHtml() {
    const setup = readPrintSetupControls();
    const activeTab = tabs.find((t) => t.tabId === activeTabId);
    const title = activeTab?.title || 'RSpreadsheet';
    return {
      setup,
      html: el.controller.generatePrintHtml(title, setup),
    };
  }

  function refreshPrintPreviewIframe() {
    if (!printPreviewFrame) return;
    const { html } = renderCurrentPrintHtml();
    printPreviewFrame.srcdoc = html;
  }

  function enterLightPaperPrintDom(html, options = {}) {
    const showEscapeBar = Boolean(options.showEscapeBar);
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, 'text/html');
    printHost.innerHTML = '';

    for (const st of doc.querySelectorAll('style')) {
      const cloned = document.createElement('style');
      cloned.textContent = st.textContent;
      printHost.appendChild(cloned);
    }

    if (showEscapeBar) {
      const escapeBar = document.createElement('div');
      escapeBar.id = 'rs-print-escape-bar';
      escapeBar.className = 'rs-print-escape-bar rs-no-print';
      escapeBar.setAttribute('role', 'region');
      escapeBar.setAttribute('aria-label', l10n().printEscapeRegion);

      const label = document.createElement('span');
      label.className = 'rs-print-escape-text';
      label.textContent = l10n().printEscapeText;

      const exitBtn = document.createElement('button');
      exitBtn.type = 'button';
      exitBtn.id = 'btn-exit-print-mode';
      exitBtn.className = 'rs-primary-btn rs-btn-sm';
      exitBtn.textContent = l10n().printExitBtn;
      exitBtn.addEventListener('click', () => exitLightPaperPrintDom());

      escapeBar.append(label, exitBtn);
      printHost.appendChild(escapeBar);
    }

    const wrap = document.createElement('div');
    wrap.className = 'rs-print-document-body';
    wrap.innerHTML = doc.body ? doc.body.innerHTML : html;
    printHost.appendChild(wrap);

    document.documentElement.setAttribute('data-rs-theme', 'light');
    document.documentElement.classList.add('rs-print-mode');
    printHost.setAttribute('aria-hidden', 'false');
    inPrintMode = true;
    syncAnimationsPaused();

    if (showEscapeBar) {
      document.getElementById('btn-exit-print-mode')?.focus();
    }
  }

  function exitLightPaperPrintDom() {
    document.documentElement.classList.remove('rs-print-mode');
    document.documentElement.setAttribute('data-rs-theme', currentTheme);
    if (printHost) {
      printHost.setAttribute('aria-hidden', 'true');
      printHost.innerHTML = '';
    }
    inPrintMode = false;
    syncAnimationsPaused();
  }

  window.addEventListener(
    'keydown',
    (ev) => {
      if (
        ev.key === 'Escape' &&
        document.documentElement.classList.contains('rs-print-mode')
      ) {
        ev.preventDefault();
        ev.stopPropagation();
        exitLightPaperPrintDom();
      }
    },
    true,
  );

  window.addEventListener('beforeprint', () => {
    if (
      !document.documentElement.classList.contains('rs-print-mode') &&
      printHost &&
      printHost.innerHTML.trim().length === 0
    ) {
      try {
        const { html } = renderCurrentPrintHtml();
        enterLightPaperPrintDom(html, { showEscapeBar: true });
      } catch (err) {
        console.warn('[desktop-bridge] beforeprint render failed', err);
      }
    }
  });

  window.addEventListener('afterprint', () => {
    if (document.documentElement.classList.contains('rs-print-mode')) {
      exitLightPaperPrintDom();
    }
  });

  function openPrintDialog() {
    if (!printDialog) return;
    refreshPrintPreviewIframe();
    if (!printDialog.open) {
      printDialog.showModal();
    }
  }

  async function handleExportPdf() {
    if (dialogInFlight) return;
    dialogInFlight = true;
    syncAnimationsPaused();
    try {
      const { setup, html } = renderCurrentPrintHtml();
      printDialog?.close();
      enterLightPaperPrintDom(html, { showEscapeBar: false });
      // Allow 1 layout frame so WebView2 renders the Light-Paper vector table before PrintToPdf
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      const res = await callHostRpc('print.exportPdf', {
        tabId: activeTabId,
        setup,
      }, 0);
      if (res?.exported) {
        showToast(l10n().pdfExported(res.path), 'success');
      }
    } catch (err) {
      presentDesktopError(err, l10n().errExportPdf);
    } finally {
      dialogInFlight = false;
      exitLightPaperPrintDom();
    }
  }

  async function handleSystemPrint() {
    const { html } = renderCurrentPrintHtml();
    printDialog?.close();
    // Populate `#rs-print-host` synchronously BEFORE `window.print()` / `ShowPrintUI` so both
    // LAN browser colleagues (`/s/<room>`) and Desktop WebView2 render full vector Light-Paper output!
    enterLightPaperPrintDom(html, { showEscapeBar: true });

    if (!isNativeDesktopHost) {
      try {
        window.print();
      } catch (err) {
        exitLightPaperPrintDom();
        presentDesktopError(err, l10n().errBrowserPrint);
      }
      return;
    }

    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    try {
      await callHostRpc('print.showSystemDialog', {}, 0);
    } catch (err) {
      exitLightPaperPrintDom();
      presentDesktopError(err, l10n().errSystemPrint);
    }
  }

  /* --- 1-Click LAN Collaboration --- */

  async function disconnectLocalCollabClient() {
    if (detachCollabFn) {
      try {
        detachCollabFn();
      } catch {
        // Ignore
      }
      detachCollabFn = null;
    }
    if (activeCollabClient) {
      try {
        await activeCollabClient.disconnect();
      } catch {
        // Ignore
      }
      activeCollabClient = null;
    }
  }

  async function connectGridToLanRoom(wsUrl, roomId, pin, displayName) {
    await disconnectLocalCollabClient();
    const client = new LanCollabClient(
      {
        endpointUrl: wsUrl,
        roomId,
        displayName,
        auth: { kind: 'pin', token: pin },
        reconnect: { enabled: true },
      },
      { handshakeTimeoutMs: 6000 },
    );
    activeCollabClient = client;
    detachCollabFn = el.attachCollabSession(client, displayName);
    await client.connect(el.backend.collabStateVector());
  }

  function updateLanUi(status) {
    lastLanStatus = status || { active: false };
    const isActive = Boolean(status?.active);
    if (lanBtn) {
      lanBtn.dataset.lanActive = isActive ? 'true' : 'false';
    }
    if (lanLiveDot) {
      lanLiveDot.hidden = !isActive;
    }
    if (lanBtnLabel) {
      lanBtnLabel.textContent = isActive
        ? l10n().lanSharing(status.activePeers ?? 0)
        : l10n().lanLabel;
    }

    if (!isActive) {
      if (lanInactivePanel) lanInactivePanel.hidden = false;
      if (lanActivePanel) lanActivePanel.hidden = true;
      if (lanPollTimer) {
        clearInterval(lanPollTimer);
        lanPollTimer = null;
      }
      return;
    }

    if (lanInactivePanel) lanInactivePanel.hidden = true;
    if (lanActivePanel) lanActivePanel.hidden = false;
    if (lanUrlInput) lanUrlInput.value = status.primaryHttpUrl || '';
    if (lanPinDisplay) lanPinDisplay.textContent = status.pin || '------';
    if (lanQrBox && status.qrSvg) {
      // `qrSvg` is generated deterministically in Rust `lan_server.rs` (`<svg ...><rect .../><path .../></svg>`)
      lanQrBox.innerHTML = status.qrSvg;
    }
    if (lanPeerSummary) {
      const peers = status.activePeers ?? 0;
      lanPeerSummary.textContent = l10n().lanPeerSummary(peers);
    }

    async function pollLanStatusOnce() {
      if (document.hidden || dialogInFlight || lanPollInFlight || !isNativeDesktopHost) {
        return;
      }
      lanPollInFlight = true;
      try {
        const latest = await callHostRpc('lan.status', {});
        updateLanUi(latest);
      } catch {
        // Ignore transient poll error
      } finally {
        lanPollInFlight = false;
      }
    }

    if (!lanPollTimer && isNativeDesktopHost) {
      lanPollTimer = setInterval(() => {
        void pollLanStatusOnce();
      }, 3000);
    }
  }

  if (typeof document.addEventListener === 'function') {
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && lanPollTimer && !dialogInFlight && !lanPollInFlight && isNativeDesktopHost) {
        lanPollInFlight = true;
        void callHostRpc('lan.status', {})
          .then((latest) => updateLanUi(latest))
          .catch(() => {})
          .finally(() => {
            lanPollInFlight = false;
          });
      }
    });
  }

  async function handleLanStart() {
    if (!isNativeDesktopHost || dialogInFlight) return;
    const sharedTabId = activeTabId;
    if (sharedTabId === null || (loadedTabId !== null && loadedTabId !== sharedTabId)) return;
    const startBtn = document.getElementById('btn-lan-start');
    if (startBtn) startBtn.disabled = true;
    try {
      const currentTab = tabs.find((t) => t.tabId === sharedTabId);
      const liveReport = el.getUnsupportedContent?.();
      const unsupportedReport = mergeUnsupportedReports(
        tabUnsupportedReports.get(sharedTabId) || null,
        liveReport?.hasUnsupported ? liveReport : null,
      );
      const isExistingXlsx =
        Boolean(currentTab?.filePath) &&
        (currentTab?.formatBadge === 'XLSX' || /\.xls[xm]$/i.test(String(currentTab?.filePath || '')));

      if (isExistingXlsx && unsupportedReport?.hasUnsupported) {
        dialogInFlight = true;
        syncAnimationsPaused();
        let decision = 'cancel';
        try {
          decision = await promptDesktopSaveWarning(unsupportedReport);
        } finally {
          dialogInFlight = false;
          syncAnimationsPaused();
        }
        if (
          decision === 'cancel' ||
          activeTabId !== sharedTabId ||
          (loadedTabId !== null && loadedTabId !== sharedTabId)
        ) {
          return;
        }
        if (decision === 'save-as') {
          const savedAs = await handleSave(true, sharedTabId);
          if (
            !savedAs ||
            activeTabId !== sharedTabId ||
            (loadedTabId !== null && loadedTabId !== sharedTabId)
          ) {
            return;
          }
        } else {
          // User acknowledged overwriting original .xlsx during LAN autosave / stop flush
          el.clearUnsupportedContent?.();
          tabUnsupportedReports.delete(sharedTabId);
        }
      }

      if (activeTabId !== sharedTabId || (loadedTabId !== null && loadedTabId !== sharedTabId)) {
        return;
      }

      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: sharedTabId, abort: true });
      if (activeTabId !== sharedTabId || (loadedTabId !== null && loadedTabId !== sharedTabId)) {
        return;
      }
      const snapshotSeq = nextTabSnapshotSeq(sharedTabId);
      const xlsxBase64 = await exportCurrentXlsxBase64();
      if (activeTabId !== sharedTabId || (loadedTabId !== null && loadedTabId !== sharedTabId)) {
        return;
      }
      const lanParams = {
        tabId: sharedTabId,
        xlsxBase64,
        snapshotSeq,
      };
      const status = await callHostRpc('lan.start', lanParams);
      lanSharedSession = status?.active
        ? {
            tabId: status.tabId ?? sharedTabId,
            localWsUrl: status.localWsUrl,
            roomId: status.roomId,
            pin: status.pin,
          }
        : null;
      updateLanUi(status);
      if (status.localWsUrl && status.roomId && status.pin) {
        try {
          await connectGridToLanRoom(
            status.localWsUrl,
            status.roomId,
            status.pin,
            l10n().hostDisplayName,
          );
          const refreshed = await callHostRpc('lan.status', {});
          updateLanUi(refreshed);
        } catch (connectErr) {
          console.warn('[desktop-bridge] host WS connect failed after lan.start; rolling back LAN server', connectErr);
          lanSharedSession = null;
          await disconnectLocalCollabClient();
          await callHostRpc('lan.stop', {}).catch((stopErr) => {
            console.warn('[desktop-bridge] lan.stop rollback failed', stopErr);
          });
          updateLanUi({ active: false });
          throw connectErr;
        }
      }
      showToast(l10n().lanStarted, 'success');
    } catch (err) {
      presentDesktopError(err, l10n().errLanStart);
    } finally {
      if (startBtn) startBtn.disabled = false;
    }
  }

  async function handleLanStop() {
    const stopBtn = document.getElementById('btn-lan-stop');
    if (stopBtn) stopBtn.disabled = true;
    try {
      lanSharedSession = null;
      await disconnectLocalCollabClient();
      const res = await callHostRpc('lan.stop', {});
      syncTabStateFromResult(res);
      if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      updateLanUi(res);
      showToast(l10n().lanStopped, 'success');
    } catch (err) {
      presentDesktopError(err, l10n().errLanStop);
    } finally {
      if (stopBtn) stopBtn.disabled = false;
    }
  }

  /* --- Host -> JS Event & Zero-Copy SharedBuffer Receivers --- */

  function handleIncomingHostMessage(rawMsg) {
    let msg = rawMsg;
    if (typeof msg === 'string') {
      try {
        msg = JSON.parse(msg);
      } catch {
        return;
      }
    }
    if (!msg || typeof msg !== 'object') return;

    if (msg.type === 'response' && typeof msg.requestId === 'string') {
      const entry = pendingRequests.get(msg.requestId);
      if (entry) {
        pendingRequests.delete(msg.requestId);
        if (entry.timer) clearTimeout(entry.timer);
        if (msg.ok) {
          entry.resolve(msg.result);
        } else {
          const err = new Error(msg.error?.message || l10n().errIpcGeneric);
          err.code = msg.error?.code;
          err.details = msg.error?.details;
          entry.reject(err);
        }
      }
      return;
    }

    if (msg.type === 'event') {
      switch (msg.event) {
        case 'desktop-load-start':
          beginHostLoadingIndicator(msg.payload?.fileName);
          break;
        case 'desktop-load-end':
          releaseHostLoadingIndicator(false);
          break;
        case 'desktop-tabs-changed':
          syncTabStateFromResult(msg.payload);
          break;
        case 'desktop-tab-bytes': {
          const fromAsyncOpen = msg.payload?.fromAsyncOpen === true;
          if (msg.payload?.xlsxBase64) {
            void loadWorkbookBytesIntoGrid(
              base64ToUint8(msg.payload.xlsxBase64),
              msg.payload.tabId,
            )
              .catch((err) => {
                presentDesktopError(err, l10n().errOpenFile);
              })
              .finally(() => {
                if (fromAsyncOpen) releaseHostLoadingIndicator(false);
              });
          } else if (fromAsyncOpen) {
            releaseHostLoadingIndicator(false);
          }
          break;
        }
        case 'desktop-error': {
          presentDesktopError(msg.payload, l10n().errGenericApp);
          break;
        }
        case 'desktop-window-close-requested':
          void handleHostCloseRequested();
          break;
        case 'desktop-window-focus':
          window.__rsHostSetFocused?.(Boolean(msg.payload?.focused));
          break;
        default:
          break;
      }
    }
  }

  window.__RS_DESKTOP_ON_HOST_MESSAGE__ = handleIncomingHostMessage;

  if (webview) {
    webview.addEventListener('message', (ev) => {
      handleIncomingHostMessage(ev.data);
    });

    // Zero-copy WebView2 SharedBuffer receiver — immediately releases & ACKs buffer so Rust `.Close()`s the OS handle!
    webview.addEventListener('sharedbufferreceived', async (ev) => {
      let meta = ev.additionalData;
      if (typeof meta === 'string') {
        try {
          meta = JSON.parse(meta);
        } catch {
          meta = {};
        }
      }
      const transferId = typeof meta?.transferId === 'string' ? meta.transferId : '';
      const tabId = typeof meta?.tabId === 'number' ? meta.tabId : activeTabId;
      const fromAsyncOpen = meta?.fromAsyncOpen === true;
      const sharedBuf = ev.getBuffer();
      let copied = null;

      try {
        const len =
          typeof meta?.byteLength === 'number' && meta.byteLength >= 0
            ? Math.min(meta.byteLength, sharedBuf.byteLength)
            : sharedBuf.byteLength;
        copied = new Uint8Array(len);
        copied.set(new Uint8Array(sharedBuf, 0, len));
      } finally {
        try {
          webview.releaseBuffer(sharedBuf);
        } catch {
          // Ignore if already closed
        }
        if (transferId && isNativeDesktopHost) {
          void callHostRpc('file.ackSharedBuffer', { transferId }).catch(() => {});
        }
      }

      if (copied && copied.byteLength > 0) {
        try {
          await loadWorkbookBytesIntoGrid(copied, tabId);
        } catch (err) {
          presentDesktopError(err, l10n().errSharedBuf);
        } finally {
          if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        }
      } else if (fromAsyncOpen) {
        releaseHostLoadingIndicator(false);
      }
    });
  }

  /* --- UI Event Listeners & Keyboard Shortcuts --- */

  document.getElementById('btn-new-tab')?.addEventListener('click', () => void handleNewTab());
  document.getElementById('btn-open-file')?.addEventListener('click', () => void handleOpenDialog());
  document.getElementById('btn-save-file')?.addEventListener('click', () => void handleSave(false));
  document.getElementById('btn-save-as')?.addEventListener('click', () => void handleSave(true));
  document.getElementById('btn-print-pdf')?.addEventListener('click', () => openPrintDialog());
  document.getElementById('btn-share-lan')?.addEventListener('click', () => lanDialog?.showModal());
  document.getElementById('btn-toggle-theme')?.addEventListener('click', () => {
    applyTheme(currentTheme === 'dark' ? 'light' : 'dark', true);
  });
  localeSelectEl?.addEventListener('change', (ev) => {
    const next = ev?.target?.value;
    if (next) applyLocale(next, true);
  });

  document.getElementById('btn-lan-start')?.addEventListener('click', () => void handleLanStart());
  document.getElementById('btn-lan-stop')?.addEventListener('click', () => void handleLanStop());

  async function copyTextToClipboard(text) {
    try {
      if (typeof navigator !== 'undefined' && typeof navigator.clipboard?.writeText === 'function') {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch {
      // Fall through to legacy textarea copy fallback
    }
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      if (ta.style) {
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
      }
      document.body?.appendChild?.(ta);
      ta.select?.();
      const copied = typeof document.execCommand === 'function' ? Boolean(document.execCommand('copy')) : false;
      ta.remove?.();
      return copied;
    } catch {
      return false;
    }
  }

  document.getElementById('btn-copy-lan-url')?.addEventListener('click', () => {
    void (async () => {
      if (!lanUrlInput?.value) return;
      const ok = await copyTextToClipboard(lanUrlInput.value);
      showToast(ok ? l10n().copiedLanUrl : l10n().errCopyClipboard, ok ? 'success' : 'error', ok ? 2200 : 4000);
    })();
  });
  document.getElementById('btn-copy-lan-pin')?.addEventListener('click', () => {
    void (async () => {
      const pin = lanPinDisplay?.textContent?.trim();
      if (!pin || pin === '------') return;
      const ok = await copyTextToClipboard(pin);
      showToast(ok ? l10n().copiedLanPin : l10n().errCopyClipboard, ok ? 'success' : 'error', ok ? 2200 : 4000);
    })();
  });

  for (const id of [
    'print-paper-size',
    'print-orientation',
    'print-fit-mode',
    'print-repeat-rows',
    'print-gridlines',
    'print-headings',
  ]) {
    document.getElementById(id)?.addEventListener('change', () => refreshPrintPreviewIframe());
  }
  document.getElementById('btn-export-pdf')?.addEventListener('click', () => void handleExportPdf());
  document.getElementById('btn-system-print')?.addEventListener('click', () => void handleSystemPrint());

  for (const closeBtn of document.querySelectorAll('[data-close-dialog]')) {
    closeBtn.addEventListener('click', () => {
      const targetId = closeBtn.getAttribute('data-close-dialog');
      if (targetId) {
        document.getElementById(targetId)?.close();
      }
    });
  }

  document.getElementById('btn-recovery-restore')?.addEventListener('click', async () => {
    const first = recoverableSessions[0];
    if (!first) return;
    try {
      const res = await callHostRpc('recovery.restore', { tabId: first.tabId });
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      recoverableSessions.shift();
      updateRecoveryBanner();
      showToast(l10n().restoredToast(first.title), 'success');
    } catch (err) {
      presentDesktopError(err, l10n().errRestore);
    }
  });

  document.getElementById('btn-recovery-discard')?.addEventListener('click', async () => {
    for (const s of recoverableSessions) {
      try {
        await callHostRpc('recovery.discard', { tabId: s.tabId });
      } catch {
        // Best effort
      }
    }
    recoverableSessions = [];
    updateRecoveryBanner();
  });

  function updateRecoveryBanner() {
    if (!recoveryBanner || !recoverySummary) return;
    if (recoverableSessions.length === 0) {
      recoveryBanner.hidden = true;
      return;
    }
    const first = recoverableSessions[0];
    recoverySummary.textContent = l10n().recoverySummary(first.title, recoverableSessions.length);
    recoveryBanner.hidden = false;
  }

  let lanRecoveryBusy = false;

  function setLanRecoveryButtonsBusy(busy) {
    lanRecoveryBusy = busy;
    const restoreBtn = document.getElementById('btn-lan-recovery-restore');
    const discardBtn = document.getElementById('btn-lan-recovery-discard');
    if (restoreBtn) restoreBtn.disabled = busy;
    if (discardBtn) discardBtn.disabled = busy;
  }

  document.getElementById('btn-lan-recovery-restore')?.addEventListener('click', async () => {
    if (lanRecoveryBusy) return;
    const target = recoverableLanSessions[0];
    if (!target) return;
    const targetSessionId = target.sessionId;
    setLanRecoveryButtonsBusy(true);
    try {
      const res = await callHostRpc('lanRecovery.restore', { sessionId: targetSessionId });
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      recoverableLanSessions = recoverableLanSessions.filter((s) => s.sessionId !== targetSessionId);
      updateLanRecoveryBanner();
      showToast(l10n().lanRestoredToast(target.title), 'success');
    } catch (err) {
      presentDesktopError(err, l10n().errLanRestore);
    } finally {
      setLanRecoveryButtonsBusy(false);
    }
  });

  document.getElementById('btn-lan-recovery-discard')?.addEventListener('click', async () => {
    if (lanRecoveryBusy) return;
    const target = recoverableLanSessions[0];
    if (!target) return;
    const targetSessionId = target.sessionId;
    setLanRecoveryButtonsBusy(true);
    try {
      await callHostRpc('lanRecovery.discard', { sessionId: targetSessionId });
      recoverableLanSessions = recoverableLanSessions.filter((s) => s.sessionId !== targetSessionId);
      updateLanRecoveryBanner();
      showToast(l10n().lanDiscardedToast, 'info');
    } catch (err) {
      presentDesktopError(err, l10n().errLanDiscard);
    } finally {
      setLanRecoveryButtonsBusy(false);
    }
  });

  function updateLanRecoveryBanner() {
    if (!lanRecoveryBanner || !lanRecoverySummary) return;
    if (recoverableLanSessions.length === 0) {
      lanRecoveryBanner.hidden = true;
      return;
    }
    const first = recoverableLanSessions[0];
    lanRecoverySummary.textContent = l10n().lanRecoverySummary(
      first.title,
      recoverableLanSessions.length,
      Boolean(first.corrupt),
    );
    const restoreBtn = document.getElementById('btn-lan-recovery-restore');
    if (restoreBtn) {
      restoreBtn.hidden = Boolean(first.corrupt);
    }
    lanRecoveryBanner.hidden = false;
  }

  // Intercept cancelable `rs-print-request` from `<r-spreadsheet>` (Ctrl+P or print action)
  // so Desktop opens ONLY `#rs-print-dialog` and never duplicates core's internal print modal.
  el.addEventListener('rs-print-request', (ev) => {
    ev.preventDefault();
    openPrintDialog();
  });

  // Global Desktop Keyboard Accelerators (Ctrl+O, Ctrl+S, Ctrl+Shift+S, Ctrl+N, Ctrl+P, Ctrl+W, Ctrl+Tab)
  window.addEventListener('keydown', (ev) => {
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (!ctrl || dialogInFlight) return;
    const key = ev.key.toLowerCase();

    if (key === 'o' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleOpenDialog();
    } else if (key === 's' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleSave(ev.shiftKey);
    } else if (key === 'n' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleNewTab();
    } else if (key === 'p') {
      ev.preventDefault();
      if (!printDialog?.open) {
        openPrintDialog();
      }
    } else if (key === 'w' && isNativeDesktopHost && activeTabId !== null) {
      ev.preventDefault();
      void closeTab(activeTabId);
    } else if (ev.key === 'Tab' && isNativeDesktopHost && tabs.length > 1) {
      ev.preventDefault();
      const idx = tabs.findIndex((t) => t.tabId === activeTabId);
      const step = ev.shiftKey ? -1 : 1;
      const next = tabs[(idx + step + tabs.length) % tabs.length];
      if (next) {
        void switchToTab(next.tabId);
      }
    }
  });

  /* --- Startup Handshake: Native Desktop Host vs Browser LAN Colleague --- */

  if (isNativeDesktopHost) {
    const envInfo = await callHostRpc('app.getEnv', {});
    ipcToken = typeof envInfo.ipcToken === 'string' && envInfo.ipcToken.length > 0
      ? envInfo.ipcToken
      : null;
    if (typeof envInfo.locale === 'string' && envInfo.locale.trim().length > 0) {
      applyLocale(envInfo.locale, false, false);
    } else {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    }
    applyTheme(envInfo.theme || 'light', false);
    syncTabStateFromResult(envInfo);
    recoverableSessions = Array.isArray(envInfo.recoverableSessions)
      ? envInfo.recoverableSessions
      : [];
    recoverableLanSessions = Array.isArray(envInfo.recoverableLanSessions)
      ? envInfo.recoverableLanSessions
      : [];
    updateRecoveryBanner();
    updateLanRecoveryBanner();
    updateLanUi(envInfo.lanStatus);
  } else if (window.location.pathname.startsWith('/s/')) {
    // Colleague opened `http://<lan-ip>:<port>/s/<room>` in Chrome / Edge / Safari
    let roomId = '';
    try {
      roomId = decodeURIComponent(window.location.pathname.slice(3)).split('/')[0].trim();
    } catch {
      roomId = '';
    }
    if (!roomId) {
      showToast(l10n().errInvalidLanRoomUrl, 'error', 6000);
      return;
    }
    for (const id of ['btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as', 'btn-share-lan']) {
      const btn = document.getElementById(id);
      if (btn) btn.hidden = true;
    }
    tabs = [{ tabId: 1, title: l10n().lanRoomTitle(roomId), formatBadge: 'LAN', dirty: false }];
    activeTabId = 1;
    renderTabBar();

    const joinDialog = document.getElementById('rs-join-lan-dialog');
    const joinForm = document.getElementById('form-join-lan');
    const joinErr = document.getElementById('join-lan-error');
    joinDialog?.showModal();

    joinForm?.addEventListener('submit', async (ev) => {
      ev.preventDefault();
      if (joinErr) joinErr.hidden = true;
      const nameVal = document.getElementById('join-display-name')?.value?.trim() || l10n().colleagueDefault;
      const pinVal = document.getElementById('join-pin-input')?.value?.trim() || '';
      const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const wsUrl = `${proto}//${window.location.host}/ws/${encodeURIComponent(roomId)}`;
      try {
        await connectGridToLanRoom(wsUrl, roomId, pinVal, nameVal);
        joinDialog?.close();
        showToast(l10n().joinedLan(roomId), 'success');
      } catch (err) {
        if (joinErr) {
          const localizedMismatch =
            typeof formatCollabProtocolMismatchError === 'function' &&
            typeof getChromeMessages === 'function'
              ? formatCollabProtocolMismatchError(err, getChromeMessages(currentLocale))
              : null;
          joinErr.textContent = localizedMismatch || err.message || l10n().errJoinLan;
          joinErr.hidden = false;
        }
      }
    });
  }
}

bootstrap().catch((err) => {
  const toastEl = document.getElementById('rs-toast');
  if (toastEl) {
    const loc = detectInitialDesktopLocale(document.getElementById('rs-host'));
    const fallback = DESKTOP_MESSAGES[loc] || DESKTOP_MESSAGES['vi-VN'];
    toastEl.textContent = fallback.errBootstrap(err instanceof Error ? err.message : String(err));
    toastEl.dataset.tone = 'error';
    toastEl.hidden = false;
  }
});
