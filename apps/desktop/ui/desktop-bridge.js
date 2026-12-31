/**
 * RSpreadsheet Standalone Desktop UI Bridge (`apps/desktop/ui/desktop-bridge.js`)
 *
 * Connects the Warm Stone multi-tab Desktop shell + `<r-spreadsheet>` (`@rspreadsheet/core` +
 * `@rspreadsheet/wasm` 506 Excel 365 functions + `@rspreadsheet/collab` LAN CRDT) to the native
 * Rust `wry`/`tao` host over `window.ipc.postMessage(JSON.stringify(...))` and zero-copy
 * WebView2 `CoreWebView2SharedBuffer` (`sharedbufferreceived`), with automatic Web-Colleague
 * join fallback when opened over `http://<lan-ip>:<port>/s/<room>`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  EmptyPlaceholderBackend,
  SUPPORTED_LOCALES,
  WORKBOOK_TEMPLATES,
  WasmBackendAdapter,
  applyWorkbookTemplate,
  defineSpreadsheetElement,
  detectBrowserLocale,
  formatCollabProtocolMismatchError,
  getChromeMessages,
  normalizeSupportedLocale,
  pickLocalizedTemplateText,
} from '@rspreadsheet/core';
import { LanCollabClient } from '@rspreadsheet/collab';

const DESKTOP_LOCALE_STORAGE_KEY = 'rs-desktop-locale';
const BUILTIN_DESKTOP_LOCALES = new Set(['vi-VN', 'en-US', 'zh-CN']);
const inflightDesktopLocaleLoads = new Map();
const DESKTOP_PRIMARY_LOCALE_MAP = Object.freeze({
  en: 'en-US',
  vi: 'vi-VN',
  hi: 'hi-IN',
  es: 'es-ES',
  fr: 'fr-FR',
  ar: 'ar-SA',
  bn: 'bn-BD',
  pt: 'pt-BR',
  ru: 'ru-RU',
  ur: 'ur-PK',
  id: 'id-ID',
  in: 'id-ID',
  de: 'de-DE',
  ja: 'ja-JP',
  tr: 'tr-TR',
  ko: 'ko-KR',
  it: 'it-IT',
  th: 'th-TH',
  fa: 'fa-IR',
  pl: 'pl-PL',
  uk: 'uk-UA',
  nl: 'nl-NL',
  ms: 'ms-MY',
  fil: 'fil-PH',
  tl: 'fil-PH',
  ro: 'ro-RO',
  cs: 'cs-CZ',
  el: 'el-GR',
  sv: 'sv-SE',
  hu: 'hu-HU',
  he: 'he-IL',
  iw: 'he-IL',
  da: 'da-DK',
});

function matchDesktopLocaleTag(raw) {
  if (!raw || typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (trimmed.length < 2) return null;
  const parts = trimmed.toLowerCase().replace(/_/g, '-').split('-');
  const primary = parts[0] || '';
  if (primary === 'zh') {
    const s = parts[1] || '';
    const t = parts[2] || '';
    return s === 'tw' || s === 'hk' || s === 'mo' || s === 'hant' || t === 'tw' || t === 'hk' || t === 'mo'
      ? 'zh-TW'
      : 'zh-CN';
  }
  return DESKTOP_PRIMARY_LOCALE_MAP[primary] || null;
}

function normalizeDesktopLocale(raw) {
  if (typeof normalizeSupportedLocale === 'function') {
    return normalizeSupportedLocale(raw);
  }
  return matchDesktopLocaleTag(raw) || 'en-US';
}

function detectDesktopBrowserLocale() {
  if (typeof detectBrowserLocale === 'function') {
    return detectBrowserLocale();
  }
  if (typeof navigator !== 'undefined') {
    if (Array.isArray(navigator.languages)) {
      for (const candidate of navigator.languages) {
        const matched = matchDesktopLocaleTag(candidate);
        if (matched) return matched;
      }
    }
    if (typeof navigator.language === 'string') {
      const matched = matchDesktopLocaleTag(navigator.language);
      if (matched) return matched;
    }
  }
  return 'en-US';
}

async function loadDesktopLocalePack(localeCode) {
  const code = normalizeDesktopLocale(localeCode);
  if (BUILTIN_DESKTOP_LOCALES.has(code) || DESKTOP_MESSAGES[code]) {
    return DESKTOP_MESSAGES[code] || DESKTOP_MESSAGES['en-US'];
  }
  const existing = inflightDesktopLocaleLoads.get(code);
  if (existing) return existing;
  const pending = import(`./locales/${code.toLowerCase()}.js`)
    .then((mod) => {
      inflightDesktopLocaleLoads.delete(code);
      const pack = mod?.default ?? mod?.DESKTOP_LOCALE_PACK ?? null;
      if (pack && typeof pack === 'object') {
        DESKTOP_MESSAGES[code] = { ...DESKTOP_MESSAGES['en-US'], ...pack };
      }
      return DESKTOP_MESSAGES[code] || DESKTOP_MESSAGES['en-US'];
    })
    .catch(() => {
      inflightDesktopLocaleLoads.delete(code);
      return DESKTOP_MESSAGES['en-US'];
    });
  inflightDesktopLocaleLoads.set(code, pending);
  return pending;
}

function normalizeDesktopDisplayPath(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/^[\\/]{2}[?.][\\/]unc[\\/]/i.test(s)) {
    const tail = s.slice(8).replace(/^[\\/]+/, '').replace(/[\\/]+/g, '\\');
    return tail ? `\\\\${tail}` : '';
  }
  if (/^[\\/]{2}\?[\\/]/.test(s)) {
    return s.slice(4).replace(/[\\/]+/g, '\\');
  }
  if (/^[\\/]{2}[^?./\\]/.test(s)) {
    const tail = s.slice(2).replace(/^[\\/]+/, '').replace(/[\\/]+/g, '\\');
    return tail ? `\\\\${tail}` : '';
  }
  return s;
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
    recoveryConflictTitle: 'Xung đột bản sao khôi phục:',
    recoveryConflictRestore: 'Khôi phục ra bản mới',
    recoveryConflictDiscardOpen: 'Bỏ nháp & mở tệp trên đĩa',
    recoveryConflictDiscardMissing: 'Bỏ bản nháp',
    recoveryConflictSummary: (title, missing) =>
      missing
        ? `Tệp gốc của "${title}" không còn trên ổ đĩa sau sự cố. Khôi phục bản nháp sang thẻ mới để lưu riêng, hoặc bỏ bản nháp.`
        : `Tệp gốc của "${title}" trên ổ đĩa đã thay đổi sau thời điểm sự cố. Khôi phục bản nháp sang thẻ mới để đối chiếu, hoặc bỏ bản nháp và mở tệp mới trên đĩa.`,
    conflictRestoredToast: (title) =>
      `Đã khôi phục bản nháp "${title}" sang thẻ mới. Chọn "Lưu thành..." để lưu tệp đối chiếu.`,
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
    paperCustom: (w, h) => `Tùy chỉnh (${w} × ${h} mm)`,
    printFooterTemplate: 'Trang &P / &N',
    lanStart: 'Bật chia sẻ LAN',
    lanUrlLabel: 'Địa chỉ mở trên trình duyệt người tham gia',
    copy: 'Sao chép',
    lanPinLabel: 'Mã PIN phiên (6 chữ số)',
    copyPin: 'Sao chép PIN',
    lanPeerSummary: (peers) => `Đang mở trên mạng nội bộ · ${peers} kết nối đang hoạt động`,
    lanStop: 'Dừng chia sẻ & Lưu .xlsx',
    printDialogTitle: 'Thiết lập trang in & Xuất PDF Vector',
    printScope: 'Phạm vi in',
    scopeActiveSheet: 'Trang tính hiện tại',
    scopeSelection: (a1) => (a1 ? `Chỉ vùng đang chọn (${a1})` : 'Chỉ vùng đang chọn'),
    scopeWorkbook: 'Toàn bộ sổ tính',
    ignorePrintArea: 'Bỏ qua vùng in đã đặt',
    printPagesMode: 'Trang xuất',
    printPagesAll: (n) => `Tất cả các trang (${n})`,
    printPagesRange: 'Từ trang … đến trang …',
    printPageFrom: 'Từ',
    printPageTo: 'Đến',
    printLargeDocWarn: (n) =>
      `Tài liệu gồm ${n} trang. Giới hạn dải trang hoặc bật co giãn cột trước khi xuất.`,
    paperSize: 'Khổ giấy',
    orientation: 'Hướng giấy',
    portrait: 'Dọc',
    landscape: 'Ngang',
    fitMode: 'Co giãn vừa trang',
    fitColumns: 'Vừa tất cả cột trên 1 trang',
    fitRows: 'Vừa tất cả dòng trên 1 trang',
    fitSheet: 'Vừa toàn bộ trang tính trên 1 trang',
    fitActual: 'Kích thước gốc (100%)',
    fitCustom: 'Tùy chỉnh số trang ngang × dọc',
    scalePercent: 'Tỉ lệ (%)',
    fitWide: 'Trang ngang (0 = tự động)',
    fitTall: 'Trang dọc (0 = tự động)',
    marginsPreset: 'Lề trang',
    marginNormal: 'Bình thường (19,1 / 17,8 mm)',
    marginNarrow: 'Hẹp (19,1 / 6,4 mm)',
    marginWide: 'Rộng (25,4 / 25,4 mm)',
    marginCustom: 'Tùy chỉnh (mm)',
    marginTop: 'Trên',
    marginRight: 'Phải',
    marginBottom: 'Dưới',
    marginLeft: 'Trái',
    centerHoriz: 'Căn giữa trang theo chiều ngang',
    centerVert: 'Căn giữa trang theo chiều dọc',
    repeatRows: 'Lặp dòng tiêu đề',
    repeatCols: 'Lặp cột bên trái',
    pageOrder: 'Thứ tự đánh trang',
    orderDownOver: 'Dọc xuống trước, sang ngang sau',
    orderOverDown: 'Sang ngang trước, dọc xuống sau',
    printGridlines: 'In đường kẻ lưới ô',
    printHeadings: 'In tiêu đề dòng/cột (A, B, C / 1, 2, 3)',
    printBlackWhite: 'In đen trắng',
    headerLabel: 'Đầu trang',
    footerLabel: 'Chân trang',
    hfNone: 'Không in',
    hfFileSheet: 'Tên tệp — Trang tính (&F — &A)',
    hfSheetDate: 'Trang tính & Ngày (&A · &D)',
    hfPageTotal: 'Số trang (Trang &P / &N)',
    hfCustom: 'Mẫu tùy chỉnh',
    firstPageAria: 'Trang đầu',
    prevPageAria: 'Trang trước',
    nextPageAria: 'Trang sau',
    lastPageAria: 'Trang cuối',
    pageIndicator: (cur, tot) => `Trang ${cur} / ${tot}`,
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
    closeUnsavedLead: (count) => `Có ${count} bảng tính chưa lưu:`,
    closeTabTitle: 'Đóng thẻ',
    closeTabHint: 'Đóng thẻ sẽ xóa các thay đổi chưa lưu và bản sao tự động.',
    closeTabAccept: 'Đóng và bỏ thay đổi',
    closeAppTitle: 'Đóng ứng dụng',
    closeAppHint: 'Bản sao tự động được giữ lại. Mở lại ứng dụng, sau đó bấm "Khôi\u00a0phục" để tiếp tục chỉnh sửa.',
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
        ? `Không đọc/ghi được tệp "${fileName}". Kiểm tra quyền truy cập hoặc đóng tệp ở ứng dụng khác, sau đó thử lại.`
        : 'Không đọc/ghi được tệp. Kiểm tra quyền truy cập hoặc đóng tệp ở ứng dụng khác, sau đó thử lại.',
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
    errPrintBusy: 'Đang thực hiện thao tác in hoặc xuất PDF khác. Chờ tác vụ hiện tại hoàn tất, sau đó thử lại.',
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
    templateBtnLabel: 'Mẫu mới',
    templateBtnTitle: 'Mở kho mẫu bảng tính',
    startRecentHeading: 'Gần đây',
    startRecentEmptyTitle: 'Chưa có bảng tính mở gần đây',
    startRecentEmptyHint: 'Các tệp .xlsx, .xls và .csv đã mở hoặc lưu sẽ xuất hiện tại đây.',
    startOpenOtherLabel: 'Mở bảng tính khác...',
    startHeading: 'Tạo bảng tính mới',
    startSubtitle: 'Chọn bảng tính trống hoặc mẫu nghiệp vụ tích hợp sẵn công thức Excel.',
    startBackLabel: 'Quay lại bảng tính (Esc)',
    startDonateLabel: 'Ủng hộ tác giả',
    startDonateTitle: 'Giới thiệu & Ủng hộ tác giả',
    aboutDonateMenu: 'Giới thiệu & Ủng hộ tác giả…',
    donateDialogTitle: 'Giới thiệu & Ủng hộ tác giả',
    aboutDesc:
      'Ứng dụng bảng tính độc lập mã nguồn mở chạy bằng nhân Rust & WebAssembly, tương thích công thức Excel và chia sẻ mạng nội bộ.',
    donateSectionHeading: 'Ủng hộ qua chuyển khoản ngân hàng / Wise / Remitly',
    donateLblCurrency: 'Loại tiền nhận:',
    donateCurrencyNote: '(Đồng Việt Nam)',
    donateLblHolder: 'Chủ tài khoản:',
    donateLblBank: 'Ngân hàng:',
    donateBankNote: '(Ngân hàng TMCP Công Thương Việt Nam)',
    donateLblAccount: 'Số tài khoản:',
    donateLblRef: 'Nội dung chuyển:',
    donateValRef: 'Tên hoặc lời nhắn của bạn',
    vietQrCaption: 'Quét VietQR · NAPAS 247',
    copiedAccountHolder: 'Đã sao chép tên chủ tài khoản.',
    copiedAccountNumber: 'Đã sao chép số tài khoản.',
    recentRemoveAria: (title) => `Xóa "${title}" khỏi danh sách Gần đây`,
    errRecentFileMissing: (filePath) =>
      filePath
        ? `Không tìm thấy tệp "${filePath}" trên ổ đĩa. Mục này đã được xóa khỏi danh sách Gần đây.`
        : 'Không tìm thấy tệp trên ổ đĩa. Mục này đã được xóa khỏi danh sách Gần đây.',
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
    recoveryConflictTitle: 'Recovery copy conflict:',
    recoveryConflictRestore: 'Restore as New Copy',
    recoveryConflictDiscardOpen: 'Discard Draft & Open Disk File',
    recoveryConflictDiscardMissing: 'Discard Draft',
    recoveryConflictSummary: (title, missing) =>
      missing
        ? `The original file for "${title}" is no longer on disk after the crash. Restore the draft into a new tab to save separately, or discard the draft.`
        : `The original file for "${title}" changed on disk after the crash. Restore the draft into a new tab for comparison, or discard the draft and open the updated disk file.`,
    conflictRestoredToast: (title) =>
      `Restored draft "${title}" into a new tab. Use "Save As..." to save a comparison copy.`,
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
    paperCustom: (w, h) => `Custom (${w} × ${h} mm)`,
    printFooterTemplate: 'Page &P / &N',
    lanStart: 'Start LAN Share',
    lanUrlLabel: 'Browser URL for teammates',
    copy: 'Copy',
    lanPinLabel: 'Session PIN (6 digits)',
    copyPin: 'Copy PIN',
    lanPeerSummary: (peers) => `Live on local network · ${peers} active connection(s)`,
    lanStop: 'Stop Sharing & Save .xlsx',
    printDialogTitle: 'Print Setup & Vector PDF Export',
    printScope: 'Print scope',
    scopeActiveSheet: 'Active sheet',
    scopeSelection: (a1) => (a1 ? `Current selection (${a1})` : 'Current selection'),
    scopeWorkbook: 'Entire workbook',
    ignorePrintArea: 'Ignore set print area',
    printPagesMode: 'Pages',
    printPagesAll: (n) => `All pages (${n})`,
    printPagesRange: 'Page range',
    printPageFrom: 'From',
    printPageTo: 'To',
    printLargeDocWarn: (n) =>
      `Document spans ${n} pages. Restrict the page range or fit columns before exporting.`,
    paperSize: 'Paper size',
    orientation: 'Orientation',
    portrait: 'Portrait',
    landscape: 'Landscape',
    fitMode: 'Page scaling',
    fitColumns: 'Fit all columns on 1 page',
    fitRows: 'Fit all rows on 1 page',
    fitSheet: 'Fit entire sheet on 1 page',
    fitActual: 'Actual size (100%)',
    fitCustom: 'Fit to M wide × N tall',
    scalePercent: 'Scale (%)',
    fitWide: 'Pages wide (0 = auto)',
    fitTall: 'Pages tall (0 = auto)',
    marginsPreset: 'Margins',
    marginNormal: 'Normal (19.1 / 17.8 mm)',
    marginNarrow: 'Narrow (19.1 / 6.4 mm)',
    marginWide: 'Wide (25.4 / 25.4 mm)',
    marginCustom: 'Custom (mm)',
    marginTop: 'Top',
    marginRight: 'Right',
    marginBottom: 'Bottom',
    marginLeft: 'Left',
    centerHoriz: 'Center on page horizontally',
    centerVert: 'Center on page vertically',
    repeatRows: 'Repeat header rows',
    repeatCols: 'Repeat left columns',
    pageOrder: 'Page order',
    orderDownOver: 'Down, then over',
    orderOverDown: 'Over, then down',
    printGridlines: 'Print gridlines',
    printHeadings: 'Print row/column headings (A, B, C / 1, 2, 3)',
    printBlackWhite: 'Black and white',
    headerLabel: 'Header',
    footerLabel: 'Footer',
    hfNone: 'None',
    hfFileSheet: 'Workbook — Sheet (&F — &A)',
    hfSheetDate: 'Sheet & Date (&A · &D)',
    hfPageTotal: 'Page number (Page &P / &N)',
    hfCustom: 'Custom template',
    firstPageAria: 'First page',
    prevPageAria: 'Previous page',
    nextPageAria: 'Next page',
    lastPageAria: 'Last page',
    pageIndicator: (cur, tot) => `Page ${cur} of ${tot}`,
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
    closeUnsavedLead: (count) => (count === 1 ? '1 unsaved workbook:' : `${count} unsaved workbooks:`),
    closeTabTitle: 'Close Tab',
    closeTabHint: 'Closing the tab deletes the unsaved changes and the autosave copy.',
    closeTabAccept: 'Close and Discard',
    closeAppTitle: 'Close App',
    closeAppHint: 'Autosave copies are kept. Reopen the app, then select "Restore" to continue editing.',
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
    templateBtnLabel: 'Templates',
    templateBtnTitle: 'Open workbook template gallery',
    startRecentHeading: 'Recent',
    startRecentEmptyTitle: 'No recent workbooks',
    startRecentEmptyHint: 'Workbooks you open or save (.xlsx, .xls, .csv) appear here.',
    startOpenOtherLabel: 'Open Other Workbooks...',
    startHeading: 'Create a new workbook',
    startSubtitle: 'Start with a blank grid or a business template pre-built with live Excel formulas.',
    startBackLabel: 'Back to workbook (Esc)',
    startDonateLabel: 'Support Author',
    startDonateTitle: 'About & Support Author',
    aboutDonateMenu: 'About & Support Author…',
    donateDialogTitle: 'About & Support Author',
    aboutDesc:
      'Open-source standalone spreadsheet powered by a Rust & WebAssembly engine, with Excel formula compatibility and local network collaboration.',
    donateSectionHeading: 'Donate via Wise / Remitly (Vietnam Bank Transfer)',
    donateLblCurrency: "Recipient's Currency:",
    donateCurrencyNote: '(Vietnamese Dong)',
    donateLblHolder: 'Account Holder Name:',
    donateLblBank: 'Bank Name:',
    donateBankNote: '(Vietnam Joint Stock Commercial Bank for Industry and Trade)',
    donateLblAccount: 'Account Number:',
    donateLblRef: 'Reference / Message:',
    donateValRef: 'Your name or message',
    vietQrCaption: 'Scan VietQR · NAPAS 247',
    copiedAccountHolder: 'Copied account holder name.',
    copiedAccountNumber: 'Copied account number.',
    recentRemoveAria: (title) => `Remove "${title}" from Recent`,
    errRecentFileMissing: (filePath) =>
      filePath
        ? `File "${filePath}" was moved or deleted on disk. Removed from Recent.`
        : 'File was moved or deleted on disk. Removed from Recent.',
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
    recoveryConflictTitle: '自动恢复副本冲突：',
    recoveryConflictRestore: '恢复为新副本',
    recoveryConflictDiscardOpen: '放弃草稿并打开磁盘文件',
    recoveryConflictDiscardMissing: '放弃草稿',
    recoveryConflictSummary: (title, missing) =>
      missing
        ? `崩溃后磁盘上已找不到“${title}”的原文件。可将草稿恢复到新标签页另存，或放弃草稿。`
        : `崩溃后磁盘上的“${title}”原文件已发生变化。可将草稿恢复到新标签页进行比对，或放弃草稿并打开磁盘上的最新文件。`,
    conflictRestoredToast: (title) =>
      `已将草稿“${title}”恢复到新标签页。请使用“另存为...”保存比对副本。`,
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
    paperCustom: (w, h) => `自定义 (${w} × ${h} mm)`,
    printFooterTemplate: '第 &P / &N 页',
    lanStart: '开启局域网共享',
    lanUrlLabel: '同事浏览器访问地址',
    copy: '复制',
    lanPinLabel: '会话 PIN 码（6 位数字）',
    copyPin: '复制 PIN',
    lanPeerSummary: (peers) => `局域网运行中 · ${peers} 个在线连接`,
    lanStop: '停止共享并保存 .xlsx',
    printDialogTitle: '页面设置与导出矢量 PDF',
    printScope: '打印范围',
    scopeActiveSheet: '当前工作表',
    scopeSelection: (a1) => (a1 ? `仅当前选区 (${a1})` : '仅当前选区'),
    scopeWorkbook: '整个工作簿',
    ignorePrintArea: '忽略已设打印区域',
    printPagesMode: '打印页码',
    printPagesAll: (n) => `全部页 (${n})`,
    printPagesRange: '指定页码范围',
    printPageFrom: '从',
    printPageTo: '至',
    printLargeDocWarn: (n) => `文档共 ${n} 页。导出前请限定页码范围或启用列缩放。`,
    paperSize: '纸张大小',
    orientation: '纸张方向',
    portrait: '纵向',
    landscape: '横向',
    fitMode: '页面缩放',
    fitColumns: '所有列缩为一页宽',
    fitRows: '所有行缩为一页高',
    fitSheet: '整个工作表缩为一页',
    fitActual: '原始大小 (100%)',
    fitCustom: '自定义页宽 × 页高',
    scalePercent: '缩放比例 (%)',
    fitWide: '页宽 (0 = 自动)',
    fitTall: '页高 (0 = 自动)',
    marginsPreset: '页边距',
    marginNormal: '常规 (19.1 / 17.8 mm)',
    marginNarrow: '窄 (19.1 / 6.4 mm)',
    marginWide: '宽 (25.4 / 25.4 mm)',
    marginCustom: '自定义 (mm)',
    marginTop: '上',
    marginRight: '右',
    marginBottom: '下',
    marginLeft: '左',
    centerHoriz: '水平居中于页面',
    centerVert: '垂直居中于页面',
    repeatRows: '重复标题行',
    repeatCols: '左侧重复标题列',
    pageOrder: '分页顺序',
    orderDownOver: '先列后行',
    orderOverDown: '先行后列',
    printGridlines: '打印单元格网格线',
    printHeadings: '打印行号与列标 (A, B, C / 1, 2, 3)',
    printBlackWhite: '单色打印（黑白）',
    headerLabel: '页眉',
    footerLabel: '页脚',
    hfNone: '无',
    hfFileSheet: '文件名 — 工作表 (&F — &A)',
    hfSheetDate: '工作表与日期 (&A · &D)',
    hfPageTotal: '页码 (第 &P / &N 页)',
    hfCustom: '自定义模板',
    firstPageAria: '第一页',
    prevPageAria: '上一页',
    nextPageAria: '下一页',
    lastPageAria: '最后一页',
    pageIndicator: (cur, tot) => `第 ${cur} / ${tot} 页`,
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
    closeUnsavedLead: (count) => `有 ${count} 个工作簿尚未保存：`,
    closeTabTitle: '关闭标签页',
    closeTabHint: '关闭标签页将删除未保存的更改和自动副本。',
    closeTabAccept: '关闭并放弃更改',
    closeAppTitle: '关闭应用',
    closeAppHint: '自动副本将保留。重新打开应用，然后点击“恢复”以继续编辑。',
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
    templateBtnLabel: '新建模板',
    templateBtnTitle: '打开工作簿模板库',
    startRecentHeading: '最近使用',
    startRecentEmptyTitle: '暂无最近打开的工作簿',
    startRecentEmptyHint: '打开或保存的 .xlsx、.xls、.csv 文件将显示在此处。',
    startOpenOtherLabel: '打开其他工作簿...',
    startHeading: '新建工作簿',
    startSubtitle: '选择空白网格或内置实时 Excel 公式的业务模板。',
    startBackLabel: '返回工作簿 (Esc)',
    startDonateLabel: '支持作者',
    startDonateTitle: '关于与支持作者',
    aboutDonateMenu: '关于与支持作者…',
    donateDialogTitle: '关于与支持作者',
    aboutDesc:
      '基于 Rust 与 WebAssembly 引擎的开源独立电子表格软件，兼容 Excel 公式并支持局域网实时协作。',
    donateSectionHeading: '通过银行转账 / Wise / Remitly 支持作者',
    donateLblCurrency: '收款币种：',
    donateCurrencyNote: '（越南盾）',
    donateLblHolder: '收款人姓名：',
    donateLblBank: '收款银行：',
    donateBankNote: '（越南工商股份商业银行）',
    donateLblAccount: '收款账号：',
    donateLblRef: '转账附言：',
    donateValRef: '您的姓名或留言',
    vietQrCaption: '扫描 VietQR · NAPAS 247',
    copiedAccountHolder: '已复制收款人姓名。',
    copiedAccountNumber: '已复制收款账号。',
    recentRemoveAria: (title) => `从最近使用列表中移除“${title}”`,
    errRecentFileMissing: (filePath) =>
      filePath
        ? `磁盘上未找到文件“${filePath}”，已从最近使用列表中移除。`
        : '磁盘上未找到该文件，已从最近使用列表中移除。',
  },
};

function tryDesktopProbe(probe, fallback = null) {
  try {
    return probe();
  } catch {
    return fallback;
  }
}

function detectInitialDesktopLocaleInfo(hostEl) {
  const param = tryDesktopProbe(() => {
    if (typeof URLSearchParams === 'function' && typeof window.location?.search === 'string') {
      return new URLSearchParams(window.location.search).get('locale');
    }
    return null;
  });
  if (param && param.trim().length > 0) {
    return { locale: normalizeDesktopLocale(param), explicit: true };
  }
  const saved = tryDesktopProbe(() => window.localStorage?.getItem(DESKTOP_LOCALE_STORAGE_KEY));
  if (saved && saved.trim().length > 0) {
    return { locale: normalizeDesktopLocale(saved), explicit: true };
  }
  const hostAttr = hostEl?.getAttribute?.('locale');
  if (hostAttr && hostAttr.trim().length > 0) {
    return { locale: normalizeDesktopLocale(hostAttr), explicit: true };
  }
  return { locale: detectDesktopBrowserLocale(), explicit: false };
}

function detectInitialDesktopLocale(hostEl) {
  return detectInitialDesktopLocaleInfo(hostEl).locale;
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

let cachedDesktopWasmBinding = null;
let desktopWasmBindingPromise = null;
let desktopPerTabWasmReady = false;

function createDesktopXlsLazyLoader() {
  // Legacy `.xls` BIFF8/BIFF5 conversion runs in native Rust (`rspreadsheet-io-xls`) on Desktop
  // and falls back to the lazy `@rspreadsheet/wasm-xls` WASM chunk for browser LAN colleagues.
  return async (ole2Bytes) => {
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
}

let cachedDesktopWasmPkg = null;

async function ensureDesktopWasmPkg() {
  if (!cachedDesktopWasmPkg) {
    cachedDesktopWasmPkg = await import('@rspreadsheet/wasm');
  }
  return cachedDesktopWasmPkg;
}

async function ensureDesktopWasmBinding() {
  if (cachedDesktopWasmBinding && !cachedDesktopWasmBinding.isStale?.()) {
    return cachedDesktopWasmBinding;
  }
  if (!desktopWasmBindingPromise) {
    desktopWasmBindingPromise = (async () => {
      const wasmMod = await ensureDesktopWasmPkg();
      const initOut = typeof wasmMod?.default === 'function' ? await wasmMod.default() : null;
      const memory = wasmMod?.memory ?? initOut?.memory ?? null;
      if (!wasmMod?.WorkbookEngine || !memory) {
        return null;
      }
      cachedDesktopWasmBinding = {
        WorkbookEngine: wasmMod.WorkbookEngine,
        WorkbookLoadSession: wasmMod.WorkbookLoadSession,
        memory,
        ...(typeof wasmMod.isStale === 'function' ? { isStale: wasmMod.isStale } : {}),
      };
      return cachedDesktopWasmBinding;
    })()
      .catch(() => null)
      .finally(() => {
        desktopWasmBindingPromise = null;
      });
  }
  return desktopWasmBindingPromise;
}

function createPlaceholderBackend(localeId) {
  return typeof EmptyPlaceholderBackend === 'function'
    ? new EmptyPlaceholderBackend({ localeId, mode: 'sheet' })
    : null;
}

function listWorkbookTemplates() {
  return typeof WORKBOOK_TEMPLATES !== 'undefined' && Array.isArray(WORKBOOK_TEMPLATES)
    ? WORKBOOK_TEMPLATES
    : [];
}

function resolveLocalizedTemplateCopy(copy, localeId) {
  if (typeof pickLocalizedTemplateText === 'function') {
    return pickLocalizedTemplateText(copy, localeId);
  }
  if (typeof copy === 'string') return copy;
  if (!copy || typeof copy !== 'object') return '';
  if (localeId === 'zh-CN') return copy.zh || copy.en || copy.vi || '';
  if (localeId === 'en-US') return copy.en || copy.vi || '';
  return copy.vi || copy.en || '';
}

async function createDesktopWasmBackend(localeId) {
  try {
    const wasmMod = await ensureDesktopWasmPkg();
    const binding =
      typeof wasmMod?.createIsolatedWasmModule === 'function'
        ? await wasmMod.createIsolatedWasmModule()
        : await ensureDesktopWasmBinding();
    if (!binding) {
      return null;
    }
    desktopPerTabWasmReady = true;
    const adapter = new WasmBackendAdapter({
      localeId,
      wasmModule: binding,
      xlsLazyLoader: createDesktopXlsLazyLoader(),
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
  const confirmDialog = document.getElementById('rs-confirm-dialog');
  const localeSelectEl = document.getElementById('rs-locale-select');
  const startScreenEl = document.getElementById('rs-start-screen');
  const recentListEl = document.getElementById('rs-recent-list');
  const recentEmptyEl = document.getElementById('rs-recent-empty');
  const templateGridEl = document.getElementById('rs-template-grid');
  const templateTriggerBtn = document.getElementById('btn-template-gallery');
  const startBackBtn = document.getElementById('btn-start-back');
  const startDonateBtn = document.getElementById('btn-start-donate');
  const donateDialog = document.getElementById('rs-donate-dialog');
  const donateQrBox = document.getElementById('donate-vietqr-box');

  const initialLocaleInfo = detectInitialDesktopLocaleInfo(el);
  let currentLocale = initialLocaleInfo.locale;
  const hasExplicitInitialLocale = initialLocaleInfo.explicit;
  const l10n = () => DESKTOP_MESSAGES[currentLocale] || DESKTOP_MESSAGES['en-US'];

  const supportedLocaleList =
    typeof SUPPORTED_LOCALES !== 'undefined' && Array.isArray(SUPPORTED_LOCALES)
      ? SUPPORTED_LOCALES
      : null;
  if (localeSelectEl && typeof document.createElement === 'function' && supportedLocaleList) {
    const existingValues = new Set(
      Array.from(localeSelectEl.options ?? []).map((opt) => opt.value),
    );
    if (existingValues.size < supportedLocaleList.length) {
      localeSelectEl.innerHTML = '';
      for (const entry of supportedLocaleList) {
        const opt = document.createElement('option');
        opt.value = entry.code;
        opt.textContent = entry.nativeName;
        localeSelectEl.appendChild(opt);
      }
    }
  }

  let currentTheme = 'light';
  let activeCustomPaperMm = null;
  let lastLanStatus = null;
  let tabs = [];
  /** Tab currently selected in the top tab bar (`DocumentManager.active_tab`). */
  let selectedTabId = null;
  /** Tab whose backend is ACTUALLY attached and fully hydrated on `<r-spreadsheet>`. */
  let mountedTabId = null;
  /** Latest tab targeted by an explicit user/host focus transition after initial boot. */
  let desiredSelectedTabId = null;
  let pendingSwitchTargetTabId = null;
  let pendingSwitchGen = 0;
  let hasExplicitSelectionAfterBoot = false;
  const closingTabsInFlight = new Set();
  /** Tab currently running async `loadBytes` / `loadSharedBufferChunks` hydration, if any. */
  let hydratingTabId = null;
  const activeHydrationByTab = new Map();
  let hydrationLockedReadOnly = false;
  let externalReadOnlyPreserved = Boolean(el?.hasAttribute?.('readonly'));
  let suppressDirtyDepth = 0;
  let tabTransitionChain = Promise.resolve();
  let tabLoadGeneration = 0;
  const TAB_ANNOUNCEMENT_TIMEOUT_MS = 10_000;
  const tabAnnouncementChecks = new Set();
  let consecutiveAutosaveFailures = 0;
  let autosaveTimer = null;
  let autosaveIdleId = null;
  let toastTimer = null;
  let lastPersistentErrorPayload = null;
  let hostLoadingDepth = 0;
  let lanPollTimer = null;
  let lanPollInFlight = false;
  let dialogInFlight = false;
  const savingTabsInFlight = new Set();
  let hostWindowFocused = true;
  let inPrintMode = false;
  let activeCollabClient = null;
  let detachCollabFn = null;
  let lanSharedSession = null;
  let closeInFlight = false;
  let recoverableSessions = [];
  let recoverableLanSessions = [];
  let recentFiles = [];
  let startScreenOverlayOpen = false;
  let templateCreationBusy = false;
  let ipcToken = null;
  let lastExportMs = 0;
  const tabSavedContentVersion = new Map();
  const tabEditSeq = new Map();
  const tabSavedEditSeq = new Map();
  const tabFlushedRecoveryEditSeq = new Map();
  const tabNeedsFullRecoverySnapshot = new Set();
  // Positions in the undo history (`undoDepth`) that replaying the journal over its base can reach:
  // `low` where the base was taken, `high` after the last edit; `at` is the current one.
  const tabJournalHistory = new Map();
  const tabPendingJournaledUndoRedo = new Set();
  const tabSnapshotSeq = new Map();
  const tabUnsupportedReports = new Map();
  const tabViewFlagsSnapshot = new Map();
  const tabStagedJournalOps = new Map();
  /** Live per-tab `{ tabId, backend: WasmBackendAdapter, viewState, unsubEdits, hasDirectEditSub }` registry. */
  const tabSessions = new Map();
  let disposedTabEngineCount = 0;
  let activeSaveWarningReport = null;
  let activeSaveWarningCancel = null;
  let settleCloseConfirm = null;
  let inFlightRecoveryUpload = null; // { tabId, seq, versionAtExport, editSeqAtExport, controller, promise }

  /**
   * `PostSharedBufferToScript` and `PostWebMessageAsJson` have no order between them: the bytes of a
   * newly opened tab can arrive before the message that lists it. Resolves once the tab is listed, or
   * after `TAB_ANNOUNCEMENT_TIMEOUT_MS` for a tab that no longer exists.
   */
  function waitForTabAnnouncement(tabId) {
    if (tabs.some((t) => t?.tabId === tabId)) return Promise.resolve();
    return new Promise((resolve) => {
      const done = () => {
        clearTimeout(timer);
        tabAnnouncementChecks.delete(check);
        resolve();
      };
      const check = () => {
        if (tabs.some((t) => t?.tabId === tabId)) done();
      };
      const timer = setTimeout(done, TAB_ANNOUNCEMENT_TIMEOUT_MS);
      tabAnnouncementChecks.add(check);
    });
  }

  function isStaleHostTabDelivery(incomingTabId) {
    if (typeof incomingTabId !== 'number') return true;
    if (closingTabsInFlight.has(incomingTabId)) return true;
    if (!tabs.some((t) => t?.tabId === incomingTabId)) return true;
    if (pendingSwitchTargetTabId !== null && incomingTabId !== pendingSwitchTargetTabId) {
      return true;
    }
    if (
      hasExplicitSelectionAfterBoot &&
      desiredSelectedTabId !== null &&
      incomingTabId !== desiredSelectedTabId
    ) {
      return true;
    }
    return false;
  }

  function isTabHydrating() {
    return Boolean(
      hydratingTabId !== null ||
        activeHydrationByTab.size > 0 ||
        (selectedTabId !== null && mountedTabId !== selectedTabId),
    );
  }

  function syncGridHydrationLock() {
    if (!el) return;
    const shouldLock = Boolean(
      selectedTabId !== null &&
        (mountedTabId !== selectedTabId ||
          hydratingTabId !== null ||
          activeHydrationByTab.has(selectedTabId)),
    );
    if (shouldLock) {
      if (!hydrationLockedReadOnly) {
        externalReadOnlyPreserved = Boolean(el.hasAttribute?.('readonly'));
        hydrationLockedReadOnly = true;
      }
      if (!el.hasAttribute?.('readonly')) {
        el.setAttribute?.('readonly', '');
      }
    } else if (hydrationLockedReadOnly) {
      hydrationLockedReadOnly = false;
      if (!externalReadOnlyPreserved) {
        el.removeAttribute?.('readonly');
      }
    }
  }

  function trackTabHydration(tabId, promise) {
    if (typeof tabId !== 'number') return promise;
    hydratingTabId = tabId;
    activeHydrationByTab.set(tabId, promise);
    syncGridHydrationLock();
    const cleanup = () => {
      if (activeHydrationByTab.get(tabId) === promise) {
        activeHydrationByTab.delete(tabId);
      }
      if (hydratingTabId === tabId) {
        hydratingTabId = null;
      }
      syncGridHydrationLock();
    };
    promise.then(cleanup, cleanup);
    return promise;
  }

  function isAnyModalDialogOpen() {
    if (dialogInFlight) return true;
    if (
      lanDialog?.open ||
      printDialog?.open ||
      saveWarningDialog?.open ||
      confirmDialog?.open ||
      donateDialog?.open ||
      document.getElementById('rs-join-lan-dialog')?.open
    ) {
      return true;
    }
    return Boolean(document.querySelector?.('dialog[open]'));
  }

  function focusMountedSpreadsheetGrid() {
    if (
      !el ||
      startScreenOverlayOpen ||
      inPrintMode ||
      isAnyModalDialogOpen() ||
      selectedTabId === null ||
      mountedTabId !== selectedTabId ||
      isTabHydrating()
    ) {
      return;
    }
    tryDesktopProbe(() => el.focus?.({ preventScroll: true }));
    tryDesktopProbe(() => el.cellMirrorElement?.focus?.({ preventScroll: true }));
  }

  function tryCommitMountedGridEdit() {
    if (mountedTabId === null || mountedTabId !== selectedTabId || isTabHydrating()) {
      return true;
    }
    if (typeof el?.commitActiveEdit === 'function') {
      return el.commitActiveEdit() !== false;
    }
    const ic = el?.inputController;
    if (ic?.isEditing) {
      ic.commitEdit?.();
      return !ic.isEditing;
    }
    return true;
  }

  function findOwnerTabIdForBackend(backendInstance) {
    if (!backendInstance) return null;
    for (const [tid, session] of tabSessions.entries()) {
      if (session?.backend === backendInstance) {
        return tid;
      }
    }
    return null;
  }

  function registerTabSession(tabId, backendInstance, viewState = null) {
    const prev = tabSessions.get(tabId);
    if (prev?.unsubEdits) {
      tryDesktopProbe(() => prev.unsubEdits());
    }
    let unsubEdits = null;
    let hasDirectEditSub = false;
    if (backendInstance && typeof backendInstance.subscribeEdits === 'function') {
      hasDirectEditSub = true;
      unsubEdits = backendInstance.subscribeEdits((edit) => {
        handleTabBackendEdit(tabId, backendInstance, edit);
      });
    }
    tabSessions.set(tabId, {
      tabId,
      backend: backendInstance,
      viewState,
      unsubEdits,
      hasDirectEditSub,
    });
    return prev;
  }

  function unmountGridTabImmediate(closingTabId) {
    if (mountedTabId !== closingTabId) return;
    tryDesktopProbe(() => el?.inputController?.cancelEdit?.());
    mountedTabId = null;
    const placeholder = createPlaceholderBackend(currentLocale);
    if (placeholder) {
      attachElementToBackend(placeholder, null);
    } else if (el) {
      el.backend = null;
    }
    syncGridHydrationLock();
  }

  function canManagePerTabWasmSessions() {
    return (
      desktopPerTabWasmReady ||
      Boolean(cachedDesktopWasmBinding && !cachedDesktopWasmBinding.isStale?.())
    );
  }

  async function ensurePerTabWasmSupport() {
    if (canManagePerTabWasmSessions()) return true;
    const binding = await ensureDesktopWasmBinding();
    if (binding) {
      desktopPerTabWasmReady = true;
      return true;
    }
    return false;
  }

  function getBackendForTab(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      return null;
    }
    const session = tabSessions.get(tabId);
    if (session?.backend && !session.backend.isDisposed) {
      return session.backend;
    }
    if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend &&
      el.backend.kind !== 'standalone-light'
    ) {
      return el.backend;
    }
    return null;
  }

  function getTabStagedOps(tabId) {
    if (typeof tabId !== 'number') return [];
    let list = tabStagedJournalOps.get(tabId);
    if (!list) {
      list = [];
      tabStagedJournalOps.set(tabId, list);
    }
    return list;
  }

  function clearTabStagedOps(tabId) {
    if (typeof tabId === 'number') {
      tabStagedJournalOps.delete(tabId);
    }
  }

  function saveActiveTabViewState(targetTabId = mountedTabId) {
    if (typeof targetTabId !== 'number') return;
    const session = tabSessions.get(targetTabId);
    if (!session || el?.backend !== session.backend) return;
    if (typeof el?.captureViewState === 'function') {
      session.viewState = el.captureViewState();
    }
  }

  function isBackendTrackedByLiveTabSession(backendInstance) {
    if (!backendInstance) return false;
    for (const session of tabSessions.values()) {
      if (session?.backend === backendInstance) {
        return true;
      }
    }
    return false;
  }

  function attachElementToBackend(nextBackend, viewState = null) {
    if (!el || !nextBackend) return;
    const prevMounted = el.backend ?? null;
    if (typeof el.attachBackend === 'function') {
      el.attachBackend(nextBackend, viewState);
    } else {
      el.backend = nextBackend;
    }
    if (
      prevMounted &&
      prevMounted !== nextBackend &&
      !isBackendTrackedByLiveTabSession(prevMounted)
    ) {
      disposeBackendInstanceSafely(prevMounted);
    }
  }

  let reclaimMemoryTimer = null;
  function scheduleHostMemoryReclaim() {
    if (reclaimMemoryTimer !== null) return;
    reclaimMemoryTimer = setTimeout(() => {
      reclaimMemoryTimer = null;
      if (typeof window.gc === 'function') {
        tryDesktopProbe(() => window.gc());
      }
      if (isNativeDesktopHost) {
        void callHostRpc('app.reclaimMemory', {}, 0).catch(() => {});
      }
    }, 60);
  }

  function disposeBackendInstanceSafely(backendInstance) {
    if (!backendInstance || backendInstance.isDisposed) return;
    if (el?.backend === backendInstance) return;
    if (typeof backendInstance.dispose === 'function') {
      backendInstance.dispose();
      disposedTabEngineCount += 1;
    }
  }

  function disposeTabSession(targetTabId) {
    if (typeof targetTabId !== 'number') return;
    const session = tabSessions.get(targetTabId);
    if (session?.unsubEdits) {
      tryDesktopProbe(() => session.unsubEdits());
    }
    tabSessions.delete(targetTabId);
    clearTabStagedOps(targetTabId);
    tabSavedContentVersion.delete(targetTabId);
    tabEditSeq.delete(targetTabId);
    tabSavedEditSeq.delete(targetTabId);
    tabFlushedRecoveryEditSeq.delete(targetTabId);
    tabNeedsFullRecoverySnapshot.delete(targetTabId);
    tabJournalHistory.delete(targetTabId);
    tabPendingJournaledUndoRedo.delete(targetTabId);
    tabSnapshotSeq.delete(targetTabId);
    tabUnsupportedReports.delete(targetTabId);
    tabViewFlagsSnapshot.delete(targetTabId);
    savingTabsInFlight.delete(targetTabId);
    if (session?.backend) {
      disposeBackendInstanceSafely(session.backend);
      scheduleHostMemoryReclaim();
    }
  }

  function pruneOrphanedTabSessions() {
    if (!Array.isArray(tabs) || tabSessions.size === 0) return;
    const liveIds = new Set(
      tabs.map((t) => t?.tabId).filter((id) => typeof id === 'number'),
    );
    for (const [tid, session] of [...tabSessions.entries()]) {
      if (!liveIds.has(tid) && el?.backend !== session?.backend) {
        disposeTabSession(tid);
      }
    }
  }

  window.__rsGetMultiTabDiagnostics = () => ({
    activeTabId: selectedTabId,
    loadedTabId: mountedTabId,
    selectedTabId,
    mountedTabId,
    hydratingTabId,
    isHydrating: isTabHydrating(),
    liveSessionTabIds: [...tabSessions.keys()],
    liveSessionCount: tabSessions.size,
    disposedTabEngineCount,
    wasmLoaded: Boolean(desktopPerTabWasmReady || cachedDesktopWasmPkg || cachedDesktopWasmBinding),
    startScreenVisible: Boolean(startScreenEl && !startScreenEl.hidden),
    recentCount: recentFiles.length,
  });

  function syncWorkspaceChromeState() {
    const hasOpenTabs = tabs.length > 0 && selectedTabId !== null;
    if (!hasOpenTabs) {
      startScreenOverlayOpen = false;
    }
    const showStart = !hasOpenTabs || startScreenOverlayOpen;
    const topbarEl = document.getElementById('rs-desktop-topbar');
    if (topbarEl) {
      topbarEl.setAttribute?.('data-has-tabs', hasOpenTabs ? 'true' : 'false');
    }
    for (const id of ['btn-save-file', 'btn-save-as', 'btn-print-pdf', 'btn-share-lan']) {
      const btn = document.getElementById(id);
      if (btn) btn.disabled = showStart;
    }
    if (startScreenEl) {
      startScreenEl.hidden = !showStart;
    }
    if (startBackBtn) {
      startBackBtn.hidden = !hasOpenTabs;
    }
    if (templateTriggerBtn) {
      templateTriggerBtn.dataset.active = showStart ? 'true' : 'false';
      templateTriggerBtn.setAttribute?.('aria-expanded', showStart ? 'true' : 'false');
    }
    if (el) {
      if (showStart) {
        el.setAttribute?.('aria-hidden', 'true');
      } else {
        el.removeAttribute?.('aria-hidden');
      }
    }
  }

  function buildRecentFileIconSvg() {
    return '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4M8 13h2M14 13h2M8 17h2M14 17h2"/></svg>';
  }

  function renderRecentFilesList() {
    if (!recentListEl || !recentEmptyEl) return;
    recentListEl.innerHTML = '';
    if (!Array.isArray(recentFiles) || recentFiles.length === 0) {
      recentListEl.hidden = true;
      recentEmptyEl.hidden = false;
      return;
    }
    recentListEl.hidden = false;
    recentEmptyEl.hidden = true;
    const m = l10n();

    for (const entry of recentFiles) {
      const cleanPath = normalizeDesktopDisplayPath(entry.path);
      const row = document.createElement('div');
      row.className = 'rs-recent-item';
      row.setAttribute?.('role', 'listitem');

      const openBtn = document.createElement('button');
      openBtn.type = 'button';
      openBtn.className = 'rs-recent-open-btn';
      openBtn.dataset.recentPath = cleanPath;
      openBtn.title = cleanPath;

      const iconWrap = document.createElement('span');
      iconWrap.className = 'rs-recent-file-icon';
      iconWrap.dataset.format = entry.formatBadge || 'XLSX';
      iconWrap.innerHTML = buildRecentFileIconSvg();

      const meta = document.createElement('span');
      meta.className = 'rs-recent-meta';

      const nameRow = document.createElement('span');
      nameRow.className = 'rs-recent-name-row';
      const nameSpan = document.createElement('span');
      nameSpan.className = 'rs-recent-name';
      nameSpan.textContent = entry.title || entry.path;
      const badgeSpan = document.createElement('span');
      badgeSpan.className = 'rs-recent-badge';
      badgeSpan.textContent = entry.formatBadge || 'XLSX';
      nameRow.append(nameSpan, badgeSpan);

      const folderSpan = document.createElement('span');
      folderSpan.className = 'rs-recent-folder';
      folderSpan.textContent = entry.folderDisplay || cleanPath;
      meta.append(nameRow, folderSpan);
      openBtn.append(iconWrap, meta);
      openBtn.addEventListener('click', () => {
        if (!dialogInFlight) void handleOpenRecentFile(cleanPath);
      });

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'rs-recent-remove-btn';
      const rmLabel = m.recentRemoveAria(entry.title || cleanPath);
      removeBtn.title = rmLabel;
      removeBtn.setAttribute?.('aria-label', rmLabel);
      removeBtn.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
      removeBtn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        if (!dialogInFlight) void handleRemoveRecentFile(cleanPath);
      });

      row.append(openBtn, removeBtn);
      recentListEl.appendChild(row);
    }
  }

  function buildMiniGridTableElement(preview) {
    const cols = preview.columns || ['A', 'B', 'C'];
    const table = document.createElement('table');
    table.className = 'rs-mini-table';
    table.dataset.cols = String(cols.length);
    table.setAttribute?.('aria-hidden', 'true');
    if (preview.headerBg && table.style?.setProperty) {
      table.style.setProperty('--rs-tpl-header-bg', preview.headerBg);
    }

    const thead = document.createElement('thead');
    const htr = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'rs-mini-corner';
    htr.appendChild(corner);
    for (const colLetter of cols) {
      const th = document.createElement('th');
      th.className = 'rs-mini-col-hdr';
      th.textContent = colLetter;
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    const activeCell = preview.activeCell || null;
    (preview.rows || []).forEach((rowCellsSpec, rIdx) => {
      const tr = document.createElement('tr');
      const rth = document.createElement('th');
      rth.className = 'rs-mini-row-hdr';
      rth.textContent = String(rIdx + 1);
      tr.appendChild(rth);

      let logicalCol = 0;
      for (const cellSpec of rowCellsSpec) {
        const td = document.createElement('td');
        td.className = 'rs-mini-cell';
        if (cellSpec.span && cellSpec.span > 1) {
          td.colSpan = cellSpec.span;
          td.setAttribute?.('colspan', String(cellSpec.span));
        }
        if (cellSpec.align) td.dataset.align = cellSpec.align;
        if (cellSpec.tone) td.dataset.tone = cellSpec.tone;
        td.textContent = resolveLocalizedTemplateCopy(cellSpec.text, currentLocale);
        if (activeCell && activeCell[0] === rIdx && activeCell[1] === logicalCol) {
          td.dataset.activeCell = 'true';
          const handle = document.createElement('span');
          handle.className = 'rs-mini-fill-handle';
          td.appendChild(handle);
        }
        tr.appendChild(td);
        logicalCol += cellSpec.span || 1;
      }
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    return table;
  }

  function renderTemplateGallery() {
    if (!templateGridEl) return;
    templateGridEl.innerHTML = '';
    const catalog = listWorkbookTemplates();
    for (const spec of catalog) {
      const card = document.createElement('button');
      card.type = 'button';
      card.id = `rs-template-card-${spec.id}`;
      card.className = 'rs-template-card';
      card.dataset.templateId = spec.id;
      card.setAttribute?.('role', 'listitem');

      const frame = document.createElement('div');
      frame.className = 'rs-template-preview-frame';
      if (spec.preview?.featuredBlankFrame) {
        frame.dataset.featured = 'true';
      }
      const sheetBox = document.createElement('div');
      sheetBox.className = 'rs-mini-sheet';
      sheetBox.appendChild(buildMiniGridTableElement(spec.preview || { columns: ['A', 'B', 'C'], rows: [] }));
      frame.appendChild(sheetBox);

      const caption = document.createElement('div');
      caption.className = 'rs-template-caption';
      const nameEl = document.createElement('span');
      nameEl.className = 'rs-template-name';
      const localizedName = resolveLocalizedTemplateCopy(spec.name, currentLocale);
      nameEl.textContent = localizedName;
      const subEl = document.createElement('span');
      subEl.className = 'rs-template-sub';
      subEl.textContent = resolveLocalizedTemplateCopy(spec.subtitle, currentLocale);
      caption.append(nameEl, subEl);

      card.setAttribute?.('aria-label', localizedName);
      card.append(frame, caption);
      card.addEventListener('click', () => {
        if (!dialogInFlight) void handleCreateFromTemplate(spec.id);
      });
      templateGridEl.appendChild(card);
    }
  }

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
    const targetBackend = getBackendForTab(tabId);
    const live =
      targetBackend && typeof targetBackend.getUnsupportedContent === 'function'
        ? targetBackend.getUnsupportedContent()
        : tabId === mountedTabId
          ? el.getUnsupportedContent?.()
          : null;
    if (live?.hasUnsupported) {
      const merged = mergeUnsupportedReports(tabUnsupportedReports.get(tabId) || null, live);
      if (merged?.hasUnsupported) {
        tabUnsupportedReports.set(tabId, merged);
      }
    }
  }

  function snapshotActiveViewFlags(tabId = mountedTabId) {
    try {
      const targetBackend = getBackendForTab(tabId);
      const sheets = targetBackend?.listSheets?.();
      if (!Array.isArray(sheets)) return '';
      return sheets
        .map((s) => {
          const flags = targetBackend?.getSheetViewFlags?.(s.index) || {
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
    if (!hostWindowFocused) {
      tryDesktopProbe(() => el?.cancelActivePointerInteraction?.());
      tryDesktopProbe(() => el?.inputController?.cancelActivePointerInteraction?.());
    }
    syncAnimationsPaused();
  };

  function currentContentVersion(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    const v = targetBackend?.getContentVersion?.();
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

  function advanceTabFlushedRecoverySeq(tabId, editSeq) {
    if (typeof tabId !== 'number' || typeof editSeq !== 'number' || !Number.isFinite(editSeq)) {
      return;
    }
    const prev = tabFlushedRecoveryEditSeq.get(tabId) || 0;
    if (editSeq > prev) {
      tabFlushedRecoveryEditSeq.set(tabId, editSeq);
    }
  }

  function isTabDirtyByEditSeq(tabId) {
    if (typeof tabId !== 'number') return false;
    return (tabEditSeq.get(tabId) || 0) !== (tabSavedEditSeq.get(tabId) || 0);
  }

  function hasUnflushedRecoveryEditSeq(tabId) {
    if (typeof tabId !== 'number') return false;
    if (tabNeedsFullRecoverySnapshot.has(tabId)) return true;
    return (tabFlushedRecoveryEditSeq.get(tabId) || 0) < (tabEditSeq.get(tabId) || 0);
  }

  function nextTabSnapshotSeq(tabId) {
    const next = (tabSnapshotSeq.get(tabId) || 0) + 1;
    tabSnapshotSeq.set(tabId, next);
    return next;
  }

  async function tryAsyncBestEffort(task) {
    try {
      await task();
      return true;
    } catch {
      return false;
    }
  }

  async function settleInFlightRecoveryUpload({ tabId = null, abort = false } = {}) {
    const active = inFlightRecoveryUpload;
    if (!active) return;
    if (tabId !== null && active.tabId !== tabId) return;
    if (abort) {
      tryDesktopProbe(() => active.controller?.abort());
    }
    await tryAsyncBestEffort(() => active.promise);
  }

  function hasUnsavedVersionChange(tabId) {
    if (hasUnflushedRecoveryEditSeq(tabId)) return true;
    const ver = currentContentVersion(tabId);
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
    if (!BUILTIN_DESKTOP_LOCALES.has(currentLocale) && !DESKTOP_MESSAGES[currentLocale]) {
      const targetLocale = currentLocale;
      void loadDesktopLocalePack(targetLocale).then(() => {
        if (currentLocale === targetLocale && DESKTOP_MESSAGES[targetLocale]) {
          applyLocale(targetLocale, false, false);
        }
      });
    }
    const m = l10n();
    if (el && el.getAttribute?.('locale') !== currentLocale) {
      el.setAttribute('locale', currentLocale);
    }
    for (const session of tabSessions.values()) {
      if (session?.backend && session.backend !== el?.backend) {
        session.backend.setLocale?.(currentLocale);
      }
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
      tryDesktopProbe(() => window.localStorage?.setItem(DESKTOP_LOCALE_STORAGE_KEY, currentLocale));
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
    if (templateTriggerBtn) {
      templateTriggerBtn.title = m.templateBtnTitle;
      templateTriggerBtn.setAttribute?.('aria-label', m.templateBtnLabel);
    }
    setElementText('rs-template-trigger-label', m.templateBtnLabel);
    setElementText('rs-recent-heading', m.startRecentHeading);
    setElementText('rs-recent-empty-title', m.startRecentEmptyTitle);
    setElementText('rs-recent-empty-hint', m.startRecentEmptyHint);
    setElementText('rs-open-other-label', m.startOpenOtherLabel);
    const openOtherBtn = document.getElementById('btn-start-open-other');
    if (openOtherBtn) openOtherBtn.title = m.openTitle;
    setElementText('rs-start-donate-label', m.startDonateLabel);
    if (startDonateBtn) startDonateBtn.title = m.startDonateTitle;
    setElementText('donate-dialog-title', m.donateDialogTitle);
    setElementText('rs-about-desc', m.aboutDesc);
    setElementText('donate-section-heading', m.donateSectionHeading);
    setElementText('donate-lbl-currency', m.donateLblCurrency);
    setElementText('donate-currency-note', m.donateCurrencyNote);
    setElementText('donate-lbl-holder', m.donateLblHolder);
    setElementText('donate-lbl-bank', m.donateLblBank);
    setElementText('donate-bank-note', m.donateBankNote);
    setElementText('donate-lbl-account', m.donateLblAccount);
    setElementText('donate-lbl-ref', m.donateLblRef);
    setElementText('donate-val-ref', m.donateValRef);
    setElementText('btn-copy-donate-holder', m.copy);
    setElementText('btn-copy-donate-account', m.copy);
    setElementText('donate-vietqr-caption', m.vietQrCaption);
    setElementText('btn-donate-close', m.close);
    if (el && !window.location?.pathname?.startsWith?.('/s/')) {
      el.hostFileMenuItems = [
        { action: 'about-donate', label: m.aboutDonateMenu, icon: 'heart' },
      ];
    }
    setElementText('rs-start-heading', m.startHeading);
    setElementText('rs-start-subtitle', m.startSubtitle);
    setElementText('rs-start-back-label', m.startBackLabel);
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
    const setCbText = (id, text) => {
      const sp = document.getElementById(id)?.parentElement?.querySelector?.('span');
      if (sp) sp.textContent = text;
    };
    setForLabel('print-scope', m.printScope);
    setSelectOptionText('print-scope', 'active-sheet', m.scopeActiveSheet);
    setSelectOptionText('print-scope', 'selection', m.scopeSelection(''));
    setSelectOptionText('print-scope', 'workbook', m.scopeWorkbook);
    setCbText('print-ignore-area', m.ignorePrintArea);
    setForLabel('print-pages-mode', m.printPagesMode);
    setSelectOptionText('print-pages-mode', 'all', m.printPagesAll(1));
    setSelectOptionText('print-pages-mode', 'range', m.printPagesRange);
    setForLabel('print-page-from', m.printPageFrom);
    setForLabel('print-page-to', m.printPageTo);
    setForLabel('print-paper-size', m.paperSize);
    setSelectOptionText('print-paper-size', 'A4', m.paperA4);
    setSelectOptionText('print-paper-size', 'Letter', m.paperLetter);
    setSelectOptionText('print-paper-size', 'A3', m.paperA3);
    setSelectOptionText('print-paper-size', 'Legal', m.paperLegal);
    if (Array.isArray(activeCustomPaperMm)) {
      setSelectOptionText(
        'print-paper-size',
        'Custom',
        m.paperCustom(activeCustomPaperMm[0], activeCustomPaperMm[1]),
      );
    }
    setForLabel('print-orientation', m.orientation);
    setSelectOptionText('print-orientation', 'portrait', m.portrait);
    setSelectOptionText('print-orientation', 'landscape', m.landscape);
    setForLabel('print-fit-mode', m.fitMode);
    setSelectOptionText('print-fit-mode', 'fit-columns', m.fitColumns);
    setSelectOptionText('print-fit-mode', 'fit-rows', m.fitRows);
    setSelectOptionText('print-fit-mode', 'fit-sheet', m.fitSheet);
    setSelectOptionText('print-fit-mode', 'actual', m.fitActual);
    setSelectOptionText('print-fit-mode', 'fit-custom', m.fitCustom);
    setForLabel('print-scale-percent', m.scalePercent);
    setForLabel('print-fit-wide', m.fitWide);
    setForLabel('print-fit-tall', m.fitTall);
    setForLabel('print-margins-preset', m.marginsPreset);
    setSelectOptionText('print-margins-preset', 'normal', m.marginNormal);
    setSelectOptionText('print-margins-preset', 'narrow', m.marginNarrow);
    setSelectOptionText('print-margins-preset', 'wide', m.marginWide);
    setSelectOptionText('print-margins-preset', 'custom', m.marginCustom);
    setForLabel('print-margin-top', m.marginTop);
    setForLabel('print-margin-right', m.marginRight);
    setForLabel('print-margin-bottom', m.marginBottom);
    setForLabel('print-margin-left', m.marginLeft);
    setCbText('print-center-horiz', m.centerHoriz);
    setCbText('print-center-vert', m.centerVert);
    setForLabel('print-repeat-rows', m.repeatRows);
    setForLabel('print-repeat-cols', m.repeatCols);
    setForLabel('print-page-order', m.pageOrder);
    setSelectOptionText('print-page-order', 'down-then-over', m.orderDownOver);
    setSelectOptionText('print-page-order', 'over-then-down', m.orderOverDown);
    setCbText('print-gridlines', m.printGridlines);
    setCbText('print-headings', m.printHeadings);
    setCbText('print-black-white', m.printBlackWhite);
    for (const prefix of ['print-header-preset', 'print-footer-preset']) {
      setSelectOptionText(prefix, 'none', m.hfNone);
      setSelectOptionText(prefix, 'file-sheet', m.hfFileSheet);
      setSelectOptionText(prefix, 'sheet-date', m.hfSheetDate);
      setSelectOptionText(prefix, 'page-total', m.hfPageTotal);
      setSelectOptionText(prefix, 'custom', m.hfCustom);
    }
    setForLabel('print-header-preset', m.headerLabel);
    setForLabel('print-footer-preset', m.footerLabel);
    document.getElementById('btn-print-first')?.setAttribute?.('aria-label', m.firstPageAria);
    document.getElementById('btn-print-prev')?.setAttribute?.('aria-label', m.prevPageAria);
    document.getElementById('btn-print-next')?.setAttribute?.('aria-label', m.nextPageAria);
    document.getElementById('btn-print-last')?.setAttribute?.('aria-label', m.lastPageAria);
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
    renderRecentFilesList();
    renderTemplateGallery();
    syncWorkspaceChromeState();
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
  const initialPlaceholder = createPlaceholderBackend(currentLocale);
  if (initialPlaceholder && !el?.backend) {
    el.backend = initialPlaceholder;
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
    if (code === 'RECENT_FILE_MISSING') {
      const missingPath = typeof details?.path === 'string' ? details.path : '';
      return { text: m.errRecentFileMissing(missingPath), persistent: false };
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

  /** Asks before closing unsaved workbooks. Closing the window while a tab is being asked about replaces that question. */
  function confirmCloseUnsaved(unsavedTabs, { title, hint, accept, discards }) {
    settleCloseConfirm?.(false);
    setElementText('confirm-dialog-title', title);
    setElementText('confirm-dialog-lead', l10n().closeUnsavedLead(unsavedTabs.length));
    setElementText('confirm-dialog-hint', hint);
    setElementText('btn-confirm-cancel', l10n().cancel);
    setElementText('btn-confirm-accept', accept);
    document.getElementById('btn-confirm-close').setAttribute('aria-label', l10n().closeDialogAria);
    const list = document.getElementById('confirm-dialog-list');
    list.innerHTML = '';
    for (const { tabId, title: fileName } of unsavedTabs) {
      const badge = document.createElement('span');
      badge.className = 'rs-tab-badge';
      badge.textContent = tabs.find((t) => t.tabId === tabId)?.formatBadge || 'XLSX';
      const name = document.createElement('span');
      name.className = 'rs-confirm-file-name';
      name.textContent = fileName;
      name.title = fileName;
      const item = document.createElement('li');
      item.append(badge, name);
      list.appendChild(item);
    }
    const acceptBtn = document.getElementById('btn-confirm-accept');
    acceptBtn.className = discards ? 'rs-danger-btn' : 'rs-primary-btn';

    return new Promise((resolve) => {
      settleCloseConfirm = (accepted) => {
        settleCloseConfirm = null;
        if (confirmDialog.open) confirmDialog.close();
        resolve(accepted);
      };
      confirmDialog.showModal();
      (discards ? document.getElementById('btn-confirm-cancel') : acceptBtn).focus();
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
      const isSelected = tab.tabId === selectedTabId;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-doc-tab';
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', isSelected ? 'true' : 'false');
      btn.dataset.tabId = String(tab.tabId);
      btn.title = tab.filePath ? normalizeDesktopDisplayPath(tab.filePath) : tab.title;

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
        if (tab.tabId !== selectedTabId) {
          void switchToTab(tab.tabId);
        } else {
          focusMountedSpreadsheetGrid();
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

  function canUseIncrementalJournal(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    return typeof targetBackend?.drainRecoveryJournal === 'function';
  }

  function canUseHydratedRswbExport(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    const hasExporter =
      typeof targetBackend?.exportRswb === 'function' ||
      (tabId === mountedTabId &&
        tabSessions.size === 0 &&
        el?.backend?.kind !== 'standalone-light' &&
        typeof el.exportRswb === 'function');
    return Boolean(
      ipcToken &&
        typeof fetch === 'function' &&
        window.location?.protocol !== 'file:' &&
        hasExporter,
    );
  }

  function createUnmountedTabExportError(tabId) {
    const err = new Error(`Tab #${tabId ?? 'none'} is not hydrated on the grid yet.`);
    err.code = 'TAB_HYDRATING';
    return err;
  }

  async function exportCurrentXlsxBytes(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      throw createUnmountedTabExportError(tabId);
    }
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    const t0 = now();
    const targetBackend = getBackendForTab(tabId);
    let bytes;
    if (targetBackend && typeof targetBackend.saveXlsx === 'function') {
      bytes = await targetBackend.saveXlsx();
    } else if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend?.kind !== 'standalone-light' &&
      typeof el?.saveXlsx === 'function'
    ) {
      bytes = await el.saveXlsx();
    } else {
      throw createUnmountedTabExportError(tabId);
    }
    lastExportMs = Math.max(0, now() - t0);
    return bytes;
  }

  async function exportCurrentRswbOrXlsxBytes(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      throw createUnmountedTabExportError(tabId);
    }
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    const t0 = now();
    const targetBackend = getBackendForTab(tabId);
    let bytes;
    if (targetBackend && (typeof targetBackend.exportRswb === 'function' || typeof targetBackend.saveXlsx === 'function')) {
      bytes =
        typeof targetBackend.exportRswb === 'function'
          ? await targetBackend.exportRswb()
          : await targetBackend.saveXlsx();
    } else if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend?.kind !== 'standalone-light'
    ) {
      bytes =
        typeof el.exportRswb === 'function' ? await el.exportRswb() : await el.saveXlsx();
    } else {
      throw createUnmountedTabExportError(tabId);
    }
    lastExportMs = Math.max(0, now() - t0);
    return bytes;
  }

  async function exportCurrentXlsxBase64(tabId = mountedTabId) {
    const bytes = await exportCurrentXlsxBytes(tabId);
    return uint8ToBase64(bytes);
  }

  /**
   * Exports flat hydrated `RSWB\x01` bytes (0 DEFLATE on UI thread!) and stages them via binary
   * `POST /__ipc/stage-payload` (0 Base64 / 0 JSON-RPC bloat!), falling back to `xlsxBase64`
   * automatically in headless/mock environments.
   */
  async function exportRpcWorkbookPayloadParams(tabId, seq) {
    if (canUseHydratedRswbExport(tabId)) {
      try {
        const rswbBytes = await exportCurrentRswbOrXlsxBytes(tabId);
        const url = `/__ipc/stage-payload?tabId=${encodeURIComponent(String(tabId))}&seq=${encodeURIComponent(String(seq))}`;
        const resp = await fetch(url, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/octet-stream',
            'X-RS-IPC-Token': ipcToken,
          },
          body: rswbBytes,
        });
        if (resp.ok) {
          return { useStagedPayload: true };
        }
      } catch {
        return { xlsxBase64: await exportCurrentXlsxBase64(tabId) };
      }
    }
    return { xlsxBase64: await exportCurrentXlsxBase64(tabId) };
  }

  function resetTabJournalHistory(tabId, replayedOps = null) {
    if (typeof tabId !== 'number') return;
    const at = getBackendForTab(tabId)?.undoDepth?.();
    // After a replay everything the engine can undo or redo came from the journal itself.
    const replayed = Array.isArray(replayedOps) && replayedOps.length > 0;
    tabJournalHistory.set(tabId, replayed ? { low: 0, high: Infinity, at } : { low: at, high: at, at });
    tabPendingJournaledUndoRedo.delete(tabId);
  }

  async function flushIncrementalOrSnapshotRecovery(tabId, seq, versionAtExport = null) {
    const targetBackend = getBackendForTab(tabId);
    const editSeqAtExport = tabEditSeq.get(tabId) || 0;
    if (!canUseIncrementalJournal(tabId) || !targetBackend) {
      const bytes = await exportCurrentXlsxBytes(tabId);
      if (seq < (tabSnapshotSeq.get(tabId) || 0)) {
        return { staleIgnored: true };
      }
      return uploadRecoveryBytes(tabId, bytes, seq, versionAtExport);
    }

    const drained = targetBackend.drainRecoveryJournal();
    const stagedOps = getTabStagedOps(tabId);
    if (drained.ops?.length > 0) {
      stagedOps.push(...drained.ops);
    }
    // In-journal Undo/Redo (`{ m: 'undo' }`, `{ m: 'redo' }`) replays deterministically in < 0.05 ms
    // via `recovery.appendJournal` without dumping 115 MB RSWB! Full snapshot is only needed when the
    // journal ring buffer overflowed (`!drained.complete`), when undoing/redoing across a prior save/snapshot
    // boundary (`tabNeedsFullRecoverySnapshot`), or if a mock backend omitted journal ops for undo/redo.
    const missingUndoRedoJournalOp =
      tabPendingJournaledUndoRedo.has(tabId) && stagedOps.length === 0;
    const forceFullSnapshot =
      !drained.complete ||
      tabNeedsFullRecoverySnapshot.has(tabId) ||
      missingUndoRedoJournalOp;

    if (forceFullSnapshot) {
      clearTabStagedOps(tabId);
      tabPendingJournaledUndoRedo.delete(tabId);
      const bytes = await exportCurrentRswbOrXlsxBytes(tabId);
      if (seq < (tabSnapshotSeq.get(tabId) || 0)) {
        tabNeedsFullRecoverySnapshot.add(tabId);
        return { staleIgnored: true };
      }
      const res = await uploadRecoveryBytes(tabId, bytes, seq, versionAtExport);
      if (!res?.staleIgnored) {
        if ((tabEditSeq.get(tabId) || 0) === editSeqAtExport) {
          tabNeedsFullRecoverySnapshot.delete(tabId);
          targetBackend.resetRecoveryJournal?.();
          resetTabJournalHistory(tabId);
        }
      } else {
        tabNeedsFullRecoverySnapshot.add(tabId);
      }
      return res;
    }

    tabPendingJournaledUndoRedo.delete(tabId);
    if (stagedOps.length === 0) {
      return { ok: true, staleIgnored: false, emptyIgnored: true };
    }

    const batchToSend = stagedOps.slice();
    clearTabStagedOps(tabId);
    const activeSheetIndex =
      typeof targetBackend.getActiveSheetIndex === 'function'
        ? targetBackend.getActiveSheetIndex()
        : 0;

    const uploadPromise = callHostRpc('recovery.appendJournal', {
      tabId,
      snapshotSeq: seq,
      activeSheetIndex,
      ops: batchToSend,
    }).catch((err) => {
      if (tabs.some((t) => t.tabId === tabId) && err?.code !== 'TAB_NOT_FOUND') {
        const existing = getTabStagedOps(tabId);
        tabStagedJournalOps.set(tabId, batchToSend.concat(existing));
      }
      throw err;
    });

    const entry = {
      tabId,
      seq,
      versionAtExport,
      editSeqAtExport,
      controller: null,
      promise: uploadPromise,
    };
    inFlightRecoveryUpload = entry;
    try {
      return await uploadPromise;
    } finally {
      if (inFlightRecoveryUpload === entry) {
        inFlightRecoveryUpload = null;
      }
    }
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
          // Fall back to JSON-RPC `recovery.save` only when the binary endpoint itself is absent
          // (plain non-IPC 404/405/501 without a structured IPC error code).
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
    if (!isNativeDesktopHost || targetTabId === null || !getBackendForTab(targetTabId)) {
      return false;
    }
    snapshotTabUnsupportedReport(targetTabId);
    if (targetTabId === mountedTabId || targetTabId === selectedTabId) {
      cancelScheduledAutosave();
    }
    if (inFlightRecoveryUpload && inFlightRecoveryUpload.tabId === targetTabId) {
      const sameVersion =
        inFlightRecoveryUpload.versionAtExport !== null &&
        inFlightRecoveryUpload.versionAtExport === currentContentVersion(targetTabId) &&
        inFlightRecoveryUpload.editSeqAtExport === (tabEditSeq.get(targetTabId) || 0);
      await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: !sameVersion });
    }
    const tab = tabs.find((t) => t.tabId === targetTabId);
    const hasPendingStaged = (tabStagedJournalOps.get(targetTabId)?.length ?? 0) > 0;
    const isDirty = Boolean(tab?.dirty || isTabDirtyByEditSeq(targetTabId) || hasPendingStaged);
    if (!tab || !isDirty || (!hasUnsavedVersionChange(targetTabId) && !hasPendingStaged)) {
      return false;
    }
    const versionAtExport = currentContentVersion(targetTabId);
    const editSeqAtExport = tabEditSeq.get(targetTabId) || 0;
    const seq = nextTabSnapshotSeq(targetTabId);
    const res = await flushIncrementalOrSnapshotRecovery(targetTabId, seq, versionAtExport);
    if (!res?.staleIgnored) {
      if (versionAtExport !== null) {
        advanceTabSavedContentVersion(targetTabId, versionAtExport);
      }
      advanceTabFlushedRecoverySeq(targetTabId, editSeqAtExport);
    }
    return true;
  }

  function applyLoadedTabPostState(tabId, journalOps, options = {}) {
    clearTabStagedOps(tabId);
    tabNeedsFullRecoverySnapshot.delete(tabId);
    if (Array.isArray(journalOps) && journalOps.length > 0) {
      if (typeof el.replayRecoveryJournal === 'function') {
        el.replayRecoveryJournal(journalOps);
      } else {
        el.backend?.replayRecoveryJournal?.(journalOps);
      }
    } else {
      el.backend?.resetRecoveryJournal?.();
    }
    resetTabJournalHistory(tabId, journalOps);
    lastPersistentErrorPayload = null;
    if (typeof tabId === 'number') {
      selectedTabId = tabId;
      if (pendingSwitchTargetTabId === null || pendingSwitchTargetTabId === tabId) {
        desiredSelectedTabId = tabId;
      }
      mountedTabId = tabId;
      hydratingTabId = null;
      const tabInfo = tabs.find((t) => t.tabId === tabId);
      const startsDirty = Boolean(options.startsDirty ?? tabInfo?.dirty);
      tabEditSeq.set(tabId, startsDirty ? 1 : 0);
      tabSavedEditSeq.set(tabId, 0);
      tabFlushedRecoveryEditSeq.set(tabId, startsDirty && !options.needsInitialRecoverySeed ? 1 : 0);
      const ver = currentContentVersion(tabId);
      if (ver !== null) {
        tabSavedContentVersion.set(tabId, ver);
      }
      snapshotTabUnsupportedReport(tabId);
      tabViewFlagsSnapshot.set(tabId, snapshotActiveViewFlags(tabId));
    }
    syncGridHydrationLock();
    renderTabBar();
  }

  function activateLiveTabSession(nextTabId) {
    if (typeof nextTabId !== 'number') return false;
    const session = tabSessions.get(nextTabId);
    if (!session || !session.backend || session.backend.isDisposed) return false;
    suppressDirtyDepth += 1;
    try {
      if (el.backend !== session.backend) {
        attachElementToBackend(session.backend, session.viewState);
      }
      lastPersistentErrorPayload = null;
      selectedTabId = nextTabId;
      if (pendingSwitchTargetTabId === null || pendingSwitchTargetTabId === nextTabId) {
        desiredSelectedTabId = nextTabId;
      }
      mountedTabId = nextTabId;
      hydratingTabId = null;
      if (!tabEditSeq.has(nextTabId)) {
        const startsDirty = Boolean(tabs.find((t) => t.tabId === nextTabId)?.dirty);
        tabEditSeq.set(nextTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(nextTabId, 0);
        tabFlushedRecoveryEditSeq.set(nextTabId, startsDirty ? 1 : 0);
      }
      if (!tabSavedContentVersion.has(nextTabId)) {
        const ver = currentContentVersion(nextTabId);
        if (ver !== null) {
          tabSavedContentVersion.set(nextTabId, ver);
        }
      }
      if (!tabViewFlagsSnapshot.has(nextTabId)) {
        tabViewFlagsSnapshot.set(nextTabId, snapshotActiveViewFlags(nextTabId));
      }
      syncGridHydrationLock();
      renderTabBar();
      focusMountedSpreadsheetGrid();
      return true;
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
  }

  async function seedTemplateRecoveryCheckpoint(tabId) {
    if (!isNativeDesktopHost || typeof tabId !== 'number') return;
    const tab = tabs.find((t) => t.tabId === tabId);
    if (tab) {
      tab.dirty = true;
      renderTabBar();
    }
    tabEditSeq.set(tabId, Math.max(1, tabEditSeq.get(tabId) || 0));
    tabSavedEditSeq.set(tabId, 0);
    try {
      const editSeqAtSeed = tabEditSeq.get(tabId) || 1;
      const ver = currentContentVersion(tabId);
      const seq = nextTabSnapshotSeq(tabId);
      const seedBytes = await exportCurrentRswbOrXlsxBytes(tabId);
      const res = await uploadRecoveryBytes(tabId, seedBytes, seq, ver);
      if (!res?.staleIgnored) {
        if (ver !== null) {
          advanceTabSavedContentVersion(tabId, ver);
        }
        advanceTabFlushedRecoverySeq(tabId, editSeqAtSeed);
        if ((tabEditSeq.get(tabId) || 1) === editSeqAtSeed) {
          getBackendForTab(tabId)?.resetRecoveryJournal?.();
          resetTabJournalHistory(tabId);
        }
      }
    } catch (err) {
      console.warn('[desktop-bridge] immediate template recovery seed failed', err);
    }
  }

  async function attachFreshBlankTabSession(nextTabId, templateId = 'blank') {
    await ensurePerTabWasmSupport();
    if (typeof nextTabId !== 'number' || !canManagePerTabWasmSessions()) return false;
    const freshBackend = await createDesktopWasmBackend(currentLocale);
    if (!freshBackend) return false;
    const isTemplate = Boolean(templateId && templateId !== 'blank');
    const prevSameTab = registerTabSession(nextTabId, freshBackend, null);
    suppressDirtyDepth += 1;
    try {
      let targetCell = null;
      if (isTemplate && typeof applyWorkbookTemplate === 'function') {
        applyWorkbookTemplate(freshBackend, templateId, currentLocale);
        targetCell = freshBackend.getOverlayState?.()?.selection?.activeCell ?? null;
      }
      attachElementToBackend(freshBackend, null);
      if (targetCell && (targetCell.row !== 0 || targetCell.col !== 0)) {
        el?.inputController?.selectCell?.(targetCell.row, targetCell.col);
      }
      applyLoadedTabPostState(nextTabId, null, {
        startsDirty: isTemplate,
        needsInitialRecoverySeed: isTemplate,
      });
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
    if (prevSameTab?.backend && prevSameTab.backend !== freshBackend) {
      disposeBackendInstanceSafely(prevSameTab.backend);
    }
    if (isTemplate) {
      await seedTemplateRecoveryCheckpoint(nextTabId);
    }
    startScreenOverlayOpen = false;
    syncWorkspaceChromeState();
    pruneOrphanedTabSessions();
    focusMountedSpreadsheetGrid();
    return true;
  }

  async function prepareGridBeforeSwappingTab(tabId, expectedGen) {
    if (
      activeSaveWarningCancel &&
      typeof tabId === 'number' &&
      (tabId !== selectedTabId || (mountedTabId !== null && tabId !== mountedTabId))
    ) {
      activeSaveWarningCancel();
    }
    const prevLoadedId = mountedTabId;
    if (prevLoadedId !== null && typeof tabId === 'number' && tabId !== prevLoadedId) {
      saveActiveTabViewState(prevLoadedId);
    }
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
        return false;
      }
    }

    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      typeof tabId === 'number' &&
      tabId !== lanSharedSession.tabId &&
      activeCollabClient
    ) {
      await disconnectLocalCollabClient();
      if (expectedGen !== tabLoadGeneration) {
        return false;
      }
    }
    return true;
  }

  async function reconnectLanIfActiveSharedTab() {
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      mountedTabId === lanSharedSession.tabId &&
      selectedTabId === lanSharedSession.tabId &&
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

  async function performLoadWorkbookBytesIntoGrid(bytes, tabId, expectedGen, journalOps = null) {
    if (expectedGen !== tabLoadGeneration) {
      return;
    }
    if (!(await prepareGridBeforeSwappingTab(tabId, expectedGen))) {
      return;
    }
    await ensurePerTabWasmSupport();
    if (expectedGen !== tabLoadGeneration) {
      return;
    }

    if (typeof tabId === 'number' && canManagePerTabWasmSessions()) {
      const targetBackend = await createDesktopWasmBackend(currentLocale);
      if (targetBackend) {
        if (expectedGen !== tabLoadGeneration) {
          targetBackend.dispose?.();
          disposedTabEngineCount += 1;
          return;
        }
        let indicatorStarted = false;
        if (typeof el.beginLoadingIndicator === 'function') {
          indicatorStarted = true;
          el.beginLoadingIndicator();
        }
        try {
          await targetBackend.loadBytes(bytes, false, {
            onProgress: (info) => {
              if (expectedGen === tabLoadGeneration) {
                el.updateLoadingProgress?.(info.progress, info.phase);
              }
            },
          });
        } catch (err) {
          targetBackend.dispose?.();
          disposedTabEngineCount += 1;
          throw err;
        } finally {
          if (indicatorStarted) {
            el.endLoadingIndicator?.(false);
          }
        }
        if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
          targetBackend.dispose?.();
          disposedTabEngineCount += 1;
          return;
        }
        const prevSameTab = registerTabSession(tabId, targetBackend, null);
        suppressDirtyDepth += 1;
        try {
          attachElementToBackend(targetBackend, null);
          applyLoadedTabPostState(tabId, journalOps);
        } finally {
          suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
        }
        if (prevSameTab?.backend && prevSameTab.backend !== targetBackend) {
          disposeBackendInstanceSafely(prevSameTab.backend);
        }
        pruneOrphanedTabSessions();
        startScreenOverlayOpen = false;
        syncWorkspaceChromeState();
        focusMountedSpreadsheetGrid();
        await reconnectLanIfActiveSharedTab();
        return;
      }
    }

    suppressDirtyDepth += 1;
    try {
      await el.loadBytes(bytes, false);
      if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
        return;
      }
      applyLoadedTabPostState(tabId, journalOps);
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }

    startScreenOverlayOpen = false;
    syncWorkspaceChromeState();
    focusMountedSpreadsheetGrid();
    await reconnectLanIfActiveSharedTab();
  }

  async function performLoadSharedBufferIntoGrid(
    sharedBuf,
    byteLength,
    releaseOnce,
    tabId,
    expectedGen,
    journalOps = null,
  ) {
    try {
      if (expectedGen !== tabLoadGeneration) {
        sharedBuf = null;
        releaseOnce();
        return;
      }
      if (!(await prepareGridBeforeSwappingTab(tabId, expectedGen))) {
        sharedBuf = null;
        releaseOnce();
        return;
      }
      await ensurePerTabWasmSupport();
      if (expectedGen !== tabLoadGeneration) {
        sharedBuf = null;
        releaseOnce();
        return;
      }

      if (typeof tabId === 'number' && canManagePerTabWasmSessions()) {
        const targetBackend = await createDesktopWasmBackend(currentLocale);
        if (targetBackend && typeof targetBackend.loadSharedBufferChunks === 'function') {
          if (expectedGen !== tabLoadGeneration) {
            sharedBuf = null;
            releaseOnce();
            targetBackend.dispose?.();
            disposedTabEngineCount += 1;
            return;
          }
          let indicatorStarted = false;
          if (typeof el.beginLoadingIndicator === 'function') {
            indicatorStarted = true;
            el.beginLoadingIndicator();
          }
          try {
            const bufToConsume = sharedBuf;
            sharedBuf = null;
            await targetBackend.loadSharedBufferChunks(
              bufToConsume,
              byteLength,
              releaseOnce,
              false,
              {
                onProgress: (info) => {
                  if (expectedGen === tabLoadGeneration) {
                    el.updateLoadingProgress?.(info.progress, info.phase);
                  }
                },
              },
            );
          } catch (err) {
            releaseOnce();
            targetBackend.dispose?.();
            disposedTabEngineCount += 1;
            throw err;
          } finally {
            // Guarantee OS SharedBuffer section + Host ICoreWebView2SharedBuffer handle are released
            // BEFORE attaching UI state or awaiting LAN reconnection!
            releaseOnce();
            if (indicatorStarted) {
              el.endLoadingIndicator?.(false);
            }
          }
          if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
            targetBackend.dispose?.();
            disposedTabEngineCount += 1;
            return;
          }
          const prevSameTab = registerTabSession(tabId, targetBackend, null);
          suppressDirtyDepth += 1;
          try {
            attachElementToBackend(targetBackend, null);
            applyLoadedTabPostState(tabId, journalOps);
          } finally {
            suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
          }
          if (prevSameTab?.backend && prevSameTab.backend !== targetBackend) {
            disposeBackendInstanceSafely(prevSameTab.backend);
          }
          pruneOrphanedTabSessions();
          startScreenOverlayOpen = false;
          syncWorkspaceChromeState();
          focusMountedSpreadsheetGrid();
          await reconnectLanIfActiveSharedTab();
          return;
        }
      }

      suppressDirtyDepth += 1;
      try {
        const bufToConsume = sharedBuf;
        sharedBuf = null;
        try {
          await el.loadSharedBufferChunks(bufToConsume, byteLength, releaseOnce, false);
        } finally {
          releaseOnce();
        }
        if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
          return;
        }
        applyLoadedTabPostState(tabId, journalOps);
      } finally {
        suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
      }

      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
      focusMountedSpreadsheetGrid();
      await reconnectLanIfActiveSharedTab();
    } finally {
      releaseOnce();
    }
  }

  function loadWorkbookBytesIntoGrid(bytes, tabId, journalOps = null) {
    const gen = ++tabLoadGeneration;
    return trackTabHydration(
      tabId,
      enqueueTabTransition(() =>
        performLoadWorkbookBytesIntoGrid(bytes, tabId, gen, journalOps),
      ),
    );
  }

  function loadSharedBufferIntoGrid(sharedBuf, byteLength, releaseOnce, tabId, journalOps = null) {
    const gen = ++tabLoadGeneration;
    return trackTabHydration(
      tabId,
      enqueueTabTransition(() =>
        performLoadSharedBufferIntoGrid(sharedBuf, byteLength, releaseOnce, tabId, gen, journalOps),
      ),
    );
  }

  function switchToTab(nextTabId) {
    if (dialogInFlight) return Promise.resolve();
    const switchGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    pendingSwitchTargetTabId = nextTabId;
    pendingSwitchGen = switchGen;
    desiredSelectedTabId = nextTabId;
    return enqueueTabTransition(async () => {
      try {
        if (dialogInFlight || switchGen !== tabLoadGeneration) return;
        const prevTabId = mountedTabId !== null ? mountedTabId : selectedTabId;
        if (
          selectedTabId === nextTabId &&
          mountedTabId === nextTabId &&
          typeof nextTabId === 'number' &&
          tabSessions.has(nextTabId) &&
          el.backend === tabSessions.get(nextTabId)?.backend
        ) {
          focusMountedSpreadsheetGrid();
          return;
        }
        if (prevTabId !== null && prevTabId !== nextTabId) {
          saveActiveTabViewState(prevTabId);
          snapshotTabUnsupportedReport(prevTabId);
          try {
            await flushActiveTabRecoveryIfChanged(prevTabId);
            await settleInFlightRecoveryUpload({ tabId: prevTabId, abort: false });
          } catch (flushErr) {
            if (switchGen === tabLoadGeneration) {
              desiredSelectedTabId = selectedTabId;
            }
            console.warn('[desktop-bridge] recovery flush failed on tab switch; aborting switch', flushErr);
            presentDesktopError(flushErr, l10n().errSaveRecovery);
            return;
          }
          if (switchGen !== tabLoadGeneration) return;
          if (
            lanSharedSession &&
            typeof nextTabId === 'number' &&
            nextTabId !== lanSharedSession.tabId &&
            activeCollabClient
          ) {
            await disconnectLocalCollabClient();
            if (switchGen !== tabLoadGeneration) return;
          }
        }
        const hasLiveSession = typeof nextTabId === 'number' && tabSessions.has(nextTabId);
        const switchParams = { tabId: nextTabId };
        if (hasLiveSession) {
          switchParams.clientHasLiveSession = true;
        }
        if (prevTabId !== null && prevTabId !== nextTabId && tabSnapshotSeq.has(prevTabId)) {
          switchParams.previousTabId = prevTabId;
          switchParams.previousSnapshotSeq = tabSnapshotSeq.get(prevTabId);
        }
        const res = await callHostRpc('tab.switch', switchParams);
        if (switchGen !== tabLoadGeneration) return;
        startScreenOverlayOpen = false;
        syncTabStateFromResult(res);
        if (res.delivery === 'already-loaded' && typeof res.activeTabId === 'number') {
          if (activateLiveTabSession(res.activeTabId)) {
            await reconnectLanIfActiveSharedTab();
          }
          return;
        }
        if (res.delivery === 'inline-base64' && res.xlsxBase64) {
          await trackTabHydration(
            res.activeTabId,
            performLoadWorkbookBytesIntoGrid(
              base64ToUint8(res.xlsxBase64),
              res.activeTabId,
              switchGen,
              res.journalOps,
            ),
          );
        }
      } catch (err) {
        if (switchGen === tabLoadGeneration) {
          desiredSelectedTabId = selectedTabId;
        }
        presentDesktopError(err, l10n().errSwitchTab);
      } finally {
        if (pendingSwitchGen === switchGen) {
          pendingSwitchTargetTabId = null;
        }
      }
    });
  }

  async function applyTabCloseDeliveryOutcome(
    res,
    targetTabId,
    closeGen,
    prevSelectedTabId,
    closingMounted,
    closingSelected,
  ) {
    if (res.delivery === 'already-loaded' && typeof res.activeTabId === 'number') {
      if (!closingMounted && !closingSelected && res.activeTabId === prevSelectedTabId) {
        // Closed a background tab: keep active screen/scroll/edit 100% undisturbed (`0 ms`)!
        disposeTabSession(targetTabId);
      } else {
        activateLiveTabSession(res.activeTabId);
        disposeTabSession(targetTabId);
        await reconnectLanIfActiveSharedTab();
      }
      pruneOrphanedTabSessions();
      return;
    }

    if (res.delivery === 'no-tabs' || tabs.length === 0) {
      selectedTabId = null;
      desiredSelectedTabId = null;
      mountedTabId = null;
      hydratingTabId = null;
      startScreenOverlayOpen = false;
      const placeholder = createPlaceholderBackend(currentLocale);
      if (placeholder) {
        attachElementToBackend(placeholder, null);
      } else if (el) {
        el.backend = null;
      }
      disposeTabSession(targetTabId);
      pruneOrphanedTabSessions();
      syncGridHydrationLock();
      syncWorkspaceChromeState();
      document.getElementById('rs-template-card-blank')?.focus?.();
      return;
    }

    if (res.delivery === 'client-blank' && typeof res.activeTabId === 'number') {
      await attachFreshBlankTabSession(res.activeTabId);
      disposeTabSession(targetTabId);
      pruneOrphanedTabSessions();
      return;
    }

    if (res.delivery === 'inline-base64' && res.xlsxBase64) {
      await trackTabHydration(
        res.activeTabId,
        performLoadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          closeGen,
          res.journalOps,
        ),
      );
    }
    disposeTabSession(targetTabId);
    pruneOrphanedTabSessions();
  }

  async function closeTab(targetTabId) {
    if (dialogInFlight) return;
    if (targetTabId === mountedTabId && !tryCommitMountedGridEdit()) {
      return;
    }
    const tab = tabs.find((t) => t.tabId === targetTabId);
    const tabIsDirty = Boolean(tab && (tab.dirty || isTabDirtyByEditSeq(targetTabId)));
    if (tab && tabIsDirty) {
      const ok = await confirmCloseUnsaved([tab], {
        title: l10n().closeTabTitle,
        hint: l10n().closeTabHint,
        accept: l10n().closeTabAccept,
        discards: true,
      });
      if (!ok) {
        focusMountedSpreadsheetGrid();
        return;
      }
    }
    const closeGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    closingTabsInFlight.add(targetTabId);
    pendingSwitchTargetTabId = null;
    pendingSwitchGen = closeGen;
    return enqueueTabTransition(async () => {
      if (dialogInFlight) {
        closingTabsInFlight.delete(targetTabId);
        return;
      }
      try {
        const prevSelectedTabId = selectedTabId;
        const closingSelected = targetTabId === prevSelectedTabId;
        const closingMounted = targetTabId === mountedTabId;
        if (closingSelected || closingMounted) {
          cancelScheduledAutosave();
        }
        clearTabStagedOps(targetTabId);
        tabNeedsFullRecoverySnapshot.delete(targetTabId);
        await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: true });
        if (closingMounted) {
          // Immediately sever closed tab C's backend from `<r-spreadsheet>` BEFORE awaiting IPC
          // so `Ctrl+S` during Tab B hydration can NEVER export closed Tab C's grid bytes!
          unmountGridTabImmediate(targetTabId);
        }
        const closingLanSharedTab =
          Boolean(lanSharedSession && lanSharedSession.tabId === targetTabId);
        if (closingLanSharedTab) {
          lanSharedSession = null;
          await disconnectLocalCollabClient();
        }
        const loadedTabIds = [...tabSessions.keys()].filter((id) => id !== targetTabId);
        const closeParams = { tabId: targetTabId, discardRecovery: true };
        if (loadedTabIds.length > 0) closeParams.loadedTabIds = loadedTabIds;
        if (canManagePerTabWasmSessions()) closeParams.clientCreatesBlankSession = true;

        const res = await callHostRpc('tab.close', closeParams);
        if (closingLanSharedTab) updateLanUi({ active: false });
        syncTabStateFromResult(res, true);
        await applyTabCloseDeliveryOutcome(
          res,
          targetTabId,
          closeGen,
          prevSelectedTabId,
          closingMounted,
          closingSelected,
        );
      } catch (err) {
        presentDesktopError(err, l10n().errCloseTab);
      } finally {
        closingTabsInFlight.delete(targetTabId);
      }
    });
  }

  function syncTabStateFromResult(res, skipPrune = false, isInitialBoot = false) {
    if (!res || typeof res !== 'object') return;
    if (!isInitialBoot) {
      hasExplicitSelectionAfterBoot = true;
    }
    const prevSelected = selectedTabId;
    if (Array.isArray(res.recentFiles)) {
      recentFiles = res.recentFiles;
      renderRecentFilesList();
    }
    if (Array.isArray(res.tabs)) {
      for (const nextTab of res.tabs) {
        if (typeof nextTab?.tabId === 'number' && isTabDirtyByEditSeq(nextTab.tabId)) {
          nextTab.dirty = true;
        }
      }
      tabs = res.tabs;
    }
    if (res.activeTabId === null || tabs.length === 0) {
      selectedTabId = null;
    } else if (typeof res.activeTabId === 'number') {
      selectedTabId = res.activeTabId;
    } else if (res.tab && typeof res.tab.tabId === 'number') {
      selectedTabId = res.tab.tabId;
    }
    if (pendingSwitchTargetTabId === null || selectedTabId === pendingSwitchTargetTabId) {
      desiredSelectedTabId = selectedTabId;
    }
    if (activeSaveWarningCancel && selectedTabId !== prevSelected) {
      activeSaveWarningCancel();
    }
    if (!skipPrune) {
      pruneOrphanedTabSessions();
    }
    syncGridHydrationLock();
    renderTabBar();
    syncWorkspaceChromeState();
    for (const check of [...tabAnnouncementChecks]) check();
  }

  function scheduleCrashRecoveryAutosave(targetTabId = mountedTabId) {
    if (!isNativeDesktopHost || typeof targetTabId !== 'number') return;
    cancelScheduledAutosave();
    const scheduledTabId = targetTabId;
    const delayMs = canUseIncrementalJournal(scheduledTabId)
      ? 600
      : Math.min(10000, Math.max(1800, Math.round(lastExportMs * 25)));
    autosaveTimer = setTimeout(() => {
      autosaveTimer = null;
      const runCheckpoint = async () => {
        autosaveIdleId = null;
        if (closeInFlight || dialogInFlight || !tabs.some((t) => t.tabId === scheduledTabId)) {
          return;
        }
        if (savingTabsInFlight.has(scheduledTabId)) {
          scheduleCrashRecoveryAutosave(scheduledTabId);
          return;
        }
        if (!getBackendForTab(scheduledTabId)) return;
        const pendingStagedLen = tabStagedJournalOps.get(scheduledTabId)?.length ?? 0;
        if (!hasUnsavedVersionChange(scheduledTabId) && pendingStagedLen === 0) {
          return;
        }
        try {
          const versionAtExport = currentContentVersion(scheduledTabId);
          const editSeqAtExport = tabEditSeq.get(scheduledTabId) || 0;
          const seq = nextTabSnapshotSeq(scheduledTabId);
          if (!canUseIncrementalJournal(scheduledTabId)) {
            const bytes = await exportCurrentXlsxBytes(scheduledTabId);
            if (closeInFlight || dialogInFlight || !tabs.some((t) => t.tabId === scheduledTabId)) {
              return;
            }
            if (seq < (tabSnapshotSeq.get(scheduledTabId) || 0)) return;
            if (!hasUnsavedVersionChange(scheduledTabId)) return;
            const res = await uploadRecoveryBytes(scheduledTabId, bytes, seq, versionAtExport);
            consecutiveAutosaveFailures = 0;
            if (!res?.staleIgnored) {
              if (versionAtExport !== null) {
                advanceTabSavedContentVersion(scheduledTabId, versionAtExport);
              }
              advanceTabFlushedRecoverySeq(scheduledTabId, editSeqAtExport);
            }
            return;
          }
          const res = await flushIncrementalOrSnapshotRecovery(
            scheduledTabId,
            seq,
            versionAtExport,
          );
          consecutiveAutosaveFailures = 0;
          if (!res?.staleIgnored) {
            if (versionAtExport !== null) {
              advanceTabSavedContentVersion(scheduledTabId, versionAtExport);
            }
            advanceTabFlushedRecoverySeq(scheduledTabId, editSeqAtExport);
          }
        } catch (err) {
          if (
            err &&
            (err.name === 'AbortError' ||
              err.code === 'TAB_NOT_FOUND' ||
              err.code === 'TAB_HYDRATING')
          ) {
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

  async function buildActiveClosePrepareParams(closingTabId, activeIsDirty) {
    const snapshotSeq = closingTabId !== null ? nextTabSnapshotSeq(closingTabId) : null;
    const prepParams = { tabId: closingTabId, dirty: activeIsDirty };
    if (snapshotSeq !== null) {
      prepParams.snapshotSeq = snapshotSeq;
    }
    const closingBackend = closingTabId !== null ? getBackendForTab(closingTabId) : null;
    if (!activeIsDirty || closingTabId === null || !closingBackend) {
      prepParams.xlsxBase64 = null;
      return prepParams;
    }
    if (!canUseIncrementalJournal(closingTabId)) {
      try {
        prepParams.xlsxBase64 = await exportCurrentXlsxBase64(closingTabId);
      } catch {
        prepParams.xlsxBase64 = null;
      }
      return prepParams;
    }

    const drained = closingBackend.drainRecoveryJournal();
    const opsToClose = getTabStagedOps(closingTabId).concat(drained.ops || []);
    const missingUndoRedoOp =
      tabPendingJournaledUndoRedo.has(closingTabId) && opsToClose.length === 0;
    const forceFull =
      !drained.complete ||
      tabNeedsFullRecoverySnapshot.has(closingTabId) ||
      missingUndoRedoOp;
    clearTabStagedOps(closingTabId);
    tabPendingJournaledUndoRedo.delete(closingTabId);

    if (!forceFull) {
      if (opsToClose.length > 0) {
        prepParams.journalOps = opsToClose;
        prepParams.activeSheetIndex =
          typeof closingBackend.getActiveSheetIndex === 'function'
            ? closingBackend.getActiveSheetIndex()
            : 0;
      }
      return prepParams;
    }

    try {
      Object.assign(
        prepParams,
        await exportRpcWorkbookPayloadParams(closingTabId, snapshotSeq || 1),
      );
      tabNeedsFullRecoverySnapshot.delete(closingTabId);
      resetTabJournalHistory(closingTabId);
    } catch {
      prepParams.xlsxBase64 = null;
    }
    return prepParams;
  }

  async function handleHostCloseRequested() {
    if (!isNativeDesktopHost || closeInFlight) return;
    closeInFlight = true;
    try {
      if (!tryCommitMountedGridEdit()) {
        await tryAsyncBestEffort(() =>
          callHostRpc('app.confirmClose', { confirm: false, discardRecovery: false }),
        );
        focusMountedSpreadsheetGrid();
        return;
      }
      const hadPendingUpload = inFlightRecoveryUpload !== null;
      const closingTabId = mountedTabId !== null ? mountedTabId : selectedTabId;
      const activeStagedLen =
        typeof closingTabId === 'number' ? (tabStagedJournalOps.get(closingTabId)?.length ?? 0) : 0;
      const hadPendingDebounce =
        autosaveTimer !== null ||
        autosaveIdleId !== null ||
        hadPendingUpload ||
        activeStagedLen > 0;
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ abort: true });

      for (const otherTabId of [...tabSessions.keys()]) {
        if (otherTabId !== closingTabId) {
          await tryAsyncBestEffort(() => flushActiveTabRecoveryIfChanged(otherTabId));
        }
      }

      const currentTab = tabs.find((t) => t.tabId === closingTabId);
      const activeIsDirty = Boolean(
        (currentTab && (currentTab.dirty || isTabDirtyByEditSeq(closingTabId))) ||
          hadPendingDebounce,
      );
      const prepParams = await buildActiveClosePrepareParams(closingTabId, activeIsDirty);
      const prep = await callHostRpc('app.prepareClose', prepParams);

      if (prep?.canCloseImmediately) {
        await callHostRpc('app.confirmClose', { confirm: true, discardRecovery: false });
        return;
      }

      const dirtyList = Array.isArray(prep?.dirtyTabs)
        ? prep.dirtyTabs
        : tabs.filter((t) => t.dirty || isTabDirtyByEditSeq(t.tabId));
      const confirmed = await confirmCloseUnsaved(dirtyList, {
        title: l10n().closeAppTitle,
        hint: l10n().closeAppHint,
        accept: l10n().closeAppTitle,
      });
      await callHostRpc('app.confirmClose', {
        confirm: confirmed,
        discardRecovery: false,
      });
      if (!confirmed) {
        focusMountedSpreadsheetGrid();
      }
    } catch {
      await tryAsyncBestEffort(async () => {
        const dirtyList = tabs.filter((t) => t.dirty || isTabDirtyByEditSeq(t.tabId));
        const ok =
          dirtyList.length === 0 ||
          (await confirmCloseUnsaved(dirtyList, {
            title: l10n().closeAppTitle,
            hint: '',
            accept: l10n().closeAppTitle,
          }));
        await callHostRpc('app.confirmClose', {
          confirm: ok,
          discardRecovery: false,
        });
      });
    } finally {
      closeInFlight = false;
    }
  }

  function recordTabMutationAndMarkDirty(ownerTabId, ownerBackend = null) {
    if (isSuppressingDirty() || !isNativeDesktopHost || typeof ownerTabId !== 'number') return;
    const ownerTab = tabs.find((t) => t.tabId === ownerTabId);
    if (!ownerTab) return;
    const nextEditSeq = (tabEditSeq.get(ownerTabId) || 0) + 1;
    tabEditSeq.set(ownerTabId, nextEditSeq);

    const backendRef = ownerBackend || getBackendForTab(ownerTabId);
    const activeSheetIndex =
      typeof backendRef?.getActiveSheetIndex === 'function'
        ? backendRef.getActiveSheetIndex()
        : 0;
    if (!ownerTab.dirty) {
      ownerTab.dirty = true;
      renderTabBar();
      const markSeq = nextTabSnapshotSeq(ownerTabId);
      void callHostRpc('tab.markDirty', {
        tabId: ownerTabId,
        dirty: true,
        snapshotSeq: markSeq,
        activeSheetIndex,
      }).catch(() => {});
    }
    scheduleCrashRecoveryAutosave(ownerTabId);
  }

  function handleTabBackendEdit(ownerTabId, ownerBackend, detail) {
    if (isSuppressingDirty() || !isNativeDesktopHost || typeof ownerTabId !== 'number') return;
    if (detail?.kind === 'load') return;
    if (detail?.kind !== 'remote-delta') {
      const history = tabJournalHistory.get(ownerTabId) ?? { low: 0, high: 0, at: 0 };
      const at = ownerBackend?.undoDepth?.();
      if (detail?.kind === 'undo' || detail?.kind === 'redo') {
        if (at >= history.low && at <= history.high) {
          tabPendingJournaledUndoRedo.add(ownerTabId);
        } else {
          tabNeedsFullRecoverySnapshot.add(ownerTabId);
        }
      } else if (at !== history.at) {
        history.high = at;
      }
      tabJournalHistory.set(ownerTabId, { ...history, at });
    }
    if (
      detail?.kind === 'sheet' ||
      detail?.kind === 'undo' ||
      detail?.kind === 'redo' ||
      detail?.kind === 'remote-delta'
    ) {
      tabViewFlagsSnapshot.set(ownerTabId, snapshotActiveViewFlags(ownerTabId));
    }
    recordTabMutationAndMarkDirty(ownerTabId, ownerBackend);
  }

  // Fallback edit listener for single-element/mocked backends without direct `subscribeEdits`
  el.addEventListener('rs-cell-change', (ev) => {
    if (isSuppressingDirty() || !isNativeDesktopHost) return;
    const directOwnerId = findOwnerTabIdForBackend(el?.backend);
    if (directOwnerId !== null && tabSessions.get(directOwnerId)?.hasDirectEditSub) {
      return;
    }
    const ownerTabId = directOwnerId ?? mountedTabId;
    if (ownerTabId === null || el?.backend?.kind === 'standalone-light') return;
    handleTabBackendEdit(ownerTabId, el?.backend, ev.detail);
  });

  // Persisted sheet view flags (`showGridlines`, `showFormulas`) also mark the owning tab dirty & autosave
  el.addEventListener('rs-view-change', () => {
    if (isSuppressingDirty() || !isNativeDesktopHost) return;
    const ownerTabId = findOwnerTabIdForBackend(el?.backend) ?? mountedTabId;
    if (ownerTabId === null || el?.backend?.kind === 'standalone-light') return;
    const nextSnap = snapshotActiveViewFlags(ownerTabId);
    const prevSnap = tabViewFlagsSnapshot.get(ownerTabId);
    if (prevSnap === undefined || nextSnap === prevSnap) return;
    tabViewFlagsSnapshot.set(ownerTabId, nextSnap);
    recordTabMutationAndMarkDirty(ownerTabId, el?.backend);
  });

  /* --- File Operations --- */

  async function applyInlineTemplateFallbackIfNeeded(templateId, targetTabId = mountedTabId) {
    if (templateId === 'blank' || typeof applyWorkbookTemplate !== 'function' || !el?.backend) {
      return;
    }
    suppressDirtyDepth += 1;
    try {
      applyWorkbookTemplate(el.backend, templateId, currentLocale);
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
    if (typeof targetTabId === 'number') {
      await seedTemplateRecoveryCheckpoint(targetTabId);
    }
  }

  async function executeCreateFromTemplate(templateId, newGen) {
    if (dialogInFlight || newGen !== tabLoadGeneration) return;
    if (mountedTabId !== null) {
      saveActiveTabViewState(mountedTabId);
      await flushActiveTabRecoveryIfChanged(mountedTabId);
    }
    if (lanSharedSession && activeCollabClient) {
      await disconnectLocalCollabClient();
    }
    await ensurePerTabWasmSupport();
    const spec = listWorkbookTemplates().find((t) => t.id === templateId) || null;
    const customTitle =
      spec && templateId !== 'blank'
        ? resolveLocalizedTemplateCopy(spec.suggestedFileName, currentLocale)
        : null;
    const newParams = {};
    if (canManagePerTabWasmSessions()) {
      newParams.clientCreatesBlankSession = true;
    }
    if (customTitle) {
      newParams.title = customTitle;
    }
    const res = await callHostRpc('tab.new', newParams);
    if (newGen !== tabLoadGeneration) return;
    if (typeof res?.activeTabId === 'number') {
      desiredSelectedTabId = res.activeTabId;
      if (pendingSwitchGen === newGen) {
        pendingSwitchTargetTabId = res.activeTabId;
      }
    } else if (pendingSwitchGen === newGen) {
      pendingSwitchTargetTabId = null;
    }
    startScreenOverlayOpen = false;
    syncTabStateFromResult(res);
    if (res.delivery === 'client-blank' && typeof res.activeTabId === 'number') {
      await attachFreshBlankTabSession(res.activeTabId, templateId);
      return;
    }
    if (res.delivery === 'inline-base64' && res.xlsxBase64) {
      await trackTabHydration(
        res.activeTabId,
        performLoadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          newGen,
          res.journalOps,
        ),
      );
      await applyInlineTemplateFallbackIfNeeded(templateId, res.activeTabId);
    }
  }

  async function handleCreateFromTemplate(templateId = 'blank') {
    if (dialogInFlight || templateCreationBusy) return;
    templateCreationBusy = true;
    const newGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    pendingSwitchTargetTabId = -1;
    pendingSwitchGen = newGen;
    try {
      await enqueueTabTransition(async () => {
        try {
          await executeCreateFromTemplate(templateId, newGen);
        } catch (err) {
          if (newGen === tabLoadGeneration) {
            desiredSelectedTabId = selectedTabId;
          }
          presentDesktopError(err, l10n().errNewTab);
        }
      });
    } finally {
      if (pendingSwitchGen === newGen) {
        pendingSwitchTargetTabId = null;
      }
      templateCreationBusy = false;
    }
  }

  async function handleNewTab() {
    return handleCreateFromTemplate('blank');
  }

  async function handleOpenRecentFile(filePath) {
    if (!isNativeDesktopHost || dialogInFlight || !filePath) return;
    try {
      await ensurePerTabWasmSupport();
      const res = await callHostRpc('file.openRecent', { path: filePath });
      startScreenOverlayOpen = false;
      syncTabStateFromResult(res);
      if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          res.journalOps,
        );
      }
    } catch (err) {
      if (Array.isArray(err?.details?.recentFiles)) {
        recentFiles = err.details.recentFiles;
        renderRecentFilesList();
      }
      presentDesktopError(err, l10n().errOpenFile);
    }
  }

  async function handleRemoveRecentFile(filePath) {
    if (!isNativeDesktopHost || dialogInFlight || !filePath) return;
    try {
      const res = await callHostRpc('file.removeRecent', { path: filePath });
      if (Array.isArray(res?.recentFiles)) {
        recentFiles = res.recentFiles;
        renderRecentFilesList();
      }
    } catch (err) {
      presentDesktopError(err, l10n().errGenericApp);
    }
  }

  async function handleOpenDialog() {
    if (dialogInFlight) return;
    dialogInFlight = true;
    syncAnimationsPaused();
    try {
      await ensurePerTabWasmSupport();
      const res = await callHostRpc('file.openDialog', {}, 0);
      if (!res?.cancelled) {
        startScreenOverlayOpen = false;
        syncTabStateFromResult(res);
        if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
          await loadWorkbookBytesIntoGrid(
            base64ToUint8(res.xlsxBase64),
            res.activeTabId,
            res.journalOps,
          );
        }
      }
    } catch (err) {
      presentDesktopError(err, l10n().errOpenFile);
    } finally {
      dialogInFlight = false;
      syncAnimationsPaused();
      focusMountedSpreadsheetGrid();
    }
  }

  function drainPreSaveJournalOps(savingTabId, savingBackend) {
    if (!canUseIncrementalJournal(savingTabId) || !savingBackend) {
      return null;
    }
    const drained = savingBackend.drainRecoveryJournal();
    const ops = getTabStagedOps(savingTabId).concat(drained?.ops || []);
    clearTabStagedOps(savingTabId);
    return { complete: Boolean(drained?.complete), ops };
  }

  function restorePreSaveJournalOps(savingTabId, drainedState) {
    if (!drainedState) return;
    if (!drainedState.complete) {
      tabNeedsFullRecoverySnapshot.add(savingTabId);
    } else if (drainedState.ops.length > 0) {
      tabStagedJournalOps.set(
        savingTabId,
        drainedState.ops.concat(getTabStagedOps(savingTabId)),
      );
    }
  }

  async function applyCompletedSaveState(
    savingTabId,
    savingBackend,
    savingEditSeq,
    versionAtExport,
    hadUndoSnapshotFlag,
    res,
  ) {
    tabSavedEditSeq.set(savingTabId, savingEditSeq);
    advanceTabFlushedRecoverySeq(savingTabId, savingEditSeq);
    if (versionAtExport !== null) {
      advanceTabSavedContentVersion(savingTabId, versionAtExport);
    }
    el.clearUnsupportedContent?.();
    tabUnsupportedReports.delete(savingTabId);

    const currentEditSeq = tabEditSeq.get(savingTabId) || 0;
    const concurrentEditsOccurred = currentEditSeq !== savingEditSeq;
    if (!concurrentEditsOccurred) {
      clearTabStagedOps(savingTabId);
      savingBackend?.resetRecoveryJournal?.('file');
      resetTabJournalHistory(savingTabId);
      if (hadUndoSnapshotFlag) {
        tabNeedsFullRecoverySnapshot.delete(savingTabId);
      }
      tabViewFlagsSnapshot.set(savingTabId, snapshotActiveViewFlags(savingTabId));
    }
    syncTabStateFromResult(res);
    if (concurrentEditsOccurred) {
      const liveTab = tabs.find((t) => t.tabId === savingTabId);
      if (liveTab && !liveTab.dirty) {
        liveTab.dirty = true;
        renderTabBar();
      }
      await tryAsyncBestEffort(() =>
        callHostRpc('tab.markDirty', {
          tabId: savingTabId,
          dirty: true,
          snapshotSeq: nextTabSnapshotSeq(savingTabId),
          activeSheetIndex:
            typeof savingBackend?.getActiveSheetIndex === 'function'
              ? savingBackend.getActiveSheetIndex()
              : 0,
        }),
      );
      scheduleCrashRecoveryAutosave(savingTabId);
    }
  }

  async function confirmOverwriteUnsupportedIfNeeded(savingTabId, forceSaveAs) {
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
    if (!isOverwriteXlsx || !unsupportedReport?.hasUnsupported) {
      return 'continue';
    }
    dialogInFlight = true;
    syncAnimationsPaused();
    try {
      return await promptDesktopSaveWarning(unsupportedReport);
    } finally {
      dialogInFlight = false;
      syncAnimationsPaused();
    }
  }

  async function handleSave(forceSaveAs = false, explicitTabId = null) {
    if (!isNativeDesktopHost || dialogInFlight) return false;
    const savingTabId = typeof explicitTabId === 'number' ? explicitTabId : selectedTabId;
    if (savingTabId === null || savingTabsInFlight.has(savingTabId)) return false;

    const pendingHydration = activeHydrationByTab.get(savingTabId);
    if (pendingHydration) {
      await tryAsyncBestEffort(() => pendingHydration);
    }
    if (
      selectedTabId !== savingTabId ||
      mountedTabId !== savingTabId ||
      !getBackendForTab(savingTabId) ||
      !tryCommitMountedGridEdit()
    ) {
      return false;
    }

    const decision = await confirmOverwriteUnsupportedIfNeeded(savingTabId, forceSaveAs);
    if (decision === 'cancel' || selectedTabId !== savingTabId || mountedTabId !== savingTabId) {
      focusMountedSpreadsheetGrid();
      return false;
    }
    if (decision === 'save-as') {
      return handleSave(true, savingTabId);
    }
    if (!getBackendForTab(savingTabId)) return false;

    const currentTab = tabs.find((t) => t.tabId === savingTabId);
    const opensSystemSaveDialog =
      forceSaveAs ||
      !currentTab?.filePath ||
      Boolean(currentTab?.requiresSaveAs) ||
      currentTab?.format === 'xls' ||
      currentTab?.formatBadge === 'XLS';

    savingTabsInFlight.add(savingTabId);
    if (opensSystemSaveDialog) {
      dialogInFlight = true;
      syncAnimationsPaused();
    }
    let didSave = false;
    let drainedPreSave = null;
    try {
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: savingTabId, abort: true });
      if (
        selectedTabId !== savingTabId ||
        mountedTabId !== savingTabId ||
        !getBackendForTab(savingTabId) ||
        !tryCommitMountedGridEdit()
      ) {
        return false;
      }

      const savingBackend = getBackendForTab(savingTabId);
      const savingEditSeq = tabEditSeq.get(savingTabId) || 0;
      const hadUndoSnapshotFlag = tabNeedsFullRecoverySnapshot.has(savingTabId);
      const versionAtExport = currentContentVersion(savingTabId);
      const snapshotSeq = nextTabSnapshotSeq(savingTabId);
      drainedPreSave = drainPreSaveJournalOps(savingTabId, savingBackend);

      const payloadParams = await exportRpcWorkbookPayloadParams(savingTabId, snapshotSeq);
      if (!tabs.some((t) => t.tabId === savingTabId)) {
        return false;
      }
      const method = forceSaveAs ? 'file.saveAs' : 'file.save';
      const params = forceSaveAs
        ? { tabId: savingTabId, ...payloadParams, snapshotSeq }
        : { tabId: savingTabId, ...payloadParams, snapshotSeq, promptIfSaveAsRequired: true };
      const res = await callHostRpc(method, params, 0);
      if (res && res.saved) {
        didSave = true;
        drainedPreSave = null;
        await applyCompletedSaveState(
          savingTabId,
          savingBackend,
          savingEditSeq,
          versionAtExport,
          hadUndoSnapshotFlag,
          res,
        );
        showToast(l10n().savedToast(res.tab?.title || l10n().defaultWorkbookName), 'success');
      } else {
        restorePreSaveJournalOps(savingTabId, drainedPreSave);
        drainedPreSave = null;
      }
    } catch (err) {
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      presentDesktopError(err, l10n().errSaveFile);
    } finally {
      savingTabsInFlight.delete(savingTabId);
      if (opensSystemSaveDialog) {
        dialogInFlight = false;
        syncAnimationsPaused();
      }
      focusMountedSpreadsheetGrid();
    }
    return didSave;
  }

  window.__rsSaveActiveTabAsPath = async (destPath) => {
    if (!isNativeDesktopHost || selectedTabId === null || mountedTabId !== selectedTabId || !destPath) {
      return false;
    }
    if (!tryCommitMountedGridEdit()) return false;
    const savingTabId = mountedTabId;
    cancelScheduledAutosave();
    await settleInFlightRecoveryUpload({ tabId: savingTabId, abort: true });
    const savingBackend = getBackendForTab(savingTabId);
    const savingEditSeq = tabEditSeq.get(savingTabId) || 0;
    const hadUndoSnapshotFlag = tabNeedsFullRecoverySnapshot.has(savingTabId);
    const versionAtExport = currentContentVersion(savingTabId);
    const snapshotSeq = nextTabSnapshotSeq(savingTabId);
    let drainedPreSave = drainPreSaveJournalOps(savingTabId, savingBackend);
    try {
      const payloadParams = await exportRpcWorkbookPayloadParams(savingTabId, snapshotSeq);
      const res = await callHostRpc(
        'file.saveAs',
        { tabId: savingTabId, path: destPath, ...payloadParams, snapshotSeq },
        0,
      );
      if (res && res.saved) {
        drainedPreSave = null;
        await applyCompletedSaveState(
          savingTabId,
          savingBackend,
          savingEditSeq,
          versionAtExport,
          hadUndoSnapshotFlag,
          res,
        );
        return true;
      }
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      return false;
    } catch (err) {
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      throw err;
    }
  };

  /* --- Vector Print Preview & Light-Paper PDF Export --- */

  const DESKTOP_MARGIN_PRESETS_MM = {
    normal: { top: 19.05, right: 17.78, bottom: 19.05, left: 17.78, header: 7.62, footer: 7.62 },
    narrow: { top: 19.05, right: 6.35, bottom: 19.05, left: 6.35, header: 7.62, footer: 7.62 },
    wide: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4, header: 12.7, footer: 12.7 },
  };
  let printCurrentPage = 1;
  let printTotalPages = 1;

  function colIdxToA1(col) {
    let n = Math.max(0, Math.trunc(col)) + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.trunc((n - 1) / 26);
    }
    return out || 'A';
  }

  function formatRectA1(r) {
    if (!r) return '';
    const r1 = Math.min(r.startRow, r.endRow);
    const c1 = Math.min(r.startCol, r.endCol);
    const r2 = Math.max(r.startRow, r.endRow);
    const c2 = Math.max(r.startCol, r.endCol);
    const s = `${colIdxToA1(c1)}${r1 + 1}`;
    const e = `${colIdxToA1(c2)}${r2 + 1}`;
    return s === e ? s : `${s}:${e}`;
  }

  function currentDesktopSelectionRange() {
    const ov = el?.backend?.getOverlayState?.();
    const sel = ov?.selection;
    if (sel?.ranges && sel.ranges.length > 0) return sel.ranges[0];
    if (sel?.activeCell) {
      return {
        startRow: sel.activeCell.row,
        startCol: sel.activeCell.col,
        endRow: sel.activeCell.row,
        endCol: sel.activeCell.col,
      };
    }
    return null;
  }

  function detectDesktopMarginPreset(m) {
    if (!m) return 'normal';
    const near = (a, b) => Math.abs(Number(a) - Number(b)) <= 0.2;
    for (const k of ['normal', 'narrow', 'wide']) {
      const p = DESKTOP_MARGIN_PRESETS_MM[k];
      if (near(m.top, p.top) && near(m.right, p.right) && near(m.bottom, p.bottom) && near(m.left, p.left)) {
        return k;
      }
    }
    return 'custom';
  }

  function classifyDesktopHfPreset(tpl) {
    if (tpl === undefined || tpl === null || tpl === '') {
      return 'none';
    }
    if (tpl === '&F — &A') return 'file-sheet';
    if (tpl === '&A · &D') return 'sheet-date';
    if (
      tpl === l10n().printFooterTemplate ||
      tpl === 'Trang &P / &N' ||
      tpl === 'Page &P / &N' ||
      tpl === '第 &P / &N 页'
    ) {
      return 'page-total';
    }
    return 'custom';
  }

  function resolveDesktopHfTemplate(presetId, customId) {
    const preset = document.getElementById(presetId)?.value || 'none';
    if (preset === 'none') return '';
    if (preset === 'file-sheet') return '&F — &A';
    if (preset === 'sheet-date') return '&A · &D';
    if (preset === 'page-total') return l10n().printFooterTemplate;
    return document.getElementById(customId)?.value ?? '';
  }

  function syncDesktopConditionalPrintFields() {
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const scaleRow = document.getElementById('print-scale-row');
    if (scaleRow) scaleRow.hidden = fitMode !== 'actual';
    const fitCustomRow = document.getElementById('print-fit-custom-row');
    if (fitCustomRow) fitCustomRow.hidden = fitMode !== 'fit-custom';

    const mPreset = document.getElementById('print-margins-preset')?.value || 'normal';
    const mCustomRow = document.getElementById('print-margins-custom-row');
    if (mCustomRow) mCustomRow.hidden = mPreset !== 'custom';

    const pagesMode = document.getElementById('print-pages-mode')?.value || 'all';
    const pageRangeRow = document.getElementById('print-page-range-row');
    if (pageRangeRow) pageRangeRow.hidden = pagesMode !== 'range';

    const hdrPreset = document.getElementById('print-header-preset')?.value || 'none';
    const hdrCustom = document.getElementById('print-header-custom');
    if (hdrCustom) hdrCustom.hidden = hdrPreset !== 'custom';

    const ftrPreset = document.getElementById('print-footer-preset')?.value || 'none';
    const ftrCustom = document.getElementById('print-footer-custom');
    if (ftrCustom) ftrCustom.hidden = ftrPreset !== 'custom';

    const scope = document.getElementById('print-scope')?.value || 'active-sheet';
    const ignoreRow = document.getElementById('print-ignore-area-row');
    if (ignoreRow) {
      const hasPa = Boolean(el?.controller?.printSetup?.printArea);
      ignoreRow.hidden = !hasPa || scope === 'selection';
    }
  }

  function syncCustomPaperOptionInSelect(ps) {
    const paperSel = document.getElementById('print-paper-size');
    const rawPaper = ps?.paperSize || 'A4';
    const isCustom =
      rawPaper === 'Custom' || !['A4', 'Letter', 'A3', 'Legal'].includes(String(rawPaper));
    let customOpt = paperSel?.querySelector?.('option[value="Custom"]') || null;
    if (isCustom) {
      const cw = Number(
        ps?.customPaperWidthMm ?? ps?.customWidthMm ?? ps?.customPaperMm?.[0] ?? 210,
      );
      const ch = Number(
        ps?.customPaperHeightMm ?? ps?.customHeightMm ?? ps?.customPaperMm?.[1] ?? 297,
      );
      const safeW = Number.isFinite(cw) && cw >= 25 ? Number(cw.toFixed(1)) : 210;
      const safeH = Number.isFinite(ch) && ch >= 25 ? Number(ch.toFixed(1)) : 297;
      activeCustomPaperMm = [safeW, safeH];
      if (paperSel && !customOpt && typeof document.createElement === 'function') {
        customOpt = document.createElement('option');
        customOpt.value = 'Custom';
        paperSel.appendChild(customOpt);
      }
      if (customOpt) {
        customOpt.hidden = false;
        customOpt.textContent = l10n().paperCustom(safeW, safeH);
      }
      return 'Custom';
    }
    activeCustomPaperMm = null;
    if (customOpt) {
      customOpt.hidden = true;
    }
    return rawPaper;
  }

  function populatePrintControlsFromSheetSetup() {
    const ps = el?.controller?.printSetup;
    const setVal = (id, v) => {
      const node = document.getElementById(id);
      if (node && v !== undefined && v !== null) node.value = String(v);
    };
    const setChk = (id, v) => {
      const node = document.getElementById(id);
      if (node) node.checked = Boolean(v);
    };

    const selA1 = formatRectA1(currentDesktopSelectionRange());
    setSelectOptionText('print-scope', 'selection', l10n().scopeSelection(selA1));
    setVal('print-scope', 'active-sheet');
    setChk('print-ignore-area', false);
    setVal('print-pages-mode', 'all');
    setVal('print-page-from', 1);

    if (ps) {
      const effectivePaperVal = syncCustomPaperOptionInSelect(ps);
      setVal('print-paper-size', effectivePaperVal);
      setVal('print-orientation', ps.orientation || 'portrait');
      setVal('print-fit-mode', ps.fitMode || 'fit-columns');
      setVal('print-scale-percent', ps.scalePercent ?? 100);
      setVal('print-fit-wide', ps.fitToWidth ?? 1);
      setVal('print-fit-tall', ps.fitToHeight ?? 0);

      const m = ps.marginsMm || DESKTOP_MARGIN_PRESETS_MM.normal;
      const preset = detectDesktopMarginPreset(m);
      setVal('print-margins-preset', preset);
      setVal('print-margin-top', Number(m.top.toFixed(1)));
      setVal('print-margin-right', Number(m.right.toFixed(1)));
      setVal('print-margin-bottom', Number(m.bottom.toFixed(1)));
      setVal('print-margin-left', Number(m.left.toFixed(1)));
      setChk('print-center-horiz', ps.centerHorizontally);
      setChk('print-center-vert', ps.centerVertically);

      setVal('print-repeat-rows', ps.repeatHeaderRows ?? 0);
      setVal('print-repeat-cols', ps.repeatHeaderCols ?? 0);
      setVal('print-page-order', ps.pageOrder || 'down-then-over');
      setChk('print-gridlines', ps.showGridlines);
      setChk('print-headings', ps.showHeadings);
      setChk('print-black-white', ps.blackAndWhite);

      const hPreset = classifyDesktopHfPreset(ps.headerTemplate);
      setVal('print-header-preset', hPreset);
      setVal('print-header-custom', ps.headerTemplate || '');

      const fPreset = classifyDesktopHfPreset(ps.footerTemplate);
      setVal('print-footer-preset', fPreset);
      setVal('print-footer-custom', ps.footerTemplate || '');
    } else {
      activeCustomPaperMm = null;
      setVal('print-header-preset', 'none');
      setVal('print-header-custom', '');
      setVal('print-footer-preset', 'none');
      setVal('print-footer-custom', '');
    }
    syncDesktopConditionalPrintFields();
  }

  function readDesktopMarginsMm() {
    const mPreset = document.getElementById('print-margins-preset')?.value || 'normal';
    if (mPreset === 'narrow' || mPreset === 'wide' || mPreset === 'normal') {
      return DESKTOP_MARGIN_PRESETS_MM[mPreset];
    }
    const readMm = (id, fb) => {
      const v = Number(document.getElementById(id)?.value);
      return Number.isFinite(v) ? Math.max(0, Math.min(120, v)) : fb;
    };
    const prevMargins = el?.controller?.printSetup?.marginsMm;
    const prevHeader = Number(prevMargins?.header);
    const prevFooter = Number(prevMargins?.footer);
    return {
      top: readMm('print-margin-top', 19.05),
      right: readMm('print-margin-right', 17.78),
      bottom: readMm('print-margin-bottom', 19.05),
      left: readMm('print-margin-left', 17.78),
      header: Number.isFinite(prevHeader) && prevHeader >= 0 ? prevHeader : 7.62,
      footer: Number.isFinite(prevFooter) && prevFooter >= 0 ? prevFooter : 7.62,
    };
  }

  function readPrintSetupControls() {
    const paperSize = document.getElementById('print-paper-size')?.value || 'A4';
    const orientation = document.getElementById('print-orientation')?.value || 'portrait';
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const scaleRaw = Number(document.getElementById('print-scale-percent')?.value || 100);
    const scalePercent = Number.isFinite(scaleRaw) ? Math.max(10, Math.min(400, Math.round(scaleRaw))) : 100;
    const fitWideRaw = Number(document.getElementById('print-fit-wide')?.value ?? 1);
    const fitToWidth = Number.isFinite(fitWideRaw) ? Math.max(0, Math.min(999, Math.trunc(fitWideRaw))) : 1;
    const fitTallRaw = Number(document.getElementById('print-fit-tall')?.value ?? 0);
    const fitToHeight = Number.isFinite(fitTallRaw) ? Math.max(0, Math.min(999, Math.trunc(fitTallRaw))) : 0;
    const marginsMm = readDesktopMarginsMm();

    const centerHorizontally = Boolean(document.getElementById('print-center-horiz')?.checked);
    const centerVertically = Boolean(document.getElementById('print-center-vert')?.checked);
    const repeatRowsRaw = Number(document.getElementById('print-repeat-rows')?.value || 0);
    const repeatHeaderRows = Number.isFinite(repeatRowsRaw) ? Math.max(0, Math.min(50, Math.trunc(repeatRowsRaw))) : 0;
    const repeatColsRaw = Number(document.getElementById('print-repeat-cols')?.value || 0);
    const repeatHeaderCols = Number.isFinite(repeatColsRaw) ? Math.max(0, Math.min(26, Math.trunc(repeatColsRaw))) : 0;
    const pageOrder = document.getElementById('print-page-order')?.value || 'down-then-over';
    const showGridlines = Boolean(document.getElementById('print-gridlines')?.checked);
    const showHeadings = Boolean(document.getElementById('print-headings')?.checked);
    const blackAndWhite = Boolean(document.getElementById('print-black-white')?.checked);
    const headerTemplate = resolveDesktopHfTemplate('print-header-preset', 'print-header-custom');
    const footerTemplate = resolveDesktopHfTemplate('print-footer-preset', 'print-footer-custom');
    const customDims =
      paperSize === 'Custom' && Array.isArray(activeCustomPaperMm)
        ? {
            customPaperMm: activeCustomPaperMm,
            customPaperWidthMm: activeCustomPaperMm[0],
            customPaperHeightMm: activeCustomPaperMm[1],
            customWidthMm: activeCustomPaperMm[0],
            customHeightMm: activeCustomPaperMm[1],
          }
        : {};

    return {
      paperSize,
      ...customDims,
      orientation,
      fitMode,
      scalePercent,
      fitToWidth,
      fitToHeight,
      marginsMm,
      centerHorizontally,
      centerVertically,
      pageOrder,
      repeatHeaderRows,
      repeatHeaderCols,
      showGridlines,
      showHeadings,
      blackAndWhite,
      locale: currentLocale,
      headerTemplate,
      footerTemplate,
    };
  }

  function readDesktopPrintOverride() {
    const scope = document.getElementById('print-scope')?.value || 'active-sheet';
    const ignorePrintArea = Boolean(document.getElementById('print-ignore-area')?.checked);
    const selRange = scope === 'selection' ? currentDesktopSelectionRange() : null;
    return {
      scope,
      ...(selRange ? { selectionRange: selRange } : {}),
      ignorePrintArea,
      locale: currentLocale,
    };
  }

  function marginsDifferMm(a, b) {
    if (!a || !b) return true;
    const diff = (x, y) => Math.abs(Number(x) - Number(y)) > 0.06;
    return (
      diff(a.top, b.top) ||
      diff(a.right, b.right) ||
      diff(a.bottom, b.bottom) ||
      diff(a.left, b.left)
    );
  }

  function persistPrintControlsToSheetSetup(setup) {
    if (typeof el?.controller?.updatePrintSetup !== 'function') return;
    const prev = el.controller.printSetup;
    const patch = {};
    if (setup.paperSize !== prev?.paperSize) {
      patch.paperSize = setup.paperSize;
      if (setup.paperSize === 'Custom' && Array.isArray(setup.customPaperMm)) {
        patch.customPaperWidthMm = setup.customPaperMm[0];
        patch.customPaperHeightMm = setup.customPaperMm[1];
        patch.customWidthMm = setup.customPaperMm[0];
        patch.customHeightMm = setup.customPaperMm[1];
      }
    }
    if (setup.orientation !== prev?.orientation) patch.orientation = setup.orientation;
    if (setup.fitMode !== prev?.fitMode) patch.fitMode = setup.fitMode;
    if (setup.scalePercent !== prev?.scalePercent) patch.scalePercent = setup.scalePercent;
    if (setup.fitToWidth !== prev?.fitToWidth) patch.fitToWidth = setup.fitToWidth;
    if (setup.fitToHeight !== prev?.fitToHeight) patch.fitToHeight = setup.fitToHeight;
    if (marginsDifferMm(setup.marginsMm, prev?.marginsMm)) {
      patch.marginsMm = setup.marginsMm;
    }
    if (setup.centerHorizontally !== Boolean(prev?.centerHorizontally)) {
      patch.centerHorizontally = setup.centerHorizontally;
    }
    if (setup.centerVertically !== Boolean(prev?.centerVertically)) {
      patch.centerVertically = setup.centerVertically;
    }
    if (setup.pageOrder !== prev?.pageOrder) patch.pageOrder = setup.pageOrder;
    if (setup.repeatHeaderRows !== (prev?.repeatHeaderRows ?? 0)) {
      patch.repeatHeaderRows = setup.repeatHeaderRows;
    }
    if (setup.repeatHeaderCols !== (prev?.repeatHeaderCols ?? 0)) {
      patch.repeatHeaderCols = setup.repeatHeaderCols;
    }
    if (setup.showGridlines !== Boolean(prev?.showGridlines)) {
      patch.showGridlines = setup.showGridlines;
    }
    if (setup.showHeadings !== Boolean(prev?.showHeadings)) {
      patch.showHeadings = setup.showHeadings;
    }
    if (setup.blackAndWhite !== Boolean(prev?.blackAndWhite)) {
      patch.blackAndWhite = setup.blackAndWhite;
    }
    if (setup.headerTemplate !== (prev?.headerTemplate ?? '')) {
      patch.headerTemplate = setup.headerTemplate;
    }
    if (setup.footerTemplate !== (prev?.footerTemplate ?? '')) {
      patch.footerTemplate = setup.footerTemplate;
    }
    if (Object.keys(patch).length > 0) {
      el.controller.updatePrintSetup(patch);
    }
  }

  function updateDesktopPaperCardAspect(paperWidthMm, paperHeightMm) {
    const stage = document.getElementById('rs-print-paper-stage');
    const card = document.getElementById('rs-print-paper-card');
    if (!stage || !card || typeof stage.getBoundingClientRect !== 'function') return;
    const rect = stage.getBoundingClientRect();
    if (!rect || !rect.width || !rect.height) return;
    const pw = Math.max(40, Number(paperWidthMm) || 210);
    const ph = Math.max(40, Number(paperHeightMm) || 297);
    const availW = Math.max(220, rect.width - 12);
    const availH = Math.max(220, rect.height - 12);
    const ratio = pw / ph;
    let w = availW;
    let h = w / ratio;
    if (h > availH) {
      h = availH;
      w = h * ratio;
    }
    if (card.style) {
      card.style.width = `${Math.round(w)}px`;
      card.style.height = `${Math.round(h)}px`;
    }
    if (printPreviewFrame?.style) {
      const pagePxW = pw * (96 / 25.4);
      const pagePxH = ph * (96 / 25.4);
      printPreviewFrame.style.width = `${pagePxW.toFixed(1)}px`;
      printPreviewFrame.style.height = `${pagePxH.toFixed(1)}px`;
      printPreviewFrame.style.transformOrigin = '0 0';
      printPreviewFrame.style.transform = `scale(${(w / pagePxW).toFixed(4)})`;
    }
  }

  function renderCurrentPrintHtml() {
    const setup = readPrintSetupControls();
    const override = readDesktopPrintOverride();
    const activeTab = tabs.find((t) => t.tabId === selectedTabId);
    const title = activeTab?.title || 'RSpreadsheet';

    const pagesMode = document.getElementById('print-pages-mode')?.value || 'all';
    let startPage = 1;
    let endPage = 0;
    if (pagesMode === 'range') {
      const f = Number(document.getElementById('print-page-from')?.value || 1);
      const t = Number(document.getElementById('print-page-to')?.value || printTotalPages);
      startPage = Math.max(1, Math.min(printTotalPages, Number.isFinite(f) ? Math.trunc(f) : 1));
      endPage = Math.max(
        startPage,
        Math.min(printTotalPages, Number.isFinite(t) ? Math.trunc(t) : printTotalPages),
      );
    }

    const html =
      typeof el?.controller?.renderPrintPagesHtml === 'function'
        ? el.controller.renderPrintPagesHtml(startPage, endPage, title, override)
        : el.controller.generatePrintHtml(title, { ...setup, ...override });

    return {
      setup,
      html,
    };
  }

  function refreshPrintPreviewIframe(options = {}) {
    if (!printPreviewFrame) return;
    syncDesktopConditionalPrintFields();
    const setup = readPrintSetupControls();
    if (options.persistToSheet) {
      persistPrintControlsToSheetSetup(setup);
    }
    const override = readDesktopPrintOverride();
    const activeTab = tabs.find((t) => t.tabId === selectedTabId);
    const title = activeTab?.title || 'RSpreadsheet';

    if (typeof el?.controller?.computePrintPlan === 'function') {
      const plan = el.controller.computePrintPlan(override);
      printTotalPages = Math.max(1, Math.trunc(plan.totalPages || 1));
      updateDesktopPaperCardAspect(plan.paperWidthMm, plan.paperHeightMm);
    } else {
      printTotalPages = 1;
    }

    if (printCurrentPage > printTotalPages) printCurrentPage = printTotalPages;
    if (printCurrentPage < 1) printCurrentPage = 1;

    setSelectOptionText('print-pages-mode', 'all', l10n().printPagesAll(printTotalPages));
    const toInput = document.getElementById('print-page-to');
    const fromInput = document.getElementById('print-page-from');
    if (fromInput) fromInput.max = String(printTotalPages);
    if (toInput) {
      toInput.max = String(printTotalPages);
      if (options.resetRangeEnd || (document.getElementById('print-pages-mode')?.value || 'all') === 'all') {
        toInput.value = String(printTotalPages);
      } else if (Number(toInput.value) > printTotalPages) {
        toInput.value = String(printTotalPages);
      }
    }

    const warnEl = document.getElementById('print-large-doc-warn');
    if (warnEl) {
      if (printTotalPages > 100) {
        warnEl.hidden = false;
        warnEl.textContent = l10n().printLargeDocWarn(printTotalPages);
      } else {
        warnEl.hidden = true;
      }
    }

    setElementText('print-page-indicator', l10n().pageIndicator(printCurrentPage, printTotalPages));
    const setDis = (id, dis) => {
      const btn = document.getElementById(id);
      if (btn) btn.disabled = dis;
    };
    setDis('btn-print-first', printCurrentPage <= 1);
    setDis('btn-print-prev', printCurrentPage <= 1);
    setDis('btn-print-next', printCurrentPage >= printTotalPages);
    setDis('btn-print-last', printCurrentPage >= printTotalPages);

    printPreviewFrame.srcdoc =
      typeof el?.controller?.renderPrintPagesHtml === 'function'
        ? el.controller.renderPrintPagesHtml(printCurrentPage, printCurrentPage, title, override)
        : el.controller.generatePrintHtml(title, { ...setup, ...override });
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
    focusMountedSpreadsheetGrid();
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
    if (!printDialog || selectedTabId === null || mountedTabId !== selectedTabId || isTabHydrating()) {
      return;
    }
    if (!tryCommitMountedGridEdit()) {
      return;
    }
    if (startScreenOverlayOpen) {
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
    }
    printCurrentPage = 1;
    populatePrintControlsFromSheetSetup();
    if (!printDialog.open) {
      printDialog.showModal();
    }
    refreshPrintPreviewIframe({ resetRangeEnd: true });
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => {
        if (typeof el?.controller?.computePrintPlan === 'function') {
          const plan = el.controller.computePrintPlan(readDesktopPrintOverride());
          updateDesktopPaperCardAspect(plan.paperWidthMm, plan.paperHeightMm);
        }
      });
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
        tabId: selectedTabId,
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

  async function disconnectLocalCollabClient() {
    if (detachCollabFn) {
      const detach = detachCollabFn;
      detachCollabFn = null;
      tryDesktopProbe(() => detach());
    }
    if (activeCollabClient) {
      const client = activeCollabClient;
      activeCollabClient = null;
      await tryAsyncBestEffort(() => client.disconnect());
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
    el?.setHostLanState?.({ active: isActive, peers: status?.activePeers ?? 0 });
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
    const sharedTabId = selectedTabId;
    if (sharedTabId === null || mountedTabId !== sharedTabId || !getBackendForTab(sharedTabId)) {
      return;
    }
    if (!tryCommitMountedGridEdit()) return;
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
          selectedTabId !== sharedTabId ||
          mountedTabId !== sharedTabId
        ) {
          return;
        }
        if (decision === 'save-as') {
          const savedAs = await handleSave(true, sharedTabId);
          if (
            !savedAs ||
            selectedTabId !== sharedTabId ||
            mountedTabId !== sharedTabId
          ) {
            return;
          }
        } else {
          // User acknowledged overwriting original .xlsx during LAN autosave / stop flush
          el.clearUnsupportedContent?.();
          tabUnsupportedReports.delete(sharedTabId);
        }
      }

      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }

      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: sharedTabId, abort: true });
      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }
      const snapshotSeq = nextTabSnapshotSeq(sharedTabId);
      const payloadParams = await exportRpcWorkbookPayloadParams(sharedTabId, snapshotSeq);
      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }
      const lanParams = {
        tabId: sharedTabId,
        ...payloadParams,
        snapshotSeq,
      };
      const status = await callHostRpc('lan.start', lanParams);
      clearTabStagedOps(sharedTabId);
      getBackendForTab(sharedTabId)?.resetRecoveryJournal?.();
      resetTabJournalHistory(sharedTabId);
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
      const prevLanTabId = lanSharedSession?.tabId ?? null;
      lanSharedSession = null;
      await disconnectLocalCollabClient();
      const res = await callHostRpc('lan.stop', {});
      syncTabStateFromResult(res);
      if (
        typeof prevLanTabId === 'number' &&
        prevLanTabId !== selectedTabId &&
        tabSessions.has(prevLanTabId)
      ) {
        // LAN session stopped while viewing another tab: drop the background tab's pre-stop
        // session so clicking back hydrates the final colleague-merged `.xlsx` cleanly.
        disposeTabSession(prevLanTabId);
      }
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
        case 'desktop-focus-tab':
          if (Array.isArray(msg.payload?.recentFiles)) {
            recentFiles = msg.payload.recentFiles;
            renderRecentFilesList();
          }
          startScreenOverlayOpen = false;
          syncWorkspaceChromeState();
          void switchToTab(msg.payload?.tabId);
          break;
        case 'desktop-tabs-changed':
          syncTabStateFromResult(msg.payload);
          break;
        case 'desktop-tab-bytes': {
          const fromAsyncOpen = msg.payload?.fromAsyncOpen === true;
          const incomingTabId = msg.payload?.tabId;
          if (!msg.payload?.xlsxBase64 || isStaleHostTabDelivery(incomingTabId)) {
            if (fromAsyncOpen) releaseHostLoadingIndicator(false);
            break;
          }
          void loadWorkbookBytesIntoGrid(
            base64ToUint8(msg.payload.xlsxBase64),
            incomingTabId,
            msg.payload.journalOps,
          )
            .catch((err) => {
              presentDesktopError(err, l10n().errOpenFile);
            })
            .finally(() => {
              if (fromAsyncOpen) releaseHostLoadingIndicator(false);
            });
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
      const tabId = typeof meta?.tabId === 'number' ? meta.tabId : selectedTabId;
      const fromAsyncOpen = meta?.fromAsyncOpen === true;
      const journalOps = Array.isArray(meta?.journalOps) ? meta.journalOps : null;
      let sharedBuf = ev.getBuffer();
      const len =
        typeof meta?.byteLength === 'number' && meta.byteLength >= 0
          ? Math.min(meta.byteLength, sharedBuf.byteLength)
          : sharedBuf.byteLength;

      let released = false;
      const releaseOnce = () => {
        if (released) return;
        released = true;
        const bufToRelease = sharedBuf;
        sharedBuf = null;
        if (bufToRelease) {
          tryDesktopProbe(() => webview.releaseBuffer(bufToRelease));
        }
        if (transferId && isNativeDesktopHost) {
          void callHostRpc('file.ackSharedBuffer', { transferId }).catch(() => {});
        }
      };

      if (len > 0 && typeof tabId === 'number') await waitForTabAnnouncement(tabId);
      if (len <= 0 || isStaleHostTabDelivery(tabId)) {
        releaseOnce();
        if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        return;
      }

      if (typeof el.loadSharedBufferChunks === 'function') {
        try {
          const bufToPass = sharedBuf;
          await loadSharedBufferIntoGrid(bufToPass, len, releaseOnce, tabId, journalOps);
        } catch (err) {
          releaseOnce();
          presentDesktopError(err, l10n().errSharedBuf);
        } finally {
          releaseOnce();
          if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        }
        return;
      }

      let copied = null;
      try {
        copied = new Uint8Array(len);
        copied.set(new Uint8Array(sharedBuf, 0, len));
      } finally {
        releaseOnce();
      }

      if (copied && copied.byteLength > 0) {
        try {
          await loadWorkbookBytesIntoGrid(copied, tabId, journalOps);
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
  document.getElementById('btn-start-open-other')?.addEventListener('click', () => void handleOpenDialog());

  function openDonateDialog() {
    if (!donateDialog || dialogInFlight) return;
    if (!donateDialog.open) {
      donateDialog.showModal?.();
    }
  }

  startDonateBtn?.addEventListener('click', () => openDonateDialog());
  donateDialog?.addEventListener('click', (ev) => {
    if (ev.target === donateDialog) {
      donateDialog.close?.();
    }
  });
  templateTriggerBtn?.addEventListener('click', () => {
    if (dialogInFlight) return;
    if (tabs.length === 0 || selectedTabId === null) {
      document.getElementById('rs-template-card-blank')?.focus?.();
      return;
    }
    startScreenOverlayOpen = !startScreenOverlayOpen;
    syncWorkspaceChromeState();
    if (startScreenOverlayOpen) {
      document.getElementById('rs-template-card-blank')?.focus?.();
    } else {
      focusMountedSpreadsheetGrid();
    }
  });
  startBackBtn?.addEventListener('click', () => {
    if (tabs.length > 0 && selectedTabId !== null) {
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
      focusMountedSpreadsheetGrid();
    }
  });
  templateGridEl?.addEventListener('keydown', (ev) => {
    const cards = Array.from(templateGridEl.querySelectorAll?.('.rs-template-card') || []);
    if (cards.length === 0) return;
    const curIdx = cards.indexOf(document.activeElement);
    if (curIdx < 0) return;
    const firstTop = cards[0]?.getBoundingClientRect?.()?.top ?? 0;
    let cols = 0;
    for (const c of cards) {
      const top = c.getBoundingClientRect?.()?.top ?? 0;
      if (Math.abs(top - firstTop) <= 4) cols += 1;
      else break;
    }
    const stepCols = Math.max(1, cols);
    let nextIdx = curIdx;
    if (ev.key === 'ArrowRight') nextIdx = Math.min(cards.length - 1, curIdx + 1);
    else if (ev.key === 'ArrowLeft') nextIdx = Math.max(0, curIdx - 1);
    else if (ev.key === 'ArrowDown') nextIdx = Math.min(cards.length - 1, curIdx + stepCols);
    else if (ev.key === 'ArrowUp') nextIdx = Math.max(0, curIdx - stepCols);
    else if (ev.key === 'Home') nextIdx = 0;
    else if (ev.key === 'End') nextIdx = cards.length - 1;
    else return;
    ev.preventDefault();
    cards[nextIdx]?.focus?.();
  });
  document.getElementById('btn-save-file')?.addEventListener('click', () => void handleSave(false));
  document.getElementById('btn-save-as')?.addEventListener('click', () => void handleSave(true));
  document.getElementById('btn-print-pdf')?.addEventListener('click', () => openPrintDialog());
  document.getElementById('btn-share-lan')?.addEventListener('click', () => lanDialog?.showModal());
  document.getElementById('btn-toggle-theme')?.addEventListener('click', (ev) => {
    applyTheme(currentTheme === 'dark' ? 'light' : 'dark', true);
    ev?.currentTarget?.blur?.();
    focusMountedSpreadsheetGrid();
  });
  localeSelectEl?.addEventListener('change', (ev) => {
    const next = ev?.target?.value;
    if (next) applyLocale(next, true);
    localeSelectEl?.blur?.();
    focusMountedSpreadsheetGrid();
  });
  el?.addEventListener?.('rs-locale-change', (ev) => {
    const next = ev?.detail?.locale;
    if (next && normalizeDesktopLocale(next) !== currentLocale) {
      applyLocale(next, true, true);
    }
  });

  for (const modalEl of [
    lanDialog,
    printDialog,
    saveWarningDialog,
    confirmDialog,
    donateDialog,
    document.getElementById('rs-join-lan-dialog'),
  ]) {
    modalEl?.addEventListener?.('close', () => {
      queueMicrotask(() => {
        focusMountedSpreadsheetGrid();
      });
    });
  }

  document.getElementById('btn-confirm-accept')?.addEventListener('click', () => settleCloseConfirm?.(true));
  for (const id of ['btn-confirm-cancel', 'btn-confirm-close']) {
    document.getElementById(id)?.addEventListener('click', () => settleCloseConfirm?.(false));
  }
  // Chromium skips `cancel` and only fires `close` when Esc is pressed before any other input in the page.
  // The event is queued, so the dialog can already be open again for the next question.
  confirmDialog?.addEventListener('close', () => {
    if (!confirmDialog.open) settleCloseConfirm?.(false);
  });

  document.getElementById('btn-lan-start')?.addEventListener('click', () => void handleLanStart());
  document.getElementById('btn-lan-stop')?.addEventListener('click', () => void handleLanStop());

  async function copyTextToClipboard(text) {
    const wroteNative = await tryAsyncBestEffort(async () => {
      if (typeof navigator === 'undefined' || typeof navigator.clipboard?.writeText !== 'function') {
        throw new Error('Clipboard API unavailable');
      }
      await navigator.clipboard.writeText(text);
    });
    if (wroteNative) return true;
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
  document.getElementById('btn-copy-donate-holder')?.addEventListener('click', () => {
    void (async () => {
      const ok = await copyTextToClipboard('NGUYEN DUC QUI');
      showToast(
        ok ? l10n().copiedAccountHolder : l10n().errCopyClipboard,
        ok ? 'success' : 'error',
        ok ? 2200 : 4000,
      );
    })();
  });
  document.getElementById('btn-copy-donate-account')?.addEventListener('click', () => {
    void (async () => {
      const ok = await copyTextToClipboard('106875866606');
      showToast(
        ok ? l10n().copiedAccountNumber : l10n().errCopyClipboard,
        ok ? 'success' : 'error',
        ok ? 2200 : 4000,
      );
    })();
  });

  for (const id of [
    'print-paper-size',
    'print-orientation',
    'print-fit-mode',
    'print-scale-percent',
    'print-fit-wide',
    'print-fit-tall',
    'print-margins-preset',
    'print-margin-top',
    'print-margin-right',
    'print-margin-bottom',
    'print-margin-left',
    'print-center-horiz',
    'print-center-vert',
    'print-repeat-rows',
    'print-repeat-cols',
    'print-page-order',
    'print-gridlines',
    'print-headings',
    'print-black-white',
    'print-header-preset',
    'print-header-custom',
    'print-footer-preset',
    'print-footer-custom',
  ]) {
    document.getElementById(id)?.addEventListener('change', () => {
      if (id === 'print-margins-preset') {
        const p = document.getElementById('print-margins-preset')?.value;
        if (p === 'normal' || p === 'narrow' || p === 'wide') {
          const m = DESKTOP_MARGIN_PRESETS_MM[p];
          const setV = (mid, val) => {
            const inp = document.getElementById(mid);
            if (inp) inp.value = String(Number(val.toFixed(1)));
          };
          setV('print-margin-top', m.top);
          setV('print-margin-right', m.right);
          setV('print-margin-bottom', m.bottom);
          setV('print-margin-left', m.left);
        }
      }
      refreshPrintPreviewIframe({ persistToSheet: true });
    });
  }
  for (const id of ['print-scope', 'print-ignore-area']) {
    document.getElementById(id)?.addEventListener('change', () => {
      printCurrentPage = 1;
      refreshPrintPreviewIframe({ resetRangeEnd: true });
    });
  }
  document.getElementById('print-pages-mode')?.addEventListener('change', () => {
    syncDesktopConditionalPrintFields();
    if (document.getElementById('print-pages-mode')?.value === 'range') {
      printCurrentPage = Math.max(1, Number(document.getElementById('print-page-from')?.value || 1));
      refreshPrintPreviewIframe();
    }
  });
  document.getElementById('print-page-from')?.addEventListener('change', () => {
    const fEl = document.getElementById('print-page-from');
    const tEl = document.getElementById('print-page-to');
    const f = Math.max(1, Math.min(printTotalPages, Math.trunc(Number(fEl?.value || 1))));
    if (fEl) fEl.value = String(f);
    if (tEl && Number(tEl.value) < f) tEl.value = String(f);
    printCurrentPage = f;
    refreshPrintPreviewIframe();
  });
  document.getElementById('print-page-to')?.addEventListener('change', () => {
    const f = Math.max(1, Number(document.getElementById('print-page-from')?.value || 1));
    const tEl = document.getElementById('print-page-to');
    const t = Math.max(f, Math.min(printTotalPages, Math.trunc(Number(tEl?.value || printTotalPages))));
    if (tEl) tEl.value = String(t);
  });
  document.getElementById('btn-print-first')?.addEventListener('click', () => {
    printCurrentPage = 1;
    refreshPrintPreviewIframe();
  });
  document.getElementById('btn-print-prev')?.addEventListener('click', () => {
    printCurrentPage = Math.max(1, printCurrentPage - 1);
    refreshPrintPreviewIframe();
  });
  document.getElementById('btn-print-next')?.addEventListener('click', () => {
    printCurrentPage = Math.min(printTotalPages, printCurrentPage + 1);
    refreshPrintPreviewIframe();
  });
  document.getElementById('btn-print-last')?.addEventListener('click', () => {
    printCurrentPage = printTotalPages;
    refreshPrintPreviewIframe();
  });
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

  let recoveryActionBusy = false;

  document.getElementById('btn-recovery-restore')?.addEventListener('click', async () => {
    if (recoveryActionBusy) return;
    const first = recoverableSessions[0];
    if (!first) return;
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    recoveryActionBusy = true;
    try {
      const res = await callHostRpc(
        'recovery.restore',
        isConflict ? { tabId: first.tabId, restoreAsNew: true } : { tabId: first.tabId },
      );
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          res.journalOps,
        );
      }
      recoverableSessions = recoverableSessions.filter((s) => s.tabId !== first.tabId);
      updateRecoveryBanner();
      showToast(
        isConflict
          ? l10n().conflictRestoredToast(first.title)
          : l10n().restoredToast(first.title),
        'success',
      );
      focusMountedSpreadsheetGrid();
    } catch (err) {
      presentDesktopError(err, l10n().errRestore);
    } finally {
      recoveryActionBusy = false;
    }
  });

  document.getElementById('btn-recovery-discard')?.addEventListener('click', async () => {
    if (recoveryActionBusy) return;
    const first = recoverableSessions[0];
    if (!first) return;
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    recoveryActionBusy = true;
    try {
      await tryAsyncBestEffort(() => callHostRpc('recovery.discard', { tabId: first.tabId }));
      recoverableSessions = recoverableSessions.filter((s) => s.tabId !== first.tabId);
      updateRecoveryBanner();
      if (isConflict && !first.sourceMissingOnDisk && first.originalPath) {
        await handleOpenRecentFile(first.originalPath);
      } else {
        focusMountedSpreadsheetGrid();
      }
    } finally {
      recoveryActionBusy = false;
    }
  });

  function updateRecoveryBanner() {
    if (!recoveryBanner || !recoverySummary) return;
    if (recoverableSessions.length === 0) {
      recoveryBanner.hidden = true;
      return;
    }
    const m = l10n();
    const first = recoverableSessions[0];
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    const recoveryStrong = recoveryBanner.querySelector?.('strong');
    if (recoveryStrong) {
      recoveryStrong.textContent = isConflict ? m.recoveryConflictTitle : m.recoveryTitle;
    }
    if (recoveryBanner.dataset) {
      recoveryBanner.dataset.conflict = isConflict ? 'true' : 'false';
    }
    if (isConflict) {
      recoverySummary.textContent = m.recoveryConflictSummary(
        first.title,
        Boolean(first.sourceMissingOnDisk),
      );
      setElementText('btn-recovery-restore', m.recoveryConflictRestore);
      setElementText(
        'btn-recovery-discard',
        first.sourceMissingOnDisk || !first.originalPath
          ? m.recoveryConflictDiscardMissing
          : m.recoveryConflictDiscardOpen,
      );
    } else {
      recoverySummary.textContent = m.recoverySummary(first.title, recoverableSessions.length);
      setElementText('btn-recovery-restore', m.recoveryRestore);
      setElementText('btn-recovery-discard', m.recoveryDiscard);
    }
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
        await loadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          res.journalOps,
        );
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

  // Intercept cancelable `rs-print-request` and `rs-host-action` from `<r-spreadsheet>` Tier 2 Ribbon
  // so Desktop routes File / Save / Print / LAN actions directly into native Rust IPC with 0 duplicate buttons.
  el.addEventListener('rs-print-request', (ev) => {
    ev.preventDefault();
    openPrintDialog();
  });

  el.addEventListener('rs-host-action', (ev) => {
    const action = ev?.detail?.action;
    if (!action) return;
    ev.preventDefault?.();
    if (isAnyModalDialogOpen()) return;
    if (action === 'new-workbook') {
      void handleNewTab();
    } else if (action === 'open-templates') {
      startScreenOverlayOpen = true;
      syncWorkspaceChromeState();
      document.getElementById('rs-template-card-blank')?.focus?.();
    } else if (action === 'open-file') {
      void handleOpenDialog();
    } else if (action === 'save-file') {
      if (selectedTabId !== null) void handleSave(false);
    } else if (action === 'save-as') {
      if (selectedTabId !== null) void handleSave(true);
    } else if (action === 'print') {
      if (selectedTabId !== null) openPrintDialog();
    } else if (action === 'share-lan') {
      if (selectedTabId !== null) lanDialog?.showModal();
    } else if (action === 'about-donate') {
      openDonateDialog();
    }
  });

  // Global Desktop Keyboard Accelerators (Ctrl+O, Ctrl+S, Ctrl+Shift+S, Ctrl+N, Ctrl+P, Ctrl+W, Ctrl+Tab, Esc)
  window.addEventListener('keydown', (ev) => {
    if (
      ev.key === 'Escape' &&
      !isAnyModalDialogOpen() &&
      startScreenOverlayOpen &&
      tabs.length > 0 &&
      selectedTabId !== null &&
      !document.documentElement.classList.contains('rs-print-mode')
    ) {
      ev.preventDefault();
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
      focusMountedSpreadsheetGrid();
      return;
    }
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (!ctrl) return;
    const key = ev.key.toLowerCase();
    if (isAnyModalDialogOpen()) {
      // Suppress global Desktop & Chromium browser accelerators while a modal <dialog> is open,
      // while leaving standard text-input clipboard/selection shortcuts (Ctrl+A/C/V/X/Z) intact.
      if (
        key === 'o' ||
        key === 's' ||
        key === 'n' ||
        key === 'p' ||
        key === 'w' ||
        ev.key === 'Tab'
      ) {
        ev.preventDefault();
      }
      return;
    }

    if (key === 'o' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleOpenDialog();
    } else if (key === 's' && isNativeDesktopHost && selectedTabId !== null && !startScreenOverlayOpen) {
      ev.preventDefault();
      void handleSave(ev.shiftKey);
    } else if (key === 'n' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleNewTab();
    } else if (key === 'p' && selectedTabId !== null && !startScreenOverlayOpen) {
      ev.preventDefault();
      if (!printDialog?.open) {
        openPrintDialog();
      }
    } else if (key === 'w' && isNativeDesktopHost && selectedTabId !== null) {
      ev.preventDefault();
      void closeTab(selectedTabId);
    } else if (ev.key === 'Tab' && isNativeDesktopHost && tabs.length > 1) {
      ev.preventDefault();
      const idx = tabs.findIndex((t) => t.tabId === selectedTabId);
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
    if (typeof envInfo.version === 'string' && envInfo.version.trim().length > 0) {
      setElementText('rs-about-version', `v${envInfo.version.trim()}`);
    }
    if (
      donateQrBox &&
      typeof envInfo.donateVietQrSvg === 'string' &&
      envInfo.donateVietQrSvg.startsWith('<svg')
    ) {
      donateQrBox.innerHTML = envInfo.donateVietQrSvg;
    }
    const hostLocale =
      typeof envInfo.systemLocale === 'string' && envInfo.systemLocale.trim().length > 0
        ? envInfo.systemLocale
        : typeof envInfo.locale === 'string' && envInfo.locale.trim().length > 0
          ? envInfo.locale
          : null;
    if (!hasExplicitInitialLocale && hostLocale) {
      applyLocale(hostLocale, false, false);
    } else if (hasExplicitInitialLocale) {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    } else if (typeof envInfo.locale === 'string' && envInfo.locale.trim().length > 0) {
      applyLocale(envInfo.locale, false, false);
    } else {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    }
    applyTheme(envInfo.theme || 'light', false);
    syncTabStateFromResult(envInfo, false, true);
    desiredSelectedTabId = selectedTabId;
    if (tabs.length > 0 && typeof selectedTabId === 'number' && !tabSessions.has(selectedTabId)) {
      const initWasmBackend = await createDesktopWasmBackend(currentLocale);
      if (initWasmBackend) {
        el.backend = initWasmBackend;
        registerTabSession(selectedTabId, initWasmBackend, null);
        mountedTabId = selectedTabId;
        const startsDirty = Boolean(tabs.find((t) => t.tabId === selectedTabId)?.dirty);
        tabEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(selectedTabId, 0);
        tabFlushedRecoveryEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        const initVer = currentContentVersion(selectedTabId);
        if (initVer !== null) {
          tabSavedContentVersion.set(selectedTabId, initVer);
        }
        tabViewFlagsSnapshot.set(selectedTabId, snapshotActiveViewFlags(selectedTabId));
      } else if (el?.backend && el.backend.kind !== 'standalone-light') {
        mountedTabId = selectedTabId;
        const startsDirty = Boolean(tabs.find((t) => t.tabId === selectedTabId)?.dirty);
        tabEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(selectedTabId, 0);
        tabFlushedRecoveryEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        const initVer = currentContentVersion(selectedTabId);
        if (initVer !== null) {
          tabSavedContentVersion.set(selectedTabId, initVer);
        }
        tabViewFlagsSnapshot.set(selectedTabId, snapshotActiveViewFlags(selectedTabId));
      }
      syncGridHydrationLock();
    }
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
    el?.removeAttribute?.('host-actions');
    if (el) el.hostFileMenuItems = [];
    for (const id of [
      'btn-template-gallery',
      'btn-new-tab',
      'btn-open-file',
      'btn-save-file',
      'btn-save-as',
      'btn-share-lan',
      'btn-start-donate',
    ]) {
      const btn = document.getElementById(id);
      if (btn) btn.hidden = true;
    }
    const colleagueWasmBackend = await createDesktopWasmBackend(currentLocale);
    if (colleagueWasmBackend) {
      el.backend = colleagueWasmBackend;
      registerTabSession(1, colleagueWasmBackend, null);
    }
    tabs = [{ tabId: 1, title: l10n().lanRoomTitle(roomId), formatBadge: 'LAN', dirty: false }];
    selectedTabId = 1;
    mountedTabId = 1;
    syncGridHydrationLock();
    startScreenOverlayOpen = false;
    renderTabBar();
    syncWorkspaceChromeState();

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
  if (document.documentElement?.dataset) {
    document.documentElement.dataset.rsDesktopReady = 'true';
  }
}

bootstrap().catch((err) => {
  const toastEl = document.getElementById('rs-toast');
  if (toastEl) {
    const loc = detectInitialDesktopLocale(document.getElementById('rs-host'));
    const fallback = DESKTOP_MESSAGES[loc] || DESKTOP_MESSAGES['en-US'];
    toastEl.textContent = fallback.errBootstrap(err instanceof Error ? err.message : String(err));
    toastEl.dataset.tone = 'error';
    toastEl.hidden = false;
  }
});
