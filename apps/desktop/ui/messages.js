/** Texts of the desktop user interface: Vietnamese, English and Chinese here, the other languages in `locales/`. */

import { detectBrowserLocale, normalizeSupportedLocale, shortcutTexts } from '@rspreadsheet/core';
import { tryDesktopProbe } from './util.js';

export const DESKTOP_LOCALE_STORAGE_KEY = 'rs-desktop-locale';
const BUILTIN_DESKTOP_LOCALES = new Set(['vi-VN', 'en-US', 'zh-CN']);
const inflightDesktopLocaleLoads = new Map();

export const DESKTOP_MESSAGES = {
  'vi-VN': {
    tabsAria: 'Các bảng tính đang mở',
    newTabTitle: 'Tạo bảng tính mới (Ctrl+N)',
    newTabAria: 'Tạo bảng tính mới',
    actionsAria: 'Thao tác tệp và cộng tác',
    openTitle: 'Mở tệp .xlsx, .xls, .csv (Ctrl+O)',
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
    errLanReload:
      'Đã dừng chia sẻ LAN nhưng không nạp lại được bảng tính. Khởi động lại ứng dụng, sau đó bấm "Khôi phục ra bản mới" để lấy các thay đổi của phiên.',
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
    errLanReload:
      'LAN sharing has stopped, but the workbook could not be reloaded. Restart the app, then select "Restore as New Copy" to get the changes of the session.',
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
    errLanReload: '局域网共享已停止，但无法重新加载工作簿。请重新启动应用，然后点击“恢复为新副本”以获取会话中的更改。',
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

for (const [code, messages] of Object.entries(DESKTOP_MESSAGES)) DESKTOP_MESSAGES[code] = shortcutTexts(messages);

export async function loadDesktopLocalePack(localeCode) {
  const code = normalizeSupportedLocale(localeCode);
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
        DESKTOP_MESSAGES[code] = { ...DESKTOP_MESSAGES['en-US'], ...shortcutTexts(pack) };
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

export function detectInitialDesktopLocaleInfo(hostEl) {
  const param = tryDesktopProbe(() => {
    if (typeof URLSearchParams === 'function' && typeof window.location?.search === 'string') {
      return new URLSearchParams(window.location.search).get('locale');
    }
    return null;
  });
  if (param && param.trim().length > 0) {
    return { locale: normalizeSupportedLocale(param), explicit: true };
  }
  const saved = tryDesktopProbe(() => window.localStorage?.getItem(DESKTOP_LOCALE_STORAGE_KEY));
  if (saved && saved.trim().length > 0) {
    return { locale: normalizeSupportedLocale(saved), explicit: true };
  }
  const hostAttr = hostEl?.getAttribute?.('locale');
  if (hostAttr && hostAttr.trim().length > 0) {
    return { locale: normalizeSupportedLocale(hostAttr), explicit: true };
  }
  return { locale: detectBrowserLocale(), explicit: false };
}
