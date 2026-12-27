/**
 * `@rspreadsheet/viewer` — Industrial, concise UI strings in `vi-VN`, `en-US`, and `zh-CN`.
 * Zero leaked strings across any supported locale.
 * Licensed under MIT OR Apache-2.0.
 */

import type { ViewerErrorCode, ViewerLocale } from './types.js';

export type ResolvedViewerLocale = 'vi-VN' | 'en-US' | 'zh-CN';

export interface ViewerStrings {
  readonly copy: string;
  readonly copyShortcut: string;
  readonly find: string;
  readonly findPlaceholder: string;
  readonly matchCase: string;
  readonly prevMatch: string;
  readonly nextMatch: string;
  readonly close: string;
  readonly noMatches: string;
  readonly zoomOut: string;
  readonly zoomIn: string;
  readonly zoomReset: string;
  readonly loading: string;
  readonly copiedToast: string;
  readonly chartLabel: string;
  readonly errors: Readonly<Record<ViewerErrorCode, string>>;
}

const VI_VN: ViewerStrings = Object.freeze({
  copy: 'Sao chép',
  copyShortcut: 'Ctrl+C',
  find: 'Tìm kiếm',
  findPlaceholder: 'Tìm trong trang tính...',
  matchCase: 'Phân biệt hoa thường',
  prevMatch: 'Kết quả trước',
  nextMatch: 'Kết quả sau',
  close: 'Đóng',
  noMatches: '0/0',
  zoomOut: 'Thu nhỏ',
  zoomIn: 'Phóng to',
  zoomReset: 'Đặt lại 100%',
  loading: 'Đang tải bảng tính...',
  copiedToast: 'Đã sao chép',
  chartLabel: 'Biểu đồ',
  errors: Object.freeze({
    EMPTY_FILE: 'Tệp rỗng (0 byte). Vui lòng chọn tệp Excel hợp lệ.',
    CORRUPT_ZIP: 'Tệp bảng tính bị hỏng hoặc bị cắt cụt.',
    ENCRYPTED_FILE: 'Tệp đang được bảo vệ bằng mật khẩu. Hãy gỡ mật khẩu trước khi xem.',
    UNSUPPORTED_FORMAT: 'Định dạng tệp không được hỗ trợ. Chỉ hỗ trợ tệp Excel (.xlsx, .xls).',
    BUDGET_EXCEEDED:
      'Tệp vượt quá giới hạn dung lượng an toàn (tối đa 128 MiB tệp gốc / 1.536 MiB dữ liệu giải nén). Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.',
    WASM_LOAD_FAILED: 'Không thể khởi tạo mô-đun WebAssembly.',
    WASM_TRAPPED: 'Lỗi xử lý tệp bảng tính. Bộ máy đã được khôi phục, bạn có thể mở tệp khác.',
    FETCH_FAILED: 'Không thể tải tệp từ đường dẫn được cung cấp.',
    XLS_CONVERSION_FAILED: 'Không thể chuyển đổi tệp Excel cổ điển (.xls).',
    COPY_FAILED: 'Không thể sao chép vào bảng tạm. Hãy thử bấm Ctrl+C.',
    INVALID_SOURCE: 'Nguồn dữ liệu đầu vào không hợp lệ.',
  }),
});

const EN_US: ViewerStrings = Object.freeze({
  copy: 'Copy',
  copyShortcut: 'Ctrl+C',
  find: 'Find',
  findPlaceholder: 'Find in sheet...',
  matchCase: 'Match case',
  prevMatch: 'Previous match',
  nextMatch: 'Next match',
  close: 'Close',
  noMatches: '0/0',
  zoomOut: 'Zoom out',
  zoomIn: 'Zoom in',
  zoomReset: 'Reset 100%',
  loading: 'Loading workbook...',
  copiedToast: 'Copied',
  chartLabel: 'Chart',
  errors: Object.freeze({
    EMPTY_FILE: 'File is empty (0 bytes). Select a valid Excel file.',
    CORRUPT_ZIP: 'Spreadsheet file is corrupted or truncated.',
    ENCRYPTED_FILE: 'Workbook is password-protected. Remove encryption before viewing.',
    UNSUPPORTED_FORMAT: 'Unsupported file format. Only Excel (.xlsx, .xls) files are supported.',
    BUDGET_EXCEEDED:
      'File exceeds safe memory limits (max 128 MiB file / 1,536 MiB unpacked). Split the workbook into smaller files or remove unused sheets/rows and reopen.',
    WASM_LOAD_FAILED: 'Failed to initialize WebAssembly module.',
    WASM_TRAPPED: 'Engine fault while reading file. Engine reset; you may open another file.',
    FETCH_FAILED: 'Failed to download spreadsheet from the provided URL.',
    XLS_CONVERSION_FAILED: 'Failed to convert legacy Excel (.xls) workbook.',
    COPY_FAILED: 'Copy to clipboard failed. Try pressing Ctrl+C.',
    INVALID_SOURCE: 'Invalid workbook source.',
  }),
});

const ZH_CN: ViewerStrings = Object.freeze({
  copy: '复制',
  copyShortcut: 'Ctrl+C',
  find: '查找',
  findPlaceholder: '在工作表中查找...',
  matchCase: '区分大小写',
  prevMatch: '上一个',
  nextMatch: '下一个',
  close: '关闭',
  noMatches: '0/0',
  zoomOut: '缩小',
  zoomIn: '放大',
  zoomReset: '重置 100%',
  loading: '正在加载工作簿...',
  copiedToast: '已复制',
  chartLabel: '图表',
  errors: Object.freeze({
    EMPTY_FILE: '文件为空（0 字节），请选择有效的 Excel 文件。',
    CORRUPT_ZIP: '电子表格文件已损坏或被截断。',
    ENCRYPTED_FILE: '工作簿受密码保护，请先解除密码后再查看。',
    UNSUPPORTED_FORMAT: '不支持的文件格式，仅支持 Excel（.xlsx、.xls）文件。',
    BUDGET_EXCEEDED:
      '文件超出安全内存限制（最大 128 MiB 文件 / 1,536 MiB 解压数据）。请将工作簿拆分为较小的文件，或删除未使用的工作表/空行后重新打开。',
    WASM_LOAD_FAILED: '无法初始化 WebAssembly 模块。',
    WASM_TRAPPED: '解析工作簿时发生异常，引擎已自动重置，可继续打开其他文件。',
    FETCH_FAILED: '无法从指定地址下载工作簿文件。',
    XLS_CONVERSION_FAILED: '无法转换旧版 Excel（.xls）文件。',
    COPY_FAILED: '复制到剪贴板失败，请按 Ctrl+C 重试。',
    INVALID_SOURCE: '无效的数据源。',
  }),
});

export function resolveViewerLocale(locale?: ViewerLocale): ResolvedViewerLocale {
  const norm = (locale ?? 'vi-VN').trim().toLowerCase();
  if (norm.startsWith('zh')) return 'zh-CN';
  if (norm.startsWith('en')) return 'en-US';
  return 'vi-VN';
}

export function getViewerStrings(locale?: ViewerLocale): ViewerStrings {
  switch (resolveViewerLocale(locale)) {
    case 'zh-CN':
      return ZH_CN;
    case 'en-US':
      return EN_US;
    default:
      return VI_VN;
  }
}
