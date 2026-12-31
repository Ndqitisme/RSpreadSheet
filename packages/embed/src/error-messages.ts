/** Messages of `EditorError`, in the language of the editor. */

import { getLoadedLocalePack, type SupportedLocaleId } from '@rspreadsheet/core';
import type { EditorErrorCode } from './types.js';

interface LocalizedMessage {
  readonly vi: string;
  /** Also the key of the translation in the `features` of the other locale packs. */
  readonly en: string;
  readonly zh: string;
}

const MESSAGES: Readonly<Record<EditorErrorCode, LocalizedMessage>> = {
  EMPTY_FILE: {
    vi: 'Tệp trống, không thể mở.',
    en: 'The file is empty and cannot be opened.',
    zh: '文件为空，无法打开。',
  },
  ENCRYPTED_FILE: {
    vi: 'Tệp có mật khẩu bảo vệ hoặc đã mã hóa. Gỡ mật khẩu trước khi mở lại.',
    en: 'This file is password-protected or encrypted. Remove password protection and reopen.',
    zh: '文件受密码保护或已加密，请先取消密码保护后再打开。',
  },
  FILE_TOO_LARGE: {
    vi: 'Tệp quá lớn, vượt giới hạn tối đa 512 MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng không dùng, sau đó mở lại.',
    en: 'File is too large, exceeding the 512 MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.',
    zh: '文件过大，超出最大限制 512 MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/行后重新打开。',
  },
  BUDGET_EXCEEDED: {
    vi: 'Dữ liệu giải nén của tệp vượt giới hạn an toàn. Tách bảng tính hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.',
    en: 'Unpacked workbook data exceeds the safe limit. Split the workbook or remove unused sheets/rows and reopen.',
    zh: '文件解压后的数据超出安全上限，请拆分工作簿或删除未使用的工作表/空行后重新打开。',
  },
  CORRUPT_ZIP: {
    vi: 'Tệp bị hỏng hoặc không phải tệp Excel hợp lệ.',
    en: 'The file is corrupted or not a valid Excel workbook.',
    zh: '文件已损坏或不是有效的 Excel 工作簿。',
  },
  UNSUPPORTED_FORMAT: {
    vi: 'Định dạng tệp không được hỗ trợ. Sử dụng tệp .xlsx, .xls hoặc .csv.',
    en: 'Unsupported file format. Open an .xlsx, .xls, or .csv file.',
    zh: '不支持的文件格式，请使用 .xlsx、.xls 或 .csv 文件。',
  },
  WASM_TRAPPED: {
    vi: 'Lõi tính toán gặp sự cố và đã tự động đặt lại. Mở lại tệp.',
    en: 'The spreadsheet engine encountered an internal error and was reset. Open the file again.',
    zh: '计算引擎发生异常并已自动重置，请重新打开文件。',
  },
  WASM_LOAD_FAILED: {
    vi: 'Không tải được lõi tính toán bảng tính (.wasm). Kiểm tra đường dẫn tệp tĩnh và cấu hình MIME máy chủ.',
    en: 'Failed to load the spreadsheet engine (.wasm). Check static asset paths and server MIME configuration.',
    zh: '无法加载表格计算引擎（.wasm），请检查静态资源路径与服务器 MIME 配置。',
  },
  FETCH_FAILED: {
    vi: 'Không tải được tệp bảng tính. Kiểm tra kết nối mạng hoặc đường dẫn tệp.',
    en: 'Failed to download the workbook file. Check network connectivity or URL.',
    zh: '无法下载工作簿文件，请检查网络连接或文件地址。',
  },
  SAVE_CANCELLED: {
    vi: 'Đã hủy lưu tệp.',
    en: 'Save cancelled.',
    zh: '已取消保存。',
  },
  SAVE_FAILED: {
    vi: 'Không lưu được tệp bảng tính. Thực hiện lại thao tác lưu.',
    en: 'The workbook could not be saved. Try again.',
    zh: '保存工作簿失败，请重试。',
  },
  INVALID_SOURCE: {
    vi: 'Nguồn dữ liệu bảng tính không hợp lệ. Truyền tệp, mảng byte hoặc đường dẫn hợp lệ.',
    en: 'Unsupported workbook source type. Provide a file, byte array, or valid URL.',
    zh: '不支持的工作簿数据来源类型，请传入文件、字节数组或有效地址。',
  },
  XLS_CONVERSION_FAILED: {
    vi: 'Không chuyển đổi được tệp .xls cổ điển. Kiểm tra tệp nguồn và mô-đun chuyển đổi .xls.',
    en: 'The legacy .xls workbook could not be converted. Check the file and the .xls converter module.',
    zh: '无法转换旧版 .xls 文件，请确认文件完整且 .xls 转换模块可用。',
  },
  EDITOR_ERROR: {
    vi: 'Không thực hiện được thao tác bảng tính.',
    en: 'The spreadsheet operation could not be completed.',
    zh: '表格操作失败。',
  },
};

const REASONS = {
  DESTROYED: {
    vi: 'Phiên trình chỉnh sửa đã đóng, không thể thực hiện thao tác.',
    en: 'The editor has been closed and cannot perform this action.',
    zh: '编辑器实例已销毁，无法执行操作。',
  },
  LOAD_IN_PROGRESS: {
    vi: 'Bảng tính đang được nạp. Chờ nạp xong, sau đó lưu tệp.',
    en: 'The workbook is still loading. Wait for loading to finish, then save.',
    zh: '工作簿仍在加载中，请等待加载完成后再保存。',
  },
  NO_WORKBOOK: {
    vi: 'Chưa có bảng tính nào được mở để lưu.',
    en: 'No workbook has been loaded.',
    zh: '未加载任何工作簿，无法保存。',
  },
  CHANGED_DURING_CONFIRMATION: {
    vi: 'Bảng tính đã thay đổi trong lúc chờ xác nhận lưu. Lưu lại tệp.',
    en: 'The workbook changed while the save confirmation was open. Save again.',
    zh: '保存确认期间工作簿已变更，请重新保存。',
  },
  INVALID_ACTIVE_CELL: {
    vi: 'Ô đang sửa chứa công thức lỗi cú pháp hoặc không đạt kiểm tra dữ liệu. Sửa ô này, sau đó lưu tệp.',
    en: 'The cell being edited has a formula error or fails data validation. Correct the cell, then save.',
    zh: '当前编辑的单元格公式无效或未通过数据验证，请修正后再保存。',
  },
} satisfies Readonly<Record<string, LocalizedMessage>>;

/** Why the editor refused a call, when its error code alone does not say it. */
export type EditorErrorReason = keyof typeof REASONS;

function say(message: LocalizedMessage, locale: SupportedLocaleId): string {
  if (locale === 'vi-VN') return message.vi;
  if (locale === 'zh-CN') return message.zh;
  return getLoadedLocalePack(locale)?.features?.[message.en] ?? message.en;
}

export function editorReasonMessage(reason: EditorErrorReason, locale: SupportedLocaleId): string {
  return say(REASONS[reason], locale);
}

/** `rawMsg` is the English text of the engine; it says more than the general message of `EDITOR_ERROR`. */
export function editorErrorMessage(code: EditorErrorCode, locale: SupportedLocaleId, rawMsg?: string): string {
  if (code === 'EDITOR_ERROR' && locale === 'en-US' && rawMsg?.trim()) return rawMsg;
  return say(MESSAGES[code] ?? MESSAGES.EDITOR_ERROR, locale);
}
