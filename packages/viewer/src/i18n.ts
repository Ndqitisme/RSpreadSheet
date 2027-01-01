/**
 * `@rspreadsheet/viewer` — Industrial, concise UI strings across all 32 supported global locales.
 * Explicit locale -> browser language auto-detection -> English (`en-US`) fallback.
 * Licensed under MIT OR Apache-2.0.
 */

import type { ViewerErrorCode, ViewerLocale } from './types.js';

export type ResolvedViewerLocale =
  | 'en-US'
  | 'zh-CN'
  | 'hi-IN'
  | 'es-ES'
  | 'fr-FR'
  | 'ar-SA'
  | 'bn-BD'
  | 'pt-BR'
  | 'ru-RU'
  | 'ur-PK'
  | 'id-ID'
  | 'de-DE'
  | 'ja-JP'
  | 'vi-VN'
  | 'tr-TR'
  | 'ko-KR'
  | 'zh-TW'
  | 'it-IT'
  | 'th-TH'
  | 'fa-IR'
  | 'pl-PL'
  | 'uk-UA'
  | 'nl-NL'
  | 'ms-MY'
  | 'fil-PH'
  | 'ro-RO'
  | 'cs-CZ'
  | 'el-GR'
  | 'sv-SE'
  | 'hu-HU'
  | 'he-IL'
  | 'da-DK';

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
    EMPTY_FILE: 'Tệp rỗng (0 byte). Chọn tệp Excel hợp lệ.',
    CORRUPT_ZIP: 'Tệp bảng tính bị hỏng hoặc bị cắt cụt.',
    ENCRYPTED_FILE: 'Tệp đang được bảo vệ bằng mật khẩu. Gỡ mật khẩu trước khi xem.',
    UNSUPPORTED_FORMAT: 'Định dạng tệp không được hỗ trợ. Chỉ hỗ trợ tệp Excel (.xlsx, .xls).',
    BUDGET_EXCEEDED:
      'Tệp vượt quá giới hạn dung lượng an toàn (tối đa 512 MiB tệp gốc / 8.192 MiB dữ liệu giải nén). Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.',
    WASM_LOAD_FAILED: 'Không thể khởi tạo mô-đun WebAssembly.',
    WASM_TRAPPED: 'Lỗi xử lý tệp bảng tính. Bộ máy đã được khôi phục, mở lại tệp khác để tiếp tục.',
    FETCH_FAILED: 'Không thể tải tệp từ đường dẫn được cung cấp.',
    XLS_CONVERSION_FAILED: 'Không thể chuyển đổi tệp Excel cổ điển (.xls).',
    COPY_FAILED: 'Không thể sao chép vào bảng tạm. Thử bấm Ctrl+C.',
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
      'File exceeds safe memory limits (max 512 MiB file / 8,192 MiB unpacked). Split the workbook into smaller files or remove unused sheets/rows and reopen.',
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
      '文件超出安全内存限制（最大 512 MiB 文件 / 8,192 MiB 解压数据）。请将工作簿拆分为较小的文件，或删除未使用的工作表/空行后重新打开。',
    WASM_LOAD_FAILED: '无法初始化 WebAssembly 模块。',
    WASM_TRAPPED: '解析工作簿时发生异常，引擎已自动重置，可继续打开其他文件。',
    FETCH_FAILED: '无法从指定地址下载工作簿文件。',
    XLS_CONVERSION_FAILED: '无法转换旧版 Excel（.xls）文件。',
    COPY_FAILED: '复制到剪贴板失败，请按 Ctrl+C 重试。',
    INVALID_SOURCE: '无效的数据源。',
  }),
});

const EXTRA_LOCALES: Readonly<Record<string, ViewerStrings>> = Object.freeze({
  "zh-TW": Object.freeze({
      "copy": "複製",
      "copyShortcut": "Ctrl+C",
      "find": "尋找",
      "findPlaceholder": "在工作表中尋找...",
      "matchCase": "大小寫須相符",
      "prevMatch": "上一個相符項目",
      "nextMatch": "下一個相符項目",
      "close": "關閉",
      "noMatches": "0/0",
      "zoomOut": "縮小",
      "zoomIn": "放大",
      "zoomReset": "重設 100%",
      "loading": "正在載入活頁簿...",
      "copiedToast": "已複製",
      "chartLabel": "圖表",
      "errors": {
          "EMPTY_FILE": "檔案為空（0 位元組）。請選取有效的 Excel 檔案。",
          "CORRUPT_ZIP": "試算表檔案已損毀或遭截斷。",
          "ENCRYPTED_FILE": "活頁簿受密碼保護。檢視前請先移除加密。",
          "UNSUPPORTED_FORMAT": "不支援的檔案格式。僅支援 Excel（.xlsx、.xls）檔案。",
          "BUDGET_EXCEEDED": "檔案超過安全記憶體上限（檔案上限 512 MiB / 解壓縮上限 8,192 MiB）。請將活頁簿拆分為較小的檔案，或移除未使用的工作表／列後重新開啟。",
          "WASM_LOAD_FAILED": "初始化 WebAssembly 模組失敗。",
          "WASM_TRAPPED": "讀取檔案時發生引擎錯誤。引擎已重設，您可開啟其他檔案。",
          "FETCH_FAILED": "無法從指定的網址下載試算表。",
          "XLS_CONVERSION_FAILED": "無法轉換舊版 Excel (.xls) 活頁簿。",
          "COPY_FAILED": "複製到剪貼簿失敗。請嘗試按 Ctrl+C。",
          "INVALID_SOURCE": "無效的活頁簿來源。"
      }
  }),
  "ja-JP": Object.freeze({
      "copy": "コピー",
      "copyShortcut": "Ctrl+C",
      "find": "検索",
      "findPlaceholder": "シート内を検索...",
      "matchCase": "大文字と小文字を区別",
      "prevMatch": "前を検索",
      "nextMatch": "次を検索",
      "close": "閉じる",
      "noMatches": "0/0",
      "zoomOut": "縮小",
      "zoomIn": "拡大",
      "zoomReset": "100% にリセット",
      "loading": "ブックを読み込んでいます...",
      "copiedToast": "コピーしました",
      "chartLabel": "グラフ",
      "errors": {
          "EMPTY_FILE": "ファイルが空（0 バイト）です。有効な Excel ファイルを選択してください。",
          "CORRUPT_ZIP": "スプレッドシート ファイルが破損しているか途中で途切れています。",
          "ENCRYPTED_FILE": "ブックはパスワードで保護されています。表示する前に暗号化を解除してください。",
          "UNSUPPORTED_FORMAT": "サポートされていないファイル形式です。Excel（.xlsx、.xls）ファイルのみ対応しています。",
          "BUDGET_EXCEEDED": "ファイルが安全なメモリ上限（ファイル最大 512 MiB / 展開後最大 8,192 MiB）を超えています。ブックを分割するか、不要なシートや行を削除してから再度開いてください。",
          "WASM_LOAD_FAILED": "WebAssembly モジュールの初期化に失敗しました。",
          "WASM_TRAPPED": "ファイルの読み込み中にエンジン障害が発生しました。エンジンをリセットしました。別のファイルを開けます。",
          "FETCH_FAILED": "指定された URL からスプレッドシートをダウンロードできませんでした。",
          "XLS_CONVERSION_FAILED": "旧形式 Excel (.xls) ブックの変換に失敗しました。",
          "COPY_FAILED": "クリップボードへのコピーに失敗しました。Ctrl+C を押してみてください。",
          "INVALID_SOURCE": "無効なブック ソースです。"
      }
  }),
  "ko-KR": Object.freeze({
      "copy": "복사",
      "copyShortcut": "Ctrl+C",
      "find": "찾기",
      "findPlaceholder": "시트에서 찾기...",
      "matchCase": "대/소문자 구분",
      "prevMatch": "이전 일치 항목",
      "nextMatch": "다음 일치 항목",
      "close": "닫기",
      "noMatches": "0/0",
      "zoomOut": "축소",
      "zoomIn": "확대",
      "zoomReset": "100%로 재설정",
      "loading": "통합 문서 불러오는 중...",
      "copiedToast": "복사됨",
      "chartLabel": "차트",
      "errors": {
          "EMPTY_FILE": "파일이 비어 있습니다(0바이트). 올바른 Excel 파일을 선택하십시오.",
          "CORRUPT_ZIP": "스프레드시트 파일이 손상되었거나 잘렸습니다.",
          "ENCRYPTED_FILE": "통합 문서가 암호로 보호되어 있습니다. 보기 전에 암호화를 제거하십시오.",
          "UNSUPPORTED_FORMAT": "지원되지 않는 파일 형식입니다. Excel(.xlsx, .xls) 파일만 지원됩니다.",
          "BUDGET_EXCEEDED": "파일이 안전 메모리 한도(최대 파일 512 MiB / 압축 해제 8,192 MiB)를 초과합니다. 통합 문서를 더 작은 파일로 나누거나 사용하지 않는 시트/행을 제거한 후 다시 여십시오.",
          "WASM_LOAD_FAILED": "WebAssembly 모듈 초기화에 실패했습니다.",
          "WASM_TRAPPED": "파일을 읽는 중 엔진 오류가 발생했습니다. 엔진이 재설정되었으며 다른 파일을 열 수 있습니다.",
          "FETCH_FAILED": "제공된 URL에서 스프레드시트를 다운로드하지 못했습니다.",
          "XLS_CONVERSION_FAILED": "레거시 Excel(.xls) 통합 문서 변환에 실패했습니다.",
          "COPY_FAILED": "클립보드 복사에 실패했습니다. Ctrl+C를 눌러 시도하십시오.",
          "INVALID_SOURCE": "잘못된 통합 문서 원본입니다."
      }
  }),
  "th-TH": Object.freeze({
      "copy": "คัดลอก",
      "copyShortcut": "Ctrl+C",
      "find": "ค้นหา",
      "findPlaceholder": "ค้นหาในชีต...",
      "matchCase": "ตรงตามตัวพิมพ์ใหญ่-เล็ก",
      "prevMatch": "รายการที่ตรงกันก่อนหน้า",
      "nextMatch": "รายการที่ตรงกันถัดไป",
      "close": "ปิด",
      "noMatches": "0/0",
      "zoomOut": "ย่อ",
      "zoomIn": "ขยาย",
      "zoomReset": "รีเซ็ต 100%",
      "loading": "กำลังโหลดเวิร์กบุ๊ก...",
      "copiedToast": "คัดลอกแล้ว",
      "chartLabel": "แผนภูมิ",
      "errors": {
          "EMPTY_FILE": "ไฟล์ว่างเปล่า (0 ไบต์) โปรดเลือกไฟล์ Excel ที่ถูกต้อง",
          "CORRUPT_ZIP": "ไฟล์สเปรดชีตเสียหายหรือไม่สมบูรณ์",
          "ENCRYPTED_FILE": "เวิร์กบุ๊กป้องกันด้วยรหัสผ่าน ลบการเข้ารหัสก่อนดู",
          "UNSUPPORTED_FORMAT": "ไม่รองรับรูปแบบไฟล์นี้ รองรับเฉพาะไฟล์ Excel (.xlsx, .xls) เท่านั้น",
          "BUDGET_EXCEEDED": "ไฟล์เกินขีดจำกัดหน่วยความจำที่ปลอดภัย (ไฟล์สูงสุด 512 MiB / แตกไฟล์สูงสุด 8,192 MiB) แบ่งเวิร์กบุ๊กเป็นไฟล์ขนาดเล็กลงหรือลบชีต/แถวที่ไม่ใช้แล้วเปิดใหม่",
          "WASM_LOAD_FAILED": "เริ่มต้นโมดูล WebAssembly ไม่สำเร็จ",
          "WASM_TRAPPED": "เกิดข้อผิดพลาดของเอนจินขณะอ่านไฟล์ รีเซ็ตเอนจินแล้ว คุณสามารถเปิดไฟล์อื่นได้",
          "FETCH_FAILED": "ดาวน์โหลดสเปรดชีตจาก URL ที่ระบุไม่สำเร็จ",
          "XLS_CONVERSION_FAILED": "แปลงเวิร์กบุ๊ก Excel รุ่นเก่า (.xls) ไม่สำเร็จ",
          "COPY_FAILED": "คัดลอกไปยังคลิปบอร์ดไม่สำเร็จ ลองกด Ctrl+C",
          "INVALID_SOURCE": "แหล่งข้อมูลเวิร์กบุ๊กไม่ถูกต้อง"
      }
  }),
  "id-ID": Object.freeze({
      "copy": "Salin",
      "copyShortcut": "Ctrl+C",
      "find": "Cari",
      "findPlaceholder": "Cari di lembar...",
      "matchCase": "Cocokkan huruf besar/kecil",
      "prevMatch": "Kecocokan sebelumnya",
      "nextMatch": "Kecocokan berikutnya",
      "close": "Tutup",
      "noMatches": "0/0",
      "zoomOut": "Perkecil",
      "zoomIn": "Perbesar",
      "zoomReset": "Reset 100%",
      "loading": "Memuat buku kerja...",
      "copiedToast": "Disalin",
      "chartLabel": "Bagan",
      "errors": {
          "EMPTY_FILE": "File kosong (0 byte). Pilih file Excel yang valid.",
          "CORRUPT_ZIP": "File lembar bentang rusak atau terpotong.",
          "ENCRYPTED_FILE": "Buku kerja dilindungi kata sandi. Hapus enkripsi sebelum melihat.",
          "UNSUPPORTED_FORMAT": "Format file tidak didukung. Hanya file Excel (.xlsx, .xls) yang didukung.",
          "BUDGET_EXCEEDED": "File melebihi batas memori aman (maks file 512 MiB / 8.192 MiB diekstrak). Bagi buku kerja menjadi file lebih kecil atau hapus lembar/baris yang tidak digunakan lalu buka kembali.",
          "WASM_LOAD_FAILED": "Gagal menginisialisasi modul WebAssembly.",
          "WASM_TRAPPED": "Kesalahan mesin saat membaca file. Mesin telah direset; Anda dapat membuka file lain.",
          "FETCH_FAILED": "Gagal mengunduh lembar bentang dari URL yang diberikan.",
          "XLS_CONVERSION_FAILED": "Gagal mengonversi buku kerja Excel lama (.xls).",
          "COPY_FAILED": "Gagal menyalin ke papan klip. Coba tekan Ctrl+C.",
          "INVALID_SOURCE": "Sumber buku kerja tidak valid."
      }
  }),
  "hi-IN": Object.freeze({
      "copy": "कॉपी करें",
      "copyShortcut": "Ctrl+C",
      "find": "खोजें",
      "findPlaceholder": "शीट में खोजें...",
      "matchCase": "केस मिलान करें",
      "prevMatch": "पिछला मिलान",
      "nextMatch": "अगला मिलान",
      "close": "बंद करें",
      "noMatches": "0/0",
      "zoomOut": "ज़ूम आउट",
      "zoomIn": "ज़ूम इन",
      "zoomReset": "100% रीसेट करें",
      "loading": "कार्यपुस्तिका लोड हो रही है...",
      "copiedToast": "कॉपी किया गया",
      "chartLabel": "चार्ट",
      "errors": {
          "EMPTY_FILE": "फ़ाइल रिक्त है (0 बाइट)। एक मान्य Excel फ़ाइल चुनें।",
          "CORRUPT_ZIP": "स्प्रेडशीट फ़ाइल दूषित या अधूरी है।",
          "ENCRYPTED_FILE": "कार्यपुस्तिका पासवर्ड से सुरक्षित है। देखने से पहले एन्क्रिप्शन हटाएँ।",
          "UNSUPPORTED_FORMAT": "असमर्थित फ़ाइल फ़ॉर्मेट। केवल Excel (.xlsx, .xls) फ़ाइलें समर्थित हैं।",
          "BUDGET_EXCEEDED": "फ़ाइल सुरक्षित मेमोरी सीमा (अधिकतम 512 MiB फ़ाइल / 8,192 MiB अनपैक) से अधिक है। कार्यपुस्तिका को छोटी फ़ाइलों में विभाजित करें या अप्रयुक्त शीट/पंक्तियाँ हटाकर पुनः खोलें।",
          "WASM_LOAD_FAILED": "WebAssembly मॉड्यूल प्रारंभ करने में विफल।",
          "WASM_TRAPPED": "फ़ाइल पढ़ते समय इंजन त्रुटि हुई। इंजन रीसेट कर दिया गया है; आप दूसरी फ़ाइल खोल सकते हैं।",
          "FETCH_FAILED": "प्रदत्त URL से स्प्रेडशीट डाउनलोड करने में विफल।",
          "XLS_CONVERSION_FAILED": "पुरानी Excel (.xls) कार्यपुस्तिका रूपांतरित करने में विफल।",
          "COPY_FAILED": "क्लिपबोर्ड पर कॉपी करने में विफल। Ctrl+C दबाकर प्रयास करें।",
          "INVALID_SOURCE": "अमान्य कार्यपुस्तिका स्रोत।"
      }
  }),
  "bn-BD": Object.freeze({
      "copy": "কপি করুন",
      "copyShortcut": "Ctrl+C",
      "find": "খুঁজুন",
      "findPlaceholder": "শিটে খুঁজুন...",
      "matchCase": "বড়/ছোট হাতের অক্ষর মেলান",
      "prevMatch": "পূর্ববর্তী মিল",
      "nextMatch": "পরবর্তী মিল",
      "close": "বন্ধ করুন",
      "noMatches": "0/0",
      "zoomOut": "জুম আউট",
      "zoomIn": "জুম ইন",
      "zoomReset": "100% রিসেট করুন",
      "loading": "ওয়ার্কবুক লোড হচ্ছে...",
      "copiedToast": "কপি করা হয়েছে",
      "chartLabel": "চার্ট",
      "errors": {
          "EMPTY_FILE": "ফাইলটি ফাঁকা (0 বাইট)। একটি বৈধ Excel ফাইল নির্বাচন করুন।",
          "CORRUPT_ZIP": "স্প্রেডশিট ফাইলটি ক্ষতিগ্রস্ত বা অসম্পূর্ণ।",
          "ENCRYPTED_FILE": "ওয়ার্কবুকটি পাসওয়ার্ড সুরক্ষিত। দেখার আগে এনক্রিপশন সরিয়ে দিন।",
          "UNSUPPORTED_FORMAT": "অসমর্থিত ফাইল ফর্ম্যাট। শুধুমাত্র Excel (.xlsx, .xls) ফাইল সমর্থিত।",
          "BUDGET_EXCEEDED": "ফাইলটি নিরাপদ মেমরি সীমা (সর্বোচ্চ 512 MiB ফাইল / 8,192 MiB আনপ্যাক) অতিক্রম করেছে। ওয়ার্কবুকটিকে ছোট ফাইলে বিভক্ত করুন অথবা অব্যবহৃত শিট/সারি মুছে পুনরায় খুলুন।",
          "WASM_LOAD_FAILED": "WebAssembly মডিউল শুরু করতে ব্যর্থ হয়েছে।",
          "WASM_TRAPPED": "ফাইল পড়ার সময় ইঞ্জিন ত্রুটি ঘটেছে। ইঞ্জিন রিসেট করা হয়েছে; আপনি অন্য ফাইল খুলতে পারেন।",
          "FETCH_FAILED": "প্রদত্ত URL থেকে স্প্রেডশিট ডাউনলোড করতে ব্যর্থ হয়েছে।",
          "XLS_CONVERSION_FAILED": "পুরনো Excel (.xls) ওয়ার্কবুক রূপান্তর করতে ব্যর্থ হয়েছে।",
          "COPY_FAILED": "ক্লিপবোর্ডে কপি করতে ব্যর্থ হয়েছে। Ctrl+C চেপে চেষ্টা করুন।",
          "INVALID_SOURCE": "অবৈধ ওয়ার্কবুক উৎস।"
      }
  }),
  "ur-PK": Object.freeze({
      "copy": "کاپی کریں",
      "copyShortcut": "Ctrl+C",
      "find": "تلاش",
      "findPlaceholder": "شیٹ میں تلاش کریں...",
      "matchCase": "حروف کی مطابقت",
      "prevMatch": "پچھلی مماثلت",
      "nextMatch": "اگلی مماثلت",
      "close": "بند کریں",
      "noMatches": "0/0",
      "zoomOut": "زوم آؤٹ",
      "zoomIn": "زوم ان",
      "zoomReset": "100% ری سیٹ",
      "loading": "ورک بک لوڈ ہو رہی ہے...",
      "copiedToast": "کاپی ہو گیا",
      "chartLabel": "چارٹ",
      "errors": {
          "EMPTY_FILE": "فائل خالی ہے (0 بائٹس)۔ ایک درست Excel فائل منتخب کریں۔",
          "CORRUPT_ZIP": "اسپریڈشیٹ فائل خراب یا نامکمل ہے۔",
          "ENCRYPTED_FILE": "ورک بک پاس ورڈ سے محفوظ ہے۔ دیکھنے سے پہلے انکرپشن ہٹائیں۔",
          "UNSUPPORTED_FORMAT": "غیر تعاون یافتہ فائل فارمیٹ۔ صرف Excel (.xlsx, .xls) فائلیں معاونت یافتہ ہیں۔",
          "BUDGET_EXCEEDED": "فائل محفوظ میموری کی حد (زیادہ سے زیادہ 512 MiB فائل / 8,192 MiB ان پیک) سے تجاوز کر گئی ہے۔ ورک بک کو چھوٹی فائلوں میں تقسیم کریں یا غیر استعمال شدہ شیٹس/قطاریں ہٹا کر دوبارہ کھولیں۔",
          "WASM_LOAD_FAILED": "WebAssembly ماڈیول شروع کرنے میں ناکامی۔",
          "WASM_TRAPPED": "فائل پڑھتے وقت انجن میں خرابی پیش آئی۔ انجن ری سیٹ کر دیا گیا ہے؛ آپ دوسری فائل کھول سکتے ہیں۔",
          "FETCH_FAILED": "فراہم کردہ URL سے اسپریڈشیٹ ڈاؤن لوڈ کرنے میں ناکامی۔",
          "XLS_CONVERSION_FAILED": "پرانی Excel (.xls) ورک بک تبدیل کرنے میں ناکامی۔",
          "COPY_FAILED": "کلپ بورڈ پر کاپی ناکام ہو گئی۔ Ctrl+C دبا کر کوشش کریں۔",
          "INVALID_SOURCE": "غلط ورک بک ماخذ۔"
      }
  }),
  "ms-MY": Object.freeze({
      "copy": "Salin",
      "copyShortcut": "Ctrl+C",
      "find": "Cari",
      "findPlaceholder": "Cari dalam helaian...",
      "matchCase": "Padankan huruf besar/kecil",
      "prevMatch": "Padanan sebelumnya",
      "nextMatch": "Padanan seterusnya",
      "close": "Tutup",
      "noMatches": "0/0",
      "zoomOut": "Zum keluar",
      "zoomIn": "Zum masuk",
      "zoomReset": "Tetap semula 100%",
      "loading": "Memuatkan buku kerja...",
      "copiedToast": "Disalin",
      "chartLabel": "Carta",
      "errors": {
          "EMPTY_FILE": "Fail kosong (0 bait). Pilih fail Excel yang sah.",
          "CORRUPT_ZIP": "Fail hamparan rosak atau terpotong.",
          "ENCRYPTED_FILE": "Buku kerja dilindungi kata laluan. Buang penyulitan sebelum melihat.",
          "UNSUPPORTED_FORMAT": "Format fail tidak disokong. Hanya fail Excel (.xlsx, .xls) disokong.",
          "BUDGET_EXCEEDED": "Fail melebihi had memori selamat (maks 512 MiB fail / 8,192 MiB dinyahmampat). Pisahkan buku kerja kepada fail yang lebih kecil atau buang helaian/baris yang tidak digunakan dan buka semula.",
          "WASM_LOAD_FAILED": "Gagal memulakan modul WebAssembly.",
          "WASM_TRAPPED": "Ralat enjin semasa membaca fail. Enjin telah ditetapkan semula; anda boleh membuka fail lain.",
          "FETCH_FAILED": "Gagal memuat turun hamparan daripada URL yang diberikan.",
          "XLS_CONVERSION_FAILED": "Gagal menukar buku kerja Excel (.xls) legasi.",
          "COPY_FAILED": "Gagal menyalin ke papan keratan. Cuba tekan Ctrl+C.",
          "INVALID_SOURCE": "Sumber buku kerja tidak sah."
      }
  }),
  "fil-PH": Object.freeze({
      "copy": "Kopyahin",
      "copyShortcut": "Ctrl+C",
      "find": "Hanapin",
      "findPlaceholder": "Hanapin sa sheet...",
      "matchCase": "Itugma ang laki ng titik",
      "prevMatch": "Nakaraang tugma",
      "nextMatch": "Susunod na tugma",
      "close": "Isara",
      "noMatches": "0/0",
      "zoomOut": "I-zoom out",
      "zoomIn": "I-zoom in",
      "zoomReset": "I-reset sa 100%",
      "loading": "Nilo-load ang workbook...",
      "copiedToast": "Kinopya",
      "chartLabel": "Chart",
      "errors": {
          "EMPTY_FILE": "Walang laman ang file (0 bytes). Pumili ng wastong Excel file.",
          "CORRUPT_ZIP": "Sira o putol ang file ng spreadsheet.",
          "ENCRYPTED_FILE": "Protektado ng password ang workbook. Alisin ang encryption bago tingnan.",
          "UNSUPPORTED_FORMAT": "Hindi suportadong format ng file. Tanging mga Excel (.xlsx, .xls) file lamang ang suportado.",
          "BUDGET_EXCEEDED": "Lumampas ang file sa ligtas na limitasyon ng memory (max 512 MiB na file / 8,192 MiB na na-unpack). Hatiin ang workbook sa mas maliliit na file o alisin ang mga hindi ginagamit na sheet/row at buksan muli.",
          "WASM_LOAD_FAILED": "Nabigong simulan ang WebAssembly module.",
          "WASM_TRAPPED": "Nagkaroon ng error sa engine habang binabasa ang file. Na-reset ang engine; maaari kang magbukas ng ibang file.",
          "FETCH_FAILED": "Nabigong i-download ang spreadsheet mula sa ibinigay na URL.",
          "XLS_CONVERSION_FAILED": "Nabigong i-convert ang lumang Excel (.xls) workbook.",
          "COPY_FAILED": "Nabigong kopyahin sa clipboard. Subukang pindutin ang Ctrl+C.",
          "INVALID_SOURCE": "Hindi wastong pinagmulan ng workbook."
      }
  }),
  "es-ES": Object.freeze({
      "copy": "Copiar",
      "copyShortcut": "Ctrl+C",
      "find": "Buscar",
      "findPlaceholder": "Buscar en la hoja...",
      "matchCase": "Coincidir mayúsculas y minúsculas",
      "prevMatch": "Coincidencia anterior",
      "nextMatch": "Coincidencia siguiente",
      "close": "Cerrar",
      "noMatches": "0/0",
      "zoomOut": "Alejar",
      "zoomIn": "Acercar",
      "zoomReset": "Restablecer 100%",
      "loading": "Cargando libro...",
      "copiedToast": "Copiado",
      "chartLabel": "Gráfico",
      "errors": {
          "EMPTY_FILE": "El archivo está vacío (0 bytes). Seleccione un archivo de Excel válido.",
          "CORRUPT_ZIP": "El archivo de hoja de cálculo está dañado o truncado.",
          "ENCRYPTED_FILE": "El libro está protegido con contraseña. Quite el cifrado antes de verlo.",
          "UNSUPPORTED_FORMAT": "Formato de archivo no compatible. Solo se admiten archivos de Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "El archivo supera los límites seguros de memoria (máx. 512 MiB de archivo / 8.192 MiB descomprimido). Divida el libro en archivos más pequeños o elimine hojas o filas sin usar y vuelva a abrirlo.",
          "WASM_LOAD_FAILED": "No se pudo inicializar el módulo WebAssembly.",
          "WASM_TRAPPED": "Error del motor al leer el archivo. Motor restablecido; puede abrir otro archivo.",
          "FETCH_FAILED": "No se pudo descargar la hoja de cálculo desde la URL proporcionada.",
          "XLS_CONVERSION_FAILED": "No se pudo convertir el libro de Excel heredado (.xls).",
          "COPY_FAILED": "Error al copiar al portapapeles. Intente pulsar Ctrl+C.",
          "INVALID_SOURCE": "Origen de libro no válido."
      }
  }),
  "fr-FR": Object.freeze({
      "copy": "Copier",
      "copyShortcut": "Ctrl+C",
      "find": "Rechercher",
      "findPlaceholder": "Rechercher dans la feuille...",
      "matchCase": "Respecter la casse",
      "prevMatch": "Occurrence précédente",
      "nextMatch": "Occurrence suivante",
      "close": "Fermer",
      "noMatches": "0/0",
      "zoomOut": "Zoom arrière",
      "zoomIn": "Zoom avant",
      "zoomReset": "Réinitialiser 100 %",
      "loading": "Chargement du classeur...",
      "copiedToast": "Copié",
      "chartLabel": "Graphique",
      "errors": {
          "EMPTY_FILE": "Le fichier est vide (0 octet). Sélectionnez un fichier Excel valide.",
          "CORRUPT_ZIP": "Le fichier de feuille de calcul est endommagé ou tronqué.",
          "ENCRYPTED_FILE": "Le classeur est protégé par mot de passe. Supprimez le chiffrement avant de l'afficher.",
          "UNSUPPORTED_FORMAT": "Format de fichier non pris en charge. Seuls les fichiers Excel (.xlsx, .xls) sont pris en charge.",
          "BUDGET_EXCEEDED": "Le fichier dépasse les limites de mémoire sécurisées (max. 512 MiB de fichier / 8 192 MiB décompressé). Divisez le classeur en fichiers plus petits ou supprimez les feuilles ou lignes inutilisées, puis rouvrez-le.",
          "WASM_LOAD_FAILED": "Échec de l'initialisation du module WebAssembly.",
          "WASM_TRAPPED": "Erreur du moteur lors de la lecture du fichier. Moteur réinitialisé ; vous pouvez ouvrir un autre fichier.",
          "FETCH_FAILED": "Échec du téléchargement de la feuille de calcul depuis l'URL fournie.",
          "XLS_CONVERSION_FAILED": "Échec de la conversion du classeur Excel hérité (.xls).",
          "COPY_FAILED": "Échec de la copie dans le presse-papiers. Essayez d'appuyer sur Ctrl+C.",
          "INVALID_SOURCE": "Source de classeur non valide."
      }
  }),
  "de-DE": Object.freeze({
      "copy": "Kopieren",
      "copyShortcut": "Ctrl+C",
      "find": "Suchen",
      "findPlaceholder": "Im Blatt suchen...",
      "matchCase": "Groß-/Kleinschreibung beachten",
      "prevMatch": "Vorheriger Treffer",
      "nextMatch": "Nächster Treffer",
      "close": "Schließen",
      "noMatches": "0/0",
      "zoomOut": "Verkleinern",
      "zoomIn": "Vergrößern",
      "zoomReset": "Auf 100 % zurücksetzen",
      "loading": "Arbeitsmappe wird geladen...",
      "copiedToast": "Kopiert",
      "chartLabel": "Diagramm",
      "errors": {
          "EMPTY_FILE": "Die Datei ist leer (0 Bytes). Wählen Sie eine gültige Excel-Datei aus.",
          "CORRUPT_ZIP": "Die Tabellendatei ist beschädigt oder abgeschnitten.",
          "ENCRYPTED_FILE": "Die Arbeitsmappe ist kennwortgeschützt. Entfernen Sie die Verschlüsselung vor dem Anzeigen.",
          "UNSUPPORTED_FORMAT": "Nicht unterstütztes Dateiformat. Es werden nur Excel-Dateien (.xlsx, .xls) unterstützt.",
          "BUDGET_EXCEEDED": "Die Datei überschreitet sichere Speichergrenzen (max. 512 MiB Datei / 8.192 MiB entpackt). Teilen Sie die Arbeitsmappe in kleinere Dateien auf oder entfernen Sie ungenutzte Blätter/Zeilen und öffnen Sie sie erneut.",
          "WASM_LOAD_FAILED": "Initialisierung des WebAssembly-Moduls fehlgeschlagen.",
          "WASM_TRAPPED": "Engine-Fehler beim Lesen der Datei. Engine wurde zurückgesetzt; Sie können eine andere Datei öffnen.",
          "FETCH_FAILED": "Herunterladen der Tabelle von der angegebenen URL fehlgeschlagen.",
          "XLS_CONVERSION_FAILED": "Konvertierung der älteren Excel-Arbeitsmappe (.xls) fehlgeschlagen.",
          "COPY_FAILED": "Kopieren in die Zwischenablage fehlgeschlagen. Drücken Sie stattdessen Ctrl+C.",
          "INVALID_SOURCE": "Ungültige Arbeitsmappenquelle."
      }
  }),
  "pt-BR": Object.freeze({
      "copy": "Copiar",
      "copyShortcut": "Ctrl+C",
      "find": "Localizar",
      "findPlaceholder": "Localizar na planilha...",
      "matchCase": "Diferenciar maiúsculas de minúsculas",
      "prevMatch": "Ocorrência anterior",
      "nextMatch": "Próxima ocorrência",
      "close": "Fechar",
      "noMatches": "0/0",
      "zoomOut": "Reduzir zoom",
      "zoomIn": "Ampliar zoom",
      "zoomReset": "Redefinir 100%",
      "loading": "Carregando pasta de trabalho...",
      "copiedToast": "Copiado",
      "chartLabel": "Gráfico",
      "errors": {
          "EMPTY_FILE": "O arquivo está vazio (0 bytes). Selecione um arquivo do Excel válido.",
          "CORRUPT_ZIP": "O arquivo de planilha está corrompido ou truncado.",
          "ENCRYPTED_FILE": "A pasta de trabalho está protegida por senha. Remova a criptografia antes de visualizar.",
          "UNSUPPORTED_FORMAT": "Formato de arquivo não suportado. Apenas arquivos do Excel (.xlsx, .xls) são suportados.",
          "BUDGET_EXCEEDED": "O arquivo excede os limites seguros de memória (máx. 512 MiB de arquivo / 8.192 MiB descompactado). Divida a pasta de trabalho em arquivos menores ou remova planilhas/linhas não utilizadas e abra novamente.",
          "WASM_LOAD_FAILED": "Falha ao inicializar o módulo WebAssembly.",
          "WASM_TRAPPED": "Falha do mecanismo ao ler o arquivo. Mecanismo redefinido; você pode abrir outro arquivo.",
          "FETCH_FAILED": "Falha ao baixar a planilha da URL fornecida.",
          "XLS_CONVERSION_FAILED": "Falha ao converter a pasta de trabalho herdada do Excel (.xls).",
          "COPY_FAILED": "Falha ao copiar para a área de transferência. Tente pressionar Ctrl+C.",
          "INVALID_SOURCE": "Origem de pasta de trabalho inválida."
      }
  }),
  "it-IT": Object.freeze({
      "copy": "Copia",
      "copyShortcut": "Ctrl+C",
      "find": "Trova",
      "findPlaceholder": "Trova nel foglio...",
      "matchCase": "Maiuscole/minuscole",
      "prevMatch": "Occorrenza precedente",
      "nextMatch": "Occorrenza successiva",
      "close": "Chiudi",
      "noMatches": "0/0",
      "zoomOut": "Riduci zoom",
      "zoomIn": "Aumenta zoom",
      "zoomReset": "Ripristina 100%",
      "loading": "Caricamento cartella di lavoro...",
      "copiedToast": "Copiato",
      "chartLabel": "Grafico",
      "errors": {
          "EMPTY_FILE": "Il file è vuoto (0 byte). Seleziona un file Excel valido.",
          "CORRUPT_ZIP": "Il file del foglio di calcolo è danneggiato o troncato.",
          "ENCRYPTED_FILE": "La cartella di lavoro è protetta da password. Rimuovi la crittografia prima di visualizzarla.",
          "UNSUPPORTED_FORMAT": "Formato file non supportato. Sono supportati solo i file Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Il file supera i limiti sicuri di memoria (max 512 MiB file / 8.192 MiB decompresso). Dividi la cartella di lavoro in file più piccoli o rimuovi fogli/righe inutilizzati e riapri.",
          "WASM_LOAD_FAILED": "Impossibile inizializzare il modulo WebAssembly.",
          "WASM_TRAPPED": "Errore del motore durante la lettura del file. Motore reimpostato; è possibile aprire un altro file.",
          "FETCH_FAILED": "Impossibile scaricare il foglio di calcolo dall'URL fornito.",
          "XLS_CONVERSION_FAILED": "Impossibile convertire la cartella di lavoro Excel legacy (.xls).",
          "COPY_FAILED": "Copia negli Appunti non riuscita. Prova a premere Ctrl+C.",
          "INVALID_SOURCE": "Origine della cartella di lavoro non valida."
      }
  }),
  "ru-RU": Object.freeze({
      "copy": "Копировать",
      "copyShortcut": "Ctrl+C",
      "find": "Найти",
      "findPlaceholder": "Найти на листе...",
      "matchCase": "Учитывать регистр",
      "prevMatch": "Предыдущее совпадение",
      "nextMatch": "Следующее совпадение",
      "close": "Закрыть",
      "noMatches": "0/0",
      "zoomOut": "Уменьшить",
      "zoomIn": "Увеличить",
      "zoomReset": "Сбросить 100%",
      "loading": "Загрузка книги...",
      "copiedToast": "Скопировано",
      "chartLabel": "Диаграмма",
      "errors": {
          "EMPTY_FILE": "Файл пуст (0 байт). Выберите допустимый файл Excel.",
          "CORRUPT_ZIP": "Файл таблицы поврежден или обрезан.",
          "ENCRYPTED_FILE": "Книга защищена паролем. Снимите шифрование перед просмотром.",
          "UNSUPPORTED_FORMAT": "Неподдерживаемый формат файла. Поддерживаются только файлы Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Файл превышает безопасные ограничения памяти (макс. 512 MiB файл / 8 192 MiB распакованных данных). Разделите книгу на меньшие файлы или удалите неиспользуемые листы и строки, затем откройте снова.",
          "WASM_LOAD_FAILED": "Не удалось инициализировать модуль WebAssembly.",
          "WASM_TRAPPED": "Сбой движка при чтении файла. Движок сброшен; вы можете открыть другой файл.",
          "FETCH_FAILED": "Не удалось загрузить таблицу по указанному URL.",
          "XLS_CONVERSION_FAILED": "Не удалось преобразовать устаревшую книгу Excel (.xls).",
          "COPY_FAILED": "Не удалось скопировать в буфер обмена. Попробуйте нажать Ctrl+C.",
          "INVALID_SOURCE": "Недопустимый источник книги."
      }
  }),
  "uk-UA": Object.freeze({
      "copy": "Копіювати",
      "copyShortcut": "Ctrl+C",
      "find": "Знайти",
      "findPlaceholder": "Знайти на аркуші...",
      "matchCase": "Враховувати регістр",
      "prevMatch": "Попередній збіг",
      "nextMatch": "Наступний збіг",
      "close": "Закрити",
      "noMatches": "0/0",
      "zoomOut": "Зменшити",
      "zoomIn": "Збільшити",
      "zoomReset": "Скинути 100%",
      "loading": "Завантаження книги...",
      "copiedToast": "Скопійовано",
      "chartLabel": "Діаграма",
      "errors": {
          "EMPTY_FILE": "Файл порожній (0 байт). Виберіть коректний файл Excel.",
          "CORRUPT_ZIP": "Файл таблиці пошкоджено або обрізано.",
          "ENCRYPTED_FILE": "Книга захищена паролем. Зніміть шифрування перед переглядом.",
          "UNSUPPORTED_FORMAT": "Непідтримуваний формат файлу. Підтримуються лише файли Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Файл перевищує безпечні обмеження пам'яті (макс. 512 MiB файл / 8 192 MiB розпакованих даних). Розділіть книгу на менші файли або видаліть непотрібні аркуші й рядки, потім відкрийте знову.",
          "WASM_LOAD_FAILED": "Не вдалося ініціалізувати модуль WebAssembly.",
          "WASM_TRAPPED": "Збій рушія під час читання файлу. Рушій скинуто; ви можете відкрити інший файл.",
          "FETCH_FAILED": "Не вдалося завантажити таблицю за вказаним URL.",
          "XLS_CONVERSION_FAILED": "Не вдалося перетворити застарілу книгу Excel (.xls).",
          "COPY_FAILED": "Не вдалося скопіювати до буфера обміну. Спробуйте натиснути Ctrl+C.",
          "INVALID_SOURCE": "Неприпустиме джерело книги."
      }
  }),
  "pl-PL": Object.freeze({
      "copy": "Kopiuj",
      "copyShortcut": "Ctrl+C",
      "find": "Znajdź",
      "findPlaceholder": "Znajdź w arkuszu...",
      "matchCase": "Uwzględniaj wielkość liter",
      "prevMatch": "Poprzednie dopasowanie",
      "nextMatch": "Następne dopasowanie",
      "close": "Zamknij",
      "noMatches": "0/0",
      "zoomOut": "Pomniejsz",
      "zoomIn": "Powiększ",
      "zoomReset": "Resetuj 100%",
      "loading": "Wczytywanie skoroszytu...",
      "copiedToast": "Skopiowano",
      "chartLabel": "Wykres",
      "errors": {
          "EMPTY_FILE": "Plik jest pusty (0 bajtów). Wybierz prawidłowy plik programu Excel.",
          "CORRUPT_ZIP": "Plik arkusza jest uszkodzony lub obcięty.",
          "ENCRYPTED_FILE": "Skoroszyt jest chroniony hasłem. Usuń szyfrowanie przed wyświetleniem.",
          "UNSUPPORTED_FORMAT": "Nieobsługiwany format pliku. Obsługiwane są tylko pliki Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Plik przekracza bezpieczne limity pamięci (maks. 512 MiB pliku / 8 192 MiB po rozpakowaniu). Podziel skoroszyt na mniejsze pliki lub usuń nieużywane arkusze i wiersze, a następnie otwórz ponownie.",
          "WASM_LOAD_FAILED": "Nie udało się zainicjować modułu WebAssembly.",
          "WASM_TRAPPED": "Błąd silnika podczas odczytu pliku. Silnik został zresetowany; możesz otworzyć inny plik.",
          "FETCH_FAILED": "Nie udało się pobrać arkusza z podanego adresu URL.",
          "XLS_CONVERSION_FAILED": "Nie udało się przekonwertować starszego skoroszytu Excel (.xls).",
          "COPY_FAILED": "Kopiowanie do schowka nie powiodło się. Spróbuj nacisnąć Ctrl+C.",
          "INVALID_SOURCE": "Nieprawidłowe źródło skoroszytu."
      }
  }),
  "cs-CZ": Object.freeze({
      "copy": "Kopírovat",
      "copyShortcut": "Ctrl+C",
      "find": "Najít",
      "findPlaceholder": "Najít v listu...",
      "matchCase": "Rozlišovat malá a velká písmena",
      "prevMatch": "Předchozí výskyt",
      "nextMatch": "Další výskyt",
      "close": "Zavřít",
      "noMatches": "0/0",
      "zoomOut": "Oddálit",
      "zoomIn": "Přiblížit",
      "zoomReset": "Obnovit 100%",
      "loading": "Načítání sešitu...",
      "copiedToast": "Zkopírováno",
      "chartLabel": "Graf",
      "errors": {
          "EMPTY_FILE": "Soubor je prázdný (0 bajtů). Vyberte platný soubor Excel.",
          "CORRUPT_ZIP": "Soubor tabulky je poškozen nebo zkrácen.",
          "ENCRYPTED_FILE": "Sešit je chráněn heslem. Před zobrazením odeberte šifrování.",
          "UNSUPPORTED_FORMAT": "Nepodporovaný formát souboru. Podporovány jsou pouze soubory Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Soubor překračuje bezpečné limity paměti (max. 512 MiB soubor / 8 192 MiB po rozbalení). Rozdělte sešit do menších souborů nebo odstraňte nepoužívané listy a řádky a otevřete jej znovu.",
          "WASM_LOAD_FAILED": "Nepodařilo se inicializovat modul WebAssembly.",
          "WASM_TRAPPED": "Chyba jádra při čtení souboru. Jádro bylo resetováno; můžete otevřít jiný soubor.",
          "FETCH_FAILED": "Nepodařilo se stáhnout tabulku ze zadané adresy URL.",
          "XLS_CONVERSION_FAILED": "Nepodařilo se převést starší sešit Excel (.xls).",
          "COPY_FAILED": "Kopírování do schránky se nezdařilo. Zkuste stisknout Ctrl+C.",
          "INVALID_SOURCE": "Neplatný zdroj sešitu."
      }
  }),
  "ro-RO": Object.freeze({
      "copy": "Copiere",
      "copyShortcut": "Ctrl+C",
      "find": "Găsire",
      "findPlaceholder": "Găsire în foaie...",
      "matchCase": "Potrivire litere mari și mici",
      "prevMatch": "Potrivirea anterioară",
      "nextMatch": "Potrivirea următoare",
      "close": "Închidere",
      "noMatches": "0/0",
      "zoomOut": "Micșorare",
      "zoomIn": "Mărire",
      "zoomReset": "Resetare 100%",
      "loading": "Se încarcă registrul de lucru...",
      "copiedToast": "Copiat",
      "chartLabel": "Diagramă",
      "errors": {
          "EMPTY_FILE": "Fișierul este gol (0 octeți). Selectați un fișier Excel valid.",
          "CORRUPT_ZIP": "Fișierul foii de calcul este deteriorat sau trunchiat.",
          "ENCRYPTED_FILE": "Registrul de lucru este protejat prin parolă. Eliminați criptarea înainte de vizualizare.",
          "UNSUPPORTED_FORMAT": "Format de fișier neacceptat. Sunt acceptate numai fișiere Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Fișierul depășește limitele sigure de memorie (max. 512 MiB fișier / 8.192 MiB decomprimat). Împărțiți registrul de lucru în fișiere mai mici sau eliminați foile/rândurile neutilizate și redeschideți.",
          "WASM_LOAD_FAILED": "Nu s-a putut inițializa modulul WebAssembly.",
          "WASM_TRAPPED": "Eroare de motor la citirea fișierului. Motorul a fost resetat; puteți deschide un alt fișier.",
          "FETCH_FAILED": "Nu s-a putut descărca foaia de calcul de la URL-ul furnizat.",
          "XLS_CONVERSION_FAILED": "Nu s-a putut converti registrul de lucru Excel vechi (.xls).",
          "COPY_FAILED": "Copierea în clipboard a eșuat. Încercați să apăsați Ctrl+C.",
          "INVALID_SOURCE": "Sursă nevalidă a registrului de lucru."
      }
  }),
  "nl-NL": Object.freeze({
      "copy": "Kopiëren",
      "copyShortcut": "Ctrl+C",
      "find": "Zoeken",
      "findPlaceholder": "Zoeken op blad...",
      "matchCase": "Hoofdlettergevoelig",
      "prevMatch": "Vorige overeenkomst",
      "nextMatch": "Volgende overeenkomst",
      "close": "Sluiten",
      "noMatches": "0/0",
      "zoomOut": "Uitzoomen",
      "zoomIn": "Inzoomen",
      "zoomReset": "Herstellen 100%",
      "loading": "Werkmap laden...",
      "copiedToast": "Gekopieerd",
      "chartLabel": "Grafiek",
      "errors": {
          "EMPTY_FILE": "Bestand is leeg (0 bytes). Selecteer een geldig Excel-bestand.",
          "CORRUPT_ZIP": "Het werkbladbestand is beschadigd of afgebroken.",
          "ENCRYPTED_FILE": "Werkmap is beveiligd met een wachtwoord. Verwijder de versleuteling voordat u deze bekijkt.",
          "UNSUPPORTED_FORMAT": "Niet-ondersteund bestandsformaat. Alleen Excel-bestanden (.xlsx, .xls) worden ondersteund.",
          "BUDGET_EXCEEDED": "Bestand overschrijdt de veilige geheugenlimieten (max. 512 MiB bestand / 8.192 MiB uitgepakt). Splits de werkmap in kleinere bestanden of verwijder ongebruikte bladen/rijen en open opnieuw.",
          "WASM_LOAD_FAILED": "Initialiseren van WebAssembly-module mislukt.",
          "WASM_TRAPPED": "Motorfout tijdens het lezen van het bestand. Motor is opnieuw ingesteld; u kunt een ander bestand openen.",
          "FETCH_FAILED": "Downloaden van werkblad vanaf de opgegeven URL is mislukt.",
          "XLS_CONVERSION_FAILED": "Converteren van verouderde Excel-werkmap (.xls) is mislukt.",
          "COPY_FAILED": "Kopiëren naar het klembord is mislukt. Druk op Ctrl+C.",
          "INVALID_SOURCE": "Ongeldige werkmapbron."
      }
  }),
  "sv-SE": Object.freeze({
      "copy": "Kopiera",
      "copyShortcut": "Ctrl+C",
      "find": "Sök",
      "findPlaceholder": "Sök på blad...",
      "matchCase": "Matcha gemener/VERSALER",
      "prevMatch": "Föregående träff",
      "nextMatch": "Nästa träff",
      "close": "Stäng",
      "noMatches": "0/0",
      "zoomOut": "Zooma ut",
      "zoomIn": "Zooma in",
      "zoomReset": "Återställ 100%",
      "loading": "Laddar arbetsbok...",
      "copiedToast": "Kopierat",
      "chartLabel": "Diagram",
      "errors": {
          "EMPTY_FILE": "Filen är tom (0 byte). Välj en giltig Excel-fil.",
          "CORRUPT_ZIP": "Kalkylbladsfilen är skadad eller avbruten.",
          "ENCRYPTED_FILE": "Arbetsboken är lösenordsskyddad. Ta bort krypteringen före visning.",
          "UNSUPPORTED_FORMAT": "Filformatet stöds inte. Endast Excel-filer (.xlsx, .xls) stöds.",
          "BUDGET_EXCEEDED": "Filen överskrider säkra minnesgränser (max 512 MiB fil / 8 192 MiB uppackad). Dela upp arbetsboken i mindre filer eller ta bort oanvända blad/rader och öppna igen.",
          "WASM_LOAD_FAILED": "Misslyckades med att initiera WebAssembly-modul.",
          "WASM_TRAPPED": "Motorfel vid läsning av filen. Motorn återställdes; du kan öppna en annan fil.",
          "FETCH_FAILED": "Misslyckades med att hämta kalkylbladet från angiven URL.",
          "XLS_CONVERSION_FAILED": "Misslyckades med att konvertera äldre Excel-arbetsbok (.xls).",
          "COPY_FAILED": "Kopiering till urklipp misslyckades. Försök trycka på Ctrl+C.",
          "INVALID_SOURCE": "Ogiltig arbetsbokskälla."
      }
  }),
  "da-DK": Object.freeze({
      "copy": "Kopiér",
      "copyShortcut": "Ctrl+C",
      "find": "Søg",
      "findPlaceholder": "Søg i ark...",
      "matchCase": "Forskel på store og små bogstaver",
      "prevMatch": "Forrige forekomst",
      "nextMatch": "Næste forekomst",
      "close": "Luk",
      "noMatches": "0/0",
      "zoomOut": "Zoom ud",
      "zoomIn": "Zoom ind",
      "zoomReset": "Nulstil 100%",
      "loading": "Indlæser projektmappe...",
      "copiedToast": "Kopieret",
      "chartLabel": "Diagram",
      "errors": {
          "EMPTY_FILE": "Filen er tom (0 byte). Vælg en gyldig Excel-fil.",
          "CORRUPT_ZIP": "Regnearksfilen er beskadiget eller afkortet.",
          "ENCRYPTED_FILE": "Projektmappen er adgangskodebeskyttet. Fjern kryptering før visning.",
          "UNSUPPORTED_FORMAT": "Ikke-understøttet filformat. Kun Excel-filer (.xlsx, .xls) understøttes.",
          "BUDGET_EXCEEDED": "Filen overskrider sikre hukommelsesgrænser (maks. 512 MiB fil / 8.192 MiB udpakket). Opdel projektmappen i mindre filer, eller fjern ubrugte ark/rækker, og åbn igen.",
          "WASM_LOAD_FAILED": "Kunne ikke initialisere WebAssembly-modul.",
          "WASM_TRAPPED": "Motorfejl under læsning af fil. Motoren blev nulstillet; du kan åbne en anden fil.",
          "FETCH_FAILED": "Kunne ikke hente regneark fra den angivne URL.",
          "XLS_CONVERSION_FAILED": "Kunne ikke konvertere ældre Excel-projektmappe (.xls).",
          "COPY_FAILED": "Kopiering til udklipsholder mislykkedes. Prøv at trykke på Ctrl+C.",
          "INVALID_SOURCE": "Ugyldig projektmappekilde."
      }
  }),
  "hu-HU": Object.freeze({
      "copy": "Másolás",
      "copyShortcut": "Ctrl+C",
      "find": "Keresés",
      "findPlaceholder": "Keresés a munkalapon...",
      "matchCase": "Kis- és nagybetűk megkülönböztetése",
      "prevMatch": "Előző egyezés",
      "nextMatch": "Következő egyezés",
      "close": "Bezárás",
      "noMatches": "0/0",
      "zoomOut": "Kicsinyítés",
      "zoomIn": "Nagyítás",
      "zoomReset": "Visszaállítás 100%",
      "loading": "Munkafüzet betöltése...",
      "copiedToast": "Másolva",
      "chartLabel": "Diagram",
      "errors": {
          "EMPTY_FILE": "A fájl üres (0 bájt). Válasszon egy érvényes Excel-fájlt.",
          "CORRUPT_ZIP": "A táblázatfájl sérült vagy csonka.",
          "ENCRYPTED_FILE": "A munkafüzet jelszóval védett. Megtekintés előtt távolítsa el a titkosítást.",
          "UNSUPPORTED_FORMAT": "Nem támogatott fájlformátum. Csak Excel-fájlok (.xlsx, .xls) támogatottak.",
          "BUDGET_EXCEEDED": "A fájl meghaladja a biztonságos memóriakorlátokat (max. 512 MiB fájl / 8 192 MiB kicsomagolva). Ossza fel a munkafüzetet kisebb fájlokra, vagy távolítsa el a nem használt lapokat/sorokat, majd nyissa meg újra.",
          "WASM_LOAD_FAILED": "A WebAssembly modul inicializálása sikertelen.",
          "WASM_TRAPPED": "Motorhiba a fájl olvasása közben. A motor alaphelyzetbe állt; megnyithat egy másik fájlt.",
          "FETCH_FAILED": "Nem sikerült letölteni a táblázatot a megadott URL-címről.",
          "XLS_CONVERSION_FAILED": "Nem sikerült konvertálni a régi Excel-munkafüzetet (.xls).",
          "COPY_FAILED": "A vágólapra másolás sikertelen. Próbálja megnyomni a Ctrl+C billentyűkombinációt.",
          "INVALID_SOURCE": "Érvénytelen munkafüzet-forrás."
      }
  }),
  "el-GR": Object.freeze({
      "copy": "Αντιγραφή",
      "copyShortcut": "Ctrl+C",
      "find": "Εύρεση",
      "findPlaceholder": "Εύρεση στο φύλλο...",
      "matchCase": "Διάκριση πεζών-κεφαλαίων",
      "prevMatch": "Προηγούμενη αντιστοιχία",
      "nextMatch": "Επόμενη αντιστοιχία",
      "close": "Κλείσιμο",
      "noMatches": "0/0",
      "zoomOut": "Σμίκρυνση",
      "zoomIn": "Μεγέθυνση",
      "zoomReset": "Επαναφορά 100%",
      "loading": "Φόρτωση βιβλίου εργασίας...",
      "copiedToast": "Αντιγράφηκε",
      "chartLabel": "Γράφημα",
      "errors": {
          "EMPTY_FILE": "Το αρχείο είναι κενό (0 byte). Επιλέξτε ένα έγκυρο αρχείο Excel.",
          "CORRUPT_ZIP": "Το αρχείο υπολογιστικού φύλλου είναι κατεστραμμένο ή ελλιπές.",
          "ENCRYPTED_FILE": "Το βιβλίο εργασίας προστατεύεται με κωδικό πρόσβασης. Καταργήστε την κρυπτογράφηση πριν από την προβολή.",
          "UNSUPPORTED_FORMAT": "Μη υποστηριζόμενη μορφή αρχείου. Υποστηρίζονται μόνο αρχεία Excel (.xlsx, .xls).",
          "BUDGET_EXCEEDED": "Το αρχείο υπερβαίνει τα ασφαλή όρια μνήμης (μέγ. 512 MiB αρχείο / 8.192 MiB αποσυμπιεσμένο). Χωρίστε το βιβλίο εργασίας σε μικρότερα αρχεία ή καταργήστε αχρησιμοποίητα φύλλα/γραμμές και ανοίξτε το ξανά.",
          "WASM_LOAD_FAILED": "Αποτυχία αρχικοποίησης μονάδας WebAssembly.",
          "WASM_TRAPPED": "Σφάλμα μηχανής κατά την ανάγνωση του αρχείου. Έγινε επαναφορά της μηχανής· μπορείτε να ανοίξετε άλλο αρχείο.",
          "FETCH_FAILED": "Αποτυχία λήψης του υπολογιστικού φύλλου από την παρεχόμενη διεύθυνση URL.",
          "XLS_CONVERSION_FAILED": "Αποτυχία μετατροπής παλαιού βιβλίου εργασίας Excel (.xls).",
          "COPY_FAILED": "Αποτυχία αντιγραφής στο πρόχειρο. Δοκιμάστε να πατήσετε Ctrl+C.",
          "INVALID_SOURCE": "Μη έγκυρη προέλευση βιβλίου εργασίας."
      }
  }),
  "ar-SA": Object.freeze({
      "copy": "نسخ",
      "copyShortcut": "Ctrl+C",
      "find": "بحث",
      "findPlaceholder": "بحث في الورقة...",
      "matchCase": "مطابقة حالة الأحرف",
      "prevMatch": "المطابقة السابقة",
      "nextMatch": "المطابقة التالية",
      "close": "إغلاق",
      "noMatches": "0/0",
      "zoomOut": "تصغير",
      "zoomIn": "تكبير",
      "zoomReset": "إعادة تعيين 100%",
      "loading": "جارٍ تحميل المصنف...",
      "copiedToast": "تم النسخ",
      "chartLabel": "مخطط",
      "errors": {
          "EMPTY_FILE": "الملف فارغ (0 بايت). حدد ملف Excel صالحاً.",
          "CORRUPT_ZIP": "ملف جدول البيانات تالف أو مبتور.",
          "ENCRYPTED_FILE": "المصنف محمي بكلمة مرور. أزل التشفير قبل العرض.",
          "UNSUPPORTED_FORMAT": "تنسيق الملف غير مدعوم. يتم دعم ملفات Excel (.xlsx، .xls) فقط.",
          "BUDGET_EXCEEDED": "يتجاوز الملف حدود الذاكرة الآمنة (الحد الأقصى 512 MiB للملف / 8,192 MiB بعد فك الضغط). قسّم المصنف إلى ملفات أصغر أو أزل الأوراق/الصفوف غير المستخدمة ثم أعد فتحه.",
          "WASM_LOAD_FAILED": "فشل تهيئة وحدة WebAssembly.",
          "WASM_TRAPPED": "حدث خطأ في المحرك أثناء قراءة الملف. تمت إعادة تعيين المحرك؛ يمكنك فتح ملف آخر.",
          "FETCH_FAILED": "فشل تنزيل جدول البيانات من الرابط المحدد.",
          "XLS_CONVERSION_FAILED": "فشل تحويل مصنف Excel القديم (.xls).",
          "COPY_FAILED": "فشل النسخ إلى الحافظة. جرّب الضغط على Ctrl+C.",
          "INVALID_SOURCE": "مصدر المصنف غير صالح."
      }
  }),
  "fa-IR": Object.freeze({
      "copy": "کپی",
      "copyShortcut": "Ctrl+C",
      "find": "یافتن",
      "findPlaceholder": "یافتن در کاربرگ...",
      "matchCase": "تطابق حروف بزرگ و کوچک",
      "prevMatch": "مورد قبلی",
      "nextMatch": "مورد بعدی",
      "close": "بستن",
      "noMatches": "0/0",
      "zoomOut": "کوچک‌نمایی",
      "zoomIn": "بزرگ‌نمایی",
      "zoomReset": "بازنشانی 100%",
      "loading": "در حال بارگذاری کارپوشه...",
      "copiedToast": "کپی شد",
      "chartLabel": "نمودار",
      "errors": {
          "EMPTY_FILE": "فایل خالی است (0 بایت). یک فایل معتبر Excel انتخاب کنید.",
          "CORRUPT_ZIP": "فایل صفحه‌گسترده خراب یا ناقص است.",
          "ENCRYPTED_FILE": "کارپوشه با رمز عبور محافظت شده است. پیش از نمایش، رمزگذاری را بردارید.",
          "UNSUPPORTED_FORMAT": "قالب فایل پشتیبانی نمی‌شود. فقط فایل‌های Excel (.xlsx، .xls) پشتیبانی می‌شوند.",
          "BUDGET_EXCEEDED": "فایل از محدودیت امن حافظه فراتر می‌رود (حداکثر 512 MiB برای فایل / 8,192 MiB پس از استخراج). کارپوشه را به فایل‌های کوچک‌تر تقسیم کنید یا کاربرگ‌ها/ردیف‌های بلااستفاده را حذف کرده و دوباره باز کنید.",
          "WASM_LOAD_FAILED": "راه‌اندازی ماژول WebAssembly ناموفق بود.",
          "WASM_TRAPPED": "خطای موتور هنگام خواندن فایل رخ داد. موتور بازنشانی شد؛ می‌توانید فایل دیگری باز کنید.",
          "FETCH_FAILED": "بارگیری صفحه‌گسترده از نشانی ارائه‌شده ناموفق بود.",
          "XLS_CONVERSION_FAILED": "تبدیل کارپوشه قدیمی Excel (.xls) ناموفق بود.",
          "COPY_FAILED": "کپی در حافظه موقت ناموفق بود. کلید Ctrl+C را امتحان کنید.",
          "INVALID_SOURCE": "منبع کارپوشه نامعتبر است."
      }
  }),
  "he-IL": Object.freeze({
      "copy": "העתק",
      "copyShortcut": "Ctrl+C",
      "find": "חיפוש",
      "findPlaceholder": "חפש בגיליון...",
      "matchCase": "התאם רישיות",
      "prevMatch": "התאמה קודמת",
      "nextMatch": "התאמה הבאה",
      "close": "סגור",
      "noMatches": "0/0",
      "zoomOut": "הקטן תצוגה",
      "zoomIn": "הגדל תצוגה",
      "zoomReset": "אפס ל-100%",
      "loading": "טוען חוברת עבודה...",
      "copiedToast": "הועתק",
      "chartLabel": "תרשים",
      "errors": {
          "EMPTY_FILE": "הקובץ ריק (0 בתים). בחר קובץ Excel חוקי.",
          "CORRUPT_ZIP": "קובץ הגיליון האלקטרוני פגום או קטוע.",
          "ENCRYPTED_FILE": "חוברת העבודה מוגנת בסיסמה. הסר את ההצפנה לפני הצפייה.",
          "UNSUPPORTED_FORMAT": "תבנית קובץ אינה נתמכת. נתמכים קובצי Excel (.xlsx, .xls) בלבד.",
          "BUDGET_EXCEEDED": "הקובץ חורג ממגבלות הזיכרון הבטוחות (מקסימום 512 MiB לקובץ / 8,192 MiB לאחר פריסה). פצל את חוברת העבודה לקבצים קטנים יותר או הסר גיליונות/שורות שאינם בשימוש ופתח שוב.",
          "WASM_LOAD_FAILED": "אתחול מודול WebAssembly נכשל.",
          "WASM_TRAPPED": "תקלת מנוע בעת קריאת הקובץ. המנוע אופס; ניתן לפתוח קובץ אחר.",
          "FETCH_FAILED": "הורדת הגיליון האלקטרוני מהכתובת שסופקה נכשלה.",
          "XLS_CONVERSION_FAILED": "המרת חוברת עבודה ישנה של Excel (.xls) נכשלה.",
          "COPY_FAILED": "ההעתקה ללוח נכשלה. נסה להקיש Ctrl+C.",
          "INVALID_SOURCE": "מקור חוברת העבודה אינו חוקי."
      }
  }),
  "tr-TR": Object.freeze({
      "copy": "Kopyala",
      "copyShortcut": "Ctrl+C",
      "find": "Bul",
      "findPlaceholder": "Sayfada bul...",
      "matchCase": "Büyük/küçük harf eşleştir",
      "prevMatch": "Önceki eşleşme",
      "nextMatch": "Sonraki eşleşme",
      "close": "Kapat",
      "noMatches": "0/0",
      "zoomOut": "Uzaklaştır",
      "zoomIn": "Yakınlaştır",
      "zoomReset": "100% Sıfırla",
      "loading": "Çalışma kitabı yükleniyor...",
      "copiedToast": "Kopyalandı",
      "chartLabel": "Grafik",
      "errors": {
          "EMPTY_FILE": "Dosya boş (0 bayt). Geçerli bir Excel dosyası seçin.",
          "CORRUPT_ZIP": "Elektronik tablo dosyası bozuk veya eksik.",
          "ENCRYPTED_FILE": "Çalışma kitabı parola korumalı. Görüntülemeden önce şifrelemeyi kaldırın.",
          "UNSUPPORTED_FORMAT": "Desteklenmeyen dosya biçimi. Yalnızca Excel (.xlsx, .xls) dosyaları desteklenir.",
          "BUDGET_EXCEEDED": "Dosya güvenli bellek sınırlarını aşıyor (en fazla 512 MiB dosya / 8,192 MiB açılmış). Çalışma kitabını daha küçük dosyalara bölün veya kullanılmayan sayfaları/satırları kaldırıp yeniden açın.",
          "WASM_LOAD_FAILED": "WebAssembly modülü başlatılamadı.",
          "WASM_TRAPPED": "Dosya okunurken motor hatası oluştu. Motor sıfırlandı; başka bir dosya açabilirsiniz.",
          "FETCH_FAILED": "Belirtilen URL'den elektronik tablo indirilemedi.",
          "XLS_CONVERSION_FAILED": "Eski Excel (.xls) çalışma kitabı dönüştürülemedi.",
          "COPY_FAILED": "Panoya kopyalanamadı. Ctrl+C tuşlarına basmayı deneyin.",
          "INVALID_SOURCE": "Geçersiz çalışma kitabı kaynağı."
      }
  }),
});

const PRIMARY_TO_LOCALE: Readonly<Record<string, ResolvedViewerLocale>> = Object.freeze({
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

function matchViewerLocale(raw?: string | null): ResolvedViewerLocale | null {
  if (!raw || typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (trimmed.length < 2) return null;
  const parts = trimmed.toLowerCase().replace(/_/g, '-').split('-');
  const primary = parts[0] ?? '';
  if (primary === 'zh') {
    const second = parts[1] ?? '';
    const third = parts[2] ?? '';
    if (
      second === 'tw' ||
      second === 'hk' ||
      second === 'mo' ||
      second === 'hant' ||
      third === 'tw' ||
      third === 'hk' ||
      third === 'mo'
    ) {
      return 'zh-TW';
    }
    return 'zh-CN';
  }
  return PRIMARY_TO_LOCALE[primary] ?? null;
}

export function detectViewerBrowserLocale(
  nav: { readonly languages?: readonly string[]; readonly language?: string } | undefined =
    typeof navigator !== 'undefined' ? navigator : undefined,
): ResolvedViewerLocale {
  if (nav) {
    if (Array.isArray(nav.languages)) {
      for (const candidate of nav.languages) {
        const matched = matchViewerLocale(candidate);
        if (matched) return matched;
      }
    }
    if (typeof nav.language === 'string') {
      const matched = matchViewerLocale(nav.language);
      if (matched) return matched;
    }
  }
  return 'en-US';
}

export function resolveViewerLocale(locale?: ViewerLocale): ResolvedViewerLocale {
  if (typeof locale === 'string' && locale.trim().length > 0) {
    return matchViewerLocale(locale) ?? 'en-US';
  }
  return detectViewerBrowserLocale();
}

export function getViewerStrings(locale?: ViewerLocale): ViewerStrings {
  const resolved = resolveViewerLocale(locale);
  if (resolved === 'vi-VN') return VI_VN;
  if (resolved === 'zh-CN') return ZH_CN;
  if (resolved === 'en-US') return EN_US;
  return EXTRA_LOCALES[resolved] ?? EN_US;
}

const IS_APPLE = typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform ?? '');

/** Writes `Ctrl+C` as `⌘C` on Apple devices. */
export function shortcutText(text: string): string {
  return IS_APPLE ? text.replaceAll('Ctrl+', '⌘') : text;
}
