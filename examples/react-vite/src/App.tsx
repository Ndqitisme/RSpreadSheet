import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type ChangeEvent,
  type CSSProperties,
  type RefObject,
} from 'react';
import { WasmBackendAdapter, detectSpreadsheetFormat } from '@rspreadsheet/core';
import {
  RSpreadsheet,
  useRSpreadsheet,
  useSheetSelection,
  type CellChangeEvent,
  type RSpreadsheetErrorEvent,
  type RSpreadsheetHandle,
  type RSpreadsheetLocale,
  type ThemePreference,
} from '@rspreadsheet/react';
import { WorkbookEngine, loadWasmModule } from '@rspreadsheet/wasm';

const SAMPLE_ROWS: readonly (readonly string[])[] = [
  ['Mã vật tư', 'Hạng mục', 'Nhóm', 'Khối lượng', 'Đơn giá', 'Thành tiền'],
  ['VT-01', 'Bê tông C30', 'Kết cấu', '45', '1350000', '=D2*E2'],
  ['VT-02', 'Thép D16 CB400-V', 'Kết cấu', '12', '15800000', '=D3*E3'],
  ['VT-03', 'Gạch ống Tuynel', 'Hoàn thiện', '8500', '1450', '=D4*E4'],
  ['VT-04', 'Sơn nội thất', 'Hoàn thiện', '30', '890000', '=D5*E5'],
  ['', '', 'Tổng cộng', '=SUM(D2:D5)', '', '=SUM(F2:F5)'],
];

function seedInitialData(backend: WasmBackendAdapter): void {
  const now = Date.now();
  for (let r = 0; r < SAMPLE_ROWS.length; r += 1) {
    const row = SAMPLE_ROWS[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c += 1) {
      const value = row[c];
      if (value) {
        backend.setCellInput(0, r, c, value, now);
      }
    }
  }
  backend.setCellInput(0, 0, 7, 'XLOOKUP · Tra giá', now);
  backend.setCellInput(0, 1, 7, 'VT-02', now);
  backend.setCellInput(0, 1, 8, '=XLOOKUP(H2,A2:A5,E2:E5,0)', now);
  backend.setCellInput(0, 3, 7, 'GROUPBY · Theo nhóm', now);
  backend.setCellInput(0, 4, 7, '=GROUPBY(C2:C5,F2:F5,SUM)', now);
}

function downloadBlob(bytes: Uint8Array, fileName: string, mimeType: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

const shellStyle: CSSProperties = {
  display: 'flex',
  flexDirection: 'column',
  width: '100vw',
  height: '100vh',
  margin: 0,
  fontFamily: 'var(--rs-font-ui, "Segoe UI", system-ui, sans-serif)',
  background: 'var(--rs-bg-page, #faf8f5)',
  color: 'var(--rs-text-primary, #22252a)',
};

const toolbarStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: 10,
  padding: '8px 14px',
  borderBottom: '1px solid var(--rs-border, #e8e4de)',
  background: 'var(--rs-bg-surface, #ffffff)',
  color: 'var(--rs-text-primary, #22252a)',
  flexWrap: 'wrap',
};

const groupStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 8,
  flexWrap: 'wrap',
};

const buttonStyle: CSSProperties = {
  border: '1px solid var(--rs-border-strong, #d8d2c9)',
  background: 'var(--rs-bg-surface, #ffffff)',
  color: 'var(--rs-text-primary, #22252a)',
  borderRadius: 6,
  padding: '5px 10px',
  fontSize: 13,
  cursor: 'pointer',
};

export function App() {
  const { ref, api } = useRSpreadsheet();
  const selection = useSheetSelection(ref);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [backend, setBackend] = useState<WasmBackendAdapter | undefined>(undefined);
  const [theme, setTheme] = useState<ThemePreference>('light');
  const [locale, setLocale] = useState<RSpreadsheetLocale>('vi-VN');
  const [status, setStatus] = useState<string>('Đang nạp @rspreadsheet/wasm...');
  const [lastEdit, setLastEdit] = useState<string>('');

  useEffect(() => {
    let disposed = false;
    let createdBackend: WasmBackendAdapter | null = null;

    async function initEngine(): Promise<void> {
      const adapter = new WasmBackendAdapter({
        localeId: 'vi-VN',
        wasmModule: () => loadWasmModule(),
        xlsLazyLoader: async (ole2Bytes: Uint8Array) => {
          const xlsMod = await import('@rspreadsheet/wasm-xls');
          const bytes = await xlsMod.convertXlsToXlsx(ole2Bytes);
          return { kind: 'xlsx-bytes', bytes };
        },
      });
      await adapter.init();
      if (disposed) {
        adapter.dispose();
        return;
      }
      seedInitialData(adapter);
      createdBackend = adapter;
      setBackend(adapter);
      setStatus(
        `WASM sẵn sàng (${WorkbookEngine.supported_function_count()} hàm Excel 365 · .xls tải lười).`,
      );
    }

    initEngine().catch((err: unknown) => {
      if (!disposed) {
        setStatus(`Lỗi nạp WASM: ${err instanceof Error ? err.message : String(err)}`);
      }
    });

    return () => {
      disposed = true;
      createdBackend?.dispose();
    };
  }, []);

  const handleFileChange = useCallback(
    async (event: ChangeEvent<HTMLInputElement>) => {
      const file = event.target.files?.[0];
      event.target.value = '';
      if (!file) return;

      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const detected = detectSpreadsheetFormat(bytes);
        await api.loadBytes(bytes, false);
        setStatus(`Đã mở "${file.name}" (${detected.toUpperCase()}, ${bytes.byteLength} byte).`);
      } catch (err: unknown) {
        setStatus(`Không mở được tệp: ${err instanceof Error ? err.message : String(err)}`);
      }
    },
    [api],
  );

  const handleExportXlsx = useCallback(async () => {
    try {
      const bytes = await api.saveXlsx();
      downloadBlob(
        bytes,
        'rspreadsheet-react-export.xlsx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      setStatus(`Đã xuất rspreadsheet-react-export.xlsx (${bytes.byteLength} byte).`);
    } catch (err: unknown) {
      setStatus(`Lỗi xuất .xlsx: ${err instanceof Error ? err.message : String(err)}`);
    }
  }, [api]);

  const handleExportCsv = useCallback(async () => {
    try {
      const bytes = await api.saveCsv(undefined, 0x2c, true);
      downloadBlob(bytes, 'rspreadsheet-react-export.csv', 'text/csv;charset=utf-8');
      setStatus(`Đã xuất rspreadsheet-react-export.csv (${bytes.byteLength} byte).`);
    } catch (err: unknown) {
      setStatus(`Lỗi xuất .csv: ${err instanceof Error ? err.message : String(err)}`);
    }
  }, [api]);

  const handleCycleTheme = useCallback(() => {
    setTheme((prev) => (prev === 'light' ? 'dark' : prev === 'dark' ? 'auto' : 'light'));
  }, []);

  const handleToggleLocale = useCallback(() => {
    setLocale((prev) => (prev === 'vi-VN' ? 'en-US' : 'vi-VN'));
  }, []);

  const handleCellChange = useCallback((event: CellChangeEvent) => {
    if (event.row !== undefined && event.col !== undefined) {
      setLastEdit(`Ô R${event.row + 1}C${event.col + 1} (${event.kind})`);
    }
  }, []);

  const handleError = useCallback((event: RSpreadsheetErrorEvent) => {
    setStatus(`Lỗi [${event.source}]: ${event.message}`);
  }, []);

  const handleReady = useCallback((_handle: RSpreadsheetHandle) => {
    // Ready hook fired once `<r-spreadsheet>` mounts
  }, []);

  return (
    <div style={shellStyle} data-rs-theme={theme === 'dark' ? 'dark' : 'light'}>
      <header style={toolbarStyle}>
        <div style={groupStyle}>
          <strong>RSpreadsheet · React + Vite</strong>
          <span style={{ fontSize: 12, opacity: 0.8 }}>
            Vùng chọn: {selection.sheetName || 'Sheet1'}!{selection.addressLabel || 'A1'}
          </span>
          {lastEdit ? (
            <span style={{ fontSize: 12, opacity: 0.75 }}>· Sửa gần nhất: {lastEdit}</span>
          ) : null}
        </div>

        <div style={groupStyle}>
          <input
            ref={fileInputRef}
            type="file"
            accept=".csv,.tsv,.xls,.xlsx"
            hidden
            onChange={(e) => void handleFileChange(e)}
          />
          <button
            type="button"
            style={buttonStyle}
            onClick={() => fileInputRef.current?.click()}
          >
            Nhập .csv / .xls / .xlsx
          </button>
          <button
            type="button"
            style={{ ...buttonStyle, background: '#1d6ad0', borderColor: '#1d6ad0', color: '#fff' }}
            onClick={() => void handleExportXlsx()}
          >
            Xuất .xlsx
          </button>
          <button type="button" style={buttonStyle} onClick={() => void handleExportCsv()}>
            Xuất .csv
          </button>
          <button type="button" style={buttonStyle} onClick={() => api.undo()}>
            Hoàn tác
          </button>
          <button type="button" style={buttonStyle} onClick={() => api.redo()}>
            Làm lại
          </button>
          <button type="button" style={buttonStyle} onClick={() => api.openPrintPreview()}>
            Xem in
          </button>
          <button type="button" style={buttonStyle} onClick={handleToggleLocale}>
            Locale: {locale}
          </button>
          <button type="button" style={buttonStyle} onClick={handleCycleTheme}>
            Theme: {theme}
          </button>
        </div>
      </header>

      <div
        style={{
          padding: '5px 14px',
          fontSize: 12,
          borderBottom: '1px solid var(--rs-border, #e8e4de)',
          background: 'var(--rs-bg-subtle, #fbfaf8)',
          color: 'var(--rs-text-secondary, #565b62)',
        }}
        role="status"
      >
        {status}
      </div>

      <main style={{ flex: '1 1 auto', minHeight: 0 }}>
        <RSpreadsheet
          ref={ref as RefObject<RSpreadsheetHandle>}
          backend={backend}
          theme={theme}
          locale={locale}
          mode="sheet"
          style={{ width: '100%', height: '100%' }}
          onCellChange={handleCellChange}
          onError={handleError}
          onReady={handleReady}
        />
      </main>
    </div>
  );
}
