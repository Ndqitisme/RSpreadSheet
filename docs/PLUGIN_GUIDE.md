# Hướng dẫn Phát triển Plugin (`@rspreadsheet/plugin-sdk`)

`@rspreadsheet/plugin-sdk` là gói TypeScript không phụ thuộc ngoài, cung cấp đúng **5 điểm mở rộng** chuẩn hóa cùng `PluginRegistry` kiểm định **SemVer 2.0.0**, kiểm tra xung đột nguyên tử (atomic rollback) và cách ly lỗi để một plugin lỗi không bao giờ làm sập bảng tính.

- Phiên bản API hiện tại của SDK: `PLUGIN_SDK_API_VERSION = "1.0.0"`.
- Mọi plugin đều kế thừa `BasePlugin` (`PluginManifest` + `PluginLifecycle`) với trường phân loại `kind`.

---

## 1. Hợp đồng Manifest, SemVer 2.0.0 & Vòng đời

Mọi plugin phải khai báo `PluginManifest`:

```ts
interface PluginManifest {
  readonly id: string;          // /^[a-z0-9][a-z0-9._-]{0,63}$/i, ví dụ "acme.erp-functions"
  readonly name: string;
  readonly version: string;     // SemVer 2.0.0 nghiêm ngặt, ví dụ "1.2.0"
  readonly apiVersion: string;  // Dải SemVer tương thích với host, ví dụ "^1.0.0"
  readonly description?: string;
  readonly author?: string;
  readonly license?: string;
}
```

### Quy tắc đăng ký của `PluginRegistry.register(plugin)`

1. **Kiểm định Manifest & SemVer:** Sai định dạng `id` / `version` ném `PluginRegistryError('INVALID_MANIFEST', ...)`; `apiVersion` không khớp `hostApiVersion` (`"1.0.0"`) qua `satisfiesSemVerRange` ném `PluginRegistryError('INCOMPATIBLE_API', ...)`.
2. **Kiểm tra xung đột nguyên tử:** Trùng `plugin.id`, trùng tên hàm tùy chỉnh, trùng ID nút toolbar / context menu / side panel / status bar / locale / theme / `protocolId` sẽ ném `PluginRegistryError('CONFLICT', ...)` mà không làm thay đổi trạng thái registry.
3. **Vòng đời `activate(ctx)` đồng bộ & cách ly lỗi:** `activate(ctx)` phải chạy **đồng bộ** (nếu trả về Promise/thenable hoặc ném ngoại lệ, registry tự rollback toàn bộ đóng góp của plugin, phát sự kiện `'error'` với mã `'ACTIVATION_FAILED'` và trả về `{ ok: false, pluginId, error }`).
4. **Dọn dẹp `deactivate()`:** Khi gọi `registry.unregister(pluginId)`, toàn bộ đóng góp bị gỡ trước khi chạy `deactivate()` trong ranh giới bắt lỗi.

---

## 2. Năm Điểm Mở rộng Chính thức

### 2.1. `CustomFunctionPlugin` (`kind: 'custom-function'`)

Đăng ký hàm tính toán đồng bộ hoặc bất đồng bộ (`isAsync: true`) kèm tài liệu gợi ý đa ngôn ngữ trên thanh công thức. Tên hàm phải khớp `/^[A-Z_][A-Z0-9_.]*$/` (không phân biệt hoa thường khi người dùng gõ).

```ts
import type { CustomFunctionPlugin } from '@rspreadsheet/plugin-sdk';

export const vatFunctionsPlugin: CustomFunctionPlugin = {
  id: 'vn.accounting.vat',
  name: 'Hàm thuế GTGT Việt Nam',
  version: '1.0.0',
  apiVersion: '^1.0.0',
  kind: 'custom-function',
  functions: [
    {
      name: 'VAT_TOTAL',
      category: 'Kế toán',
      summary: 'Tính tổng tiền sau thuế GTGT',
      syntax: 'VAT_TOTAL(amount, [rate])',
      examples: ['=VAT_TOTAL(1000000, 0.08)'],
      parameters: [
        { name: 'amount', description: 'Giá trị trước thuế', type: 'number' },
        { name: 'rate', description: 'Thuế suất (mặc định 0.1)', type: 'number', optional: true },
      ],
      returnType: 'number',
      i18n: {
        'en-US': {
          summary: 'Computes gross amount including VAT',
          paramDescriptions: ['Net amount before tax', 'VAT rate (default 0.1)'],
        },
      },
      evaluate(args) {
        const amount = typeof args[0] === 'number' ? args[0] : Number(args[0]);
        const rate = args[1] === undefined || args[1] === null ? 0.1 : Number(args[1]);
        if (!Number.isFinite(amount) || !Number.isFinite(rate)) {
          return { error: '#VALUE!', message: 'Tham số phải là số hợp lệ.' };
        }
        return amount * (1 + rate);
      },
    },
  ],
};
```

---

### 2.2. `CellDecoratorPlugin` (`kind: 'cell-decorator'`)

Thay đổi hiển thị từng ô ở tầng vẽ (view-only, tương đương `ICellLookProvider`): **không** thay đổi giá trị ô, **không** ảnh hưởng tệp `.xlsx` xuất ra hay lịch sử Undo. Hỗ trợ `priority` (số nhỏ chạy trước, số lớn ghi đè sau) và vẽ tùy biến trên `DecoratorCanvasContext` khi `look.hasDecoration = true`.

```ts
import type { CellDecoratorPlugin } from '@rspreadsheet/plugin-sdk';

export const negativeHighlightDecorator: CellDecoratorPlugin = {
  id: 'acme.negative-badge',
  name: 'Cảnh báo số âm',
  version: '1.0.0',
  apiVersion: '^1.0.0',
  kind: 'cell-decorator',
  priority: 10,
  getLook(ctx) {
    if (typeof ctx.value === 'number' && ctx.value < 0) {
      return {
        textColor: ctx.themeMode === 'dark' ? '#FCA5A5' : '#B91C1C',
        addFontStyles: { bold: true },
        hasDecoration: true,
        textIndentLeft: 10,
        decorationTag: 'negative',
      };
    }
    return null;
  },
  paintDecoration(canvas, cellRect, ctx) {
    canvas.save();
    canvas.fillStyle = ctx.themeMode === 'dark' ? '#F87171' : '#DC2626';
    canvas.beginPath();
    canvas.arc(cellRect.x + 6, cellRect.y + cellRect.height / 2, 3, 0, Math.PI * 2);
    canvas.fill();
    canvas.restore();
  },
};
```

---

### 2.3. `UiSlotPlugin` (`kind: 'ui-slot'`)

Chèn phần tử vào 4 vị trí giao diện của `<r-spreadsheet>`: `toolbarItems`, `contextMenuItems` (`target: 'cell' | 'row-header' | 'col-header' | 'sheet-tab'`), `sidePanels` (`position: 'left' | 'right'`), và `statusBarWidgets` (`align: 'left' | 'right'`).

```ts
import type { UiSlotPlugin } from '@rspreadsheet/plugin-sdk';

export const auditSlotPlugin: UiSlotPlugin = {
  id: 'acme.audit-slots',
  name: 'Thanh công cụ kiểm toán',
  version: '1.0.0',
  apiVersion: '^1.0.0',
  kind: 'ui-slot',
  toolbarItems: [
    {
      id: 'acme.print-quick',
      label: 'In báo cáo',
      group: 'export',
      order: 10,
      tooltip: 'Mở nhanh xem trước trang in vector',
      onExecute(ctx) {
        return ctx.executeCommand('print');
      },
    },
  ],
  contextMenuItems: [
    {
      id: 'acme.undo-cell',
      label: 'Hoàn tác thao tác gần nhất',
      target: 'cell',
      group: 'edit',
      onExecute(ctx) {
        return ctx.executeCommand('undo');
      },
    },
  ],
  statusBarWidgets: [
    {
      id: 'acme.active-coord',
      align: 'right',
      order: 20,
      render(ctx) {
        return {
          text: `R${ctx.activeCell.row + 1}C${ctx.activeCell.col + 1}`,
          tone: 'neutral',
          tabularNums: true,
        };
      },
    },
  ],
};
```

---

### 2.4. `LocaleThemePlugin` (`kind: 'locale-theme'`)

Bổ sung định nghĩa vùng miền (`LocaleSpec` với dấu phân tách số, tiền tệ, thứ tự ngày, định dạng SSF tùy chỉnh `CustomNumberFormatRule`) và chủ đề ghi đè màu Canvas / biến CSS `--rs-*` (`ThemeOverrideSpec`).

```ts
import type { LocaleThemePlugin } from '@rspreadsheet/plugin-sdk';

export const corporateThemePlugin: LocaleThemePlugin = {
  id: 'acme.jp-theme',
  name: 'Locale ja-JP & Slate Light',
  version: '1.0.0',
  apiVersion: '^1.0.0',
  kind: 'locale-theme',
  locales: [
    {
      id: 'ja-JP',
      displayName: '日本語 (日本)',
      decimalSeparator: '.',
      groupSeparator: ',',
      listSeparator: ',',
      currencySymbol: '¥',
      currencyPosition: 'prefix',
      dateOrder: 'ymd',
      dateSeparator: '/',
      customFormats: [
        { id: 'jpy', label: 'JPY', formatCode: '¥#,##0', category: 'currency' },
      ],
    },
  ],
  themes: [
    {
      id: 'acme-slate-light',
      displayName: 'Corporate Slate Light',
      baseMode: 'light',
      canvasTokens: {
        selectionBorder: '#0F766E',
      },
      cssVariables: {
        '--rs-accent': '#0F766E',
      },
    },
  ],
};
```

---

### 2.5. `SyncAdapterPlugin` (`kind: 'sync-adapter'`)

Cho phép thay thế hoặc bổ sung tầng vận chuyển đồng bộ CRDT (mặc định LAN WebSocket là `protocolId: 'rsws-lan'` từ `createLanCollabPlugin()` trong `@rspreadsheet/collab`, hoặc tự viết adapter cho SignalR / WebRTC / gRPC-Web).

```ts
import type {
  SyncAdapterCallbacks,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncConnectionState,
  SyncPeerPresence,
  SyncSessionConfig,
} from '@rspreadsheet/plugin-sdk';

export const customSyncPlugin: SyncAdapterPlugin = {
  id: 'acme.custom-sync',
  name: 'Custom Enterprise Sync',
  version: '1.0.0',
  apiVersion: '^1.0.0',
  kind: 'sync-adapter',
  protocolId: 'acme-wss',
  displayName: 'Enterprise Sync Transport',
  createSession(config: SyncSessionConfig): SyncAdapterSession {
    let state: SyncConnectionState = 'disconnected';
    const subs = new Set<SyncAdapterCallbacks>();

    const setState = (next: SyncConnectionState) => {
      state = next;
      for (const cb of subs) cb.onStateChange?.(next);
    };

    return {
      get state() {
        return state;
      },
      async connect(_initialStateVector: Uint8Array) {
        setState('connecting');
        // Kết nối tới config.endpointUrl / config.roomId và gửi initialStateVector
        setState('connected');
      },
      async disconnect() {
        setState('disconnected');
      },
      async sendDelta(_delta: Uint8Array) {
        // Gửi RSOP delta lên máy chủ đồng bộ của bạn
      },
      sendPresence(_presence: SyncPeerPresence) {
        // Gửi tọa độ con trỏ & vùng chọn
      },
      subscribe(callbacks: SyncAdapterCallbacks) {
        subs.add(callbacks);
        return () => {
          subs.delete(callbacks);
        };
      },
    };
  },
};
```

---

## 3. Đăng ký Plugin vào `<r-spreadsheet>` và `<RSpreadsheet />`

### Với Web Component thuần (`@rspreadsheet/core`)

```ts
const sheetEl = document.querySelector('r-spreadsheet')!;

sheetEl.plugins.on('error', (event) => {
  console.error(`[Plugin ${event.pluginId}] ${event.code} (${event.hook}): ${event.message}`);
});

sheetEl.plugins.register(vatFunctionsPlugin);
sheetEl.plugins.register(negativeHighlightDecorator);
sheetEl.plugins.register(auditSlotPlugin);
```

### Với React (`@rspreadsheet/react`)

Truyền mảng `plugins` ổn định (ví dụ qua `useMemo` hoặc hằng số ngoài component); `<RSpreadsheet />` tự đối chiếu đăng ký/hủy đăng ký tăng dần và dọn sạch khi unmount:

```tsx
const PLUGINS = [vatFunctionsPlugin, negativeHighlightDecorator, auditSlotPlugin] as const;

<RSpreadsheet
  plugins={PLUGINS}
  onError={(err) => {
    if (err.source === 'plugin') {
      console.warn(err.message);
    }
  }}
/>
```
