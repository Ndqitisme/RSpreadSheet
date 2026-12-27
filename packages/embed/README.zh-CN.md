# RSpreadsheet 内网单脚本嵌入指南（VDS）

本目录为 RSpreadsheet 独立静态部署包，适用于无前端打包器（无 npm / Vite / Webpack）的内网页面（jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14，普通 HTTP 环境即可使用）。

- **预览页（`ShowFileForm`）**：仅需引入 1 个 `<script>`（`rspreadsheet-viewer.iife.js`），无需额外 CSS。
- **编辑页（`XlsxFileEditForm`）**：仅需引入 1 个 `<script>`（`rspreadsheet-editor.iife.js`），样式内嵌于 Shadow DOM，不与 Bootstrap / jQuery / Vue 样式或快捷键冲突，默认隐藏打开、保存、局域网共享按钮。
- **内网 HTTP 剪贴板**：即使页面通过 `http://192.168.x.x` 访问（`window.isSecureContext === false`），`Ctrl+C` / `Ctrl+V` 与右键复制仍可正常工作。

---

## 1. 部署路径与文件说明

将本目录全部文件**整目录复制**到 VDS 站点的静态资源目录：

```text
wwwroot/lib/rspreadsheet/
```

目录包含以下文件（不含任何 `.map` 调试文件）：

| 文件 | 用途 | 加载时机 |
|---|---|---|
| `rspreadsheet-viewer.iife.js` | 预览器入口，暴露 `window.RSpreadsheetViewer` | 预览页首次加载 |
| `rspreadsheet-editor.iife.js` | 编辑器入口，暴露 `window.RSpreadsheetEditor` | 编辑页首次加载 |
| `rspreadsheet_viewer_bg.<hash>.wasm.gz` / `.wasm` | 预览器 WebAssembly 内核（浏览器自动解压 `.wasm.gz`，旧浏览器自动降级 `.wasm`） | 预览页首次加载 |
| `rspreadsheet_wasm_bg.<hash>.wasm.gz` / `.wasm` | 编辑器 WebAssembly 内核（与完整计算内核共用） | 编辑页首次加载 |
| `rspreadsheet-xls-loader.<hash>.js` + `rspreadsheet_xls_bg.<hash>.wasm.gz` | 旧版 `.xls`（BIFF8/BIFF5）转换模块 | **仅在打开 `.xls` 文件时按需加载** |
| `rspreadsheet-full-loader.<hash>.js` | 预览页遇到缺失缓存值的公式时按需重算 | **仅在需要时按需加载** |
| `VERSION.json` | 版本号、构建提交号与文件哈希清单 | 仅供运维核对 |
| `LICENSE-MIT`、`LICENSE-APACHE` | 开源许可声明 | 保留在部署目录 |

> **升级覆盖提醒**：所有 `.wasm` / `.wasm.gz` / 懒加载 `.js` 均带内容哈希文件名。后续升级请**完整覆盖整个 `wwwroot/lib/rspreadsheet/` 目录**（可顺手清理旧哈希文件），浏览器即使缓存了旧资源，也绝不会把新版入口 JS 与旧版 WASM 混用。

---

## 2. 预览页改造：`ShowFileForm`（约 3–4 行改动）

### 改造前（`jsPreviewExcel`）

```html
<link rel="stylesheet" href="/lib/js-preview-excel/lib/index.css" />
<script src="/lib/js-preview-excel/lib/index.umd.js"></script>
```

```js
createPreviewer: function (container) {
  return jsPreviewExcel.init(container, {
    showContextmenu: false
  });
}

// 调用方式：
this.previewer = this.createPreviewer(container);
this.previewer.preview(blob).then(function () {
  // 预览完成
}).catch(function (err) {
  // 错误处理
});
```

### 改造后（`RSpreadsheetViewer`）

1. 删除旧 CSS `<link>`，把 `<script>` 改为单个文件：

```html
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>
```

2. 将 `jsPreviewExcel.init` 替换为 `RSpreadsheetViewer.init`（`showContextmenu` 等旧配置项会自动安全忽略，无需删改调用链）：

```js
createPreviewer: function (container) {
  return RSpreadsheetViewer.init(container, {
    locale: 'zh-CN',
    showContextmenu: false
  });
}

// 原有调用保持不变：
this.previewer = this.createPreviewer(container);
this.previewer.preview(blob).then(function () {
  // 预览完成（自动支持 .xlsx / .xls，损坏或加密文件进入 catch）
}).catch(function (err) {
  // err.code: CORRUPT_ZIP / ENCRYPTED_FILE / EMPTY_FILE / ...
  // err.message: 已本地化的中文提示
});

// 弹窗关闭或切换文件销毁时保持原有写法：
// this.previewer.destroy();
```

**改动统计**：HTML 删除 1 行 + 修改 1 行；JS 修改 1–2 行，**共约 3–4 行**。`ResizeObserver` 已内置，窗口或模态框缩放时会自动重绘。

---

## 3. 编辑页改造：`XlsxFileEditForm`（约 15–20 行改动）

### 3.1 引入脚本

删除原有 `x-data-spreadsheet` 与 SheetJS（`xlsx.full.min.js`）的 CSS / JS 标签，替换为单个 `<script>`：

```html
<script src="/lib/rspreadsheet/rspreadsheet-editor.iife.js"></script>
```

### 3.2 `initSpreadsheet` 改造（支持多标签页与隐藏容器）

> **Vue 2.7 重要提醒**：请**不要**把编辑器实例直接放进 Vue 的响应式 `data` 字段（避免 Vue 递归劫持内部属性）。请使用外部 `Map`（例如 `var editorMap = new Map()`）或组件实例上的非响应式字段保存。

**改造前：**

```js
initSpreadsheet: function (tab, arrayBuffer) {
  var wb = XLSX.read(arrayBuffer, { type: 'array' });
  var data = convertWorkbookToXData(wb);
  tab.xs = new x_spreadsheet(container, options).loadData(data);
  tab.xs.change(function () {
    tab.hasUnsavedChanges = true;
  });
}
```

**改造后：**

```js
// 放在 Vue 实例外部（非响应式），按 tab.id 存储编辑器实例
var editorInstances = new Map();

// Vue methods 中：
initSpreadsheet: async function (tab, blobOrBuffer) {
  var self = this;
  var container = self.$refs['sheet-' + tab.id];
  if (Array.isArray(container)) container = container[0];

  // 先销毁该标签页可能存在的旧实例
  var oldEditor = editorInstances.get(tab.id);
  if (oldEditor) {
    oldEditor.destroy();
    editorInstances.delete(tab.id);
  }

  var editor = RSpreadsheetEditor.init(container, {
    locale: 'zh-CN',
    theme: 'light'
  });
  editorInstances.set(tab.id, editor);

  editor.on('change', function () {
    tab.hasUnsavedChanges = editor.isDirty();
  });
  editor.on('error', function (err) {
    tab.loadError = (err && err.message) ? err.message : '加载表格失败';
  });

  try {
    tab.loadError = '';
    await editor.load(blobOrBuffer); // 支持 Blob / File / ArrayBuffer / Uint8Array / URL
    tab.hasUnsavedChanges = editor.isDirty();
  } catch (err) {
    tab.loadError = (err && err.message) ? err.message : '加载表格失败';
    throw err;
  }
},

closeTab: function (tabId) {
  var editor = editorInstances.get(tabId);
  if (editor) {
    editor.destroy();
    editorInstances.delete(tabId);
  }
  // 原有移除标签页逻辑...
}
```

说明：即使容器在初始化时处于 `display: none`（非激活标签页），切换到该标签页显示后也会自动测量尺寸并重绘。

### 3.3 `getExcelBlob` 改造（同步 → 异步 `async`）及全部调用方

> **关键变更**：旧版 `getExcelBlob()` 是同步函数；新版 `editor.saveBlob()` 返回 `Promise<Blob>`（生成标准 `.xlsx`，完整保留原有格式、公式、合并单元格、图片与多工作表）。因此 `getExcelBlob` **必须改为 `async`**，并且**所有调用方都必须改为 `async` 并加 `await`**。

**改造前：**

```js
getExcelBlob: function (tab) {
  var wb = convertXDataToWorkbook(tab.xs.getData());
  var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
},

saveToLocal: function (tab) {
  var blob = this.getExcelBlob(tab);
  downloadBlob(blob, tab.fileName);
},

saveToVds: function (tab) {
  var blob = this.getExcelBlob(tab);
  return uploadToVds(tab.fileId, blob).then(function () {
    tab.hasUnsavedChanges = false;
  });
},

saveCurrentFileToVds: function () {
  var tab = this.currentTab;
  if (!tab) return;
  var blob = this.getExcelBlob(tab);
  return uploadToVds(tab.fileId, blob).then(function () {
    tab.hasUnsavedChanges = false;
  });
}
```

**改造后（注意全部 3 个调用方均已加 `async` / `await`）：**

```js
getExcelBlob: async function (tab) {
  var editor = editorInstances.get(tab.id);
  if (!editor) throw new Error('编辑器尚未初始化');
  return await editor.saveBlob();
},

saveToLocal: async function (tab) {
  var blob = await this.getExcelBlob(tab);
  downloadBlob(blob, tab.fileName);
},

saveToVds: async function (tab) {
  var blob = await this.getExcelBlob(tab);
  await uploadToVds(tab.fileId, blob);
  var editor = editorInstances.get(tab.id);
  if (editor) editor.markSaved();
  tab.hasUnsavedChanges = false;
},

saveCurrentFileToVds: async function () {
  var tab = this.currentTab;
  if (!tab) return;
  await this.saveToVds(tab);
}
```

**改动统计**：HTML 替换脚本标签（约 2–4 行）；JS 改造 `initSpreadsheet`、`closeTab`、`getExcelBlob` 及 3 处调用方（`saveToLocal` / `saveToVds` / `saveCurrentFileToVds`），**净改动约 15–20 行**（可整体删除旧的 SheetJS ↔ x-data-spreadsheet 双向转换函数）。

---

## 4. Kestrel（ASP.NET Core）静态文件 MIME 检查与配置

ASP.NET Core Kestrel 的 `UseStaticFiles()` 默认只放行内置 MIME 映射表中的扩展名，**某些环境下 `.wasm` 或 `.gz` 会直接返回 `404 Not Found`**。

### 4.1 浏览器自检步骤（部署后必做）

1. 用 Chrome 或 Edge 打开 VDS 的预览页与编辑页，按 **F12** 打开开发者工具 → **Network（网络）**。
2. 勾选 **Disable cache（禁用缓存）** 后刷新页面，筛选 `rspreadsheet`。
3. 核对以下请求状态码均为 **`200`**（而非 `404`）：
   - `/lib/rspreadsheet/rspreadsheet-viewer.iife.js` → `200`
   - `/lib/rspreadsheet/rspreadsheet_viewer_bg.<hash>.wasm.gz` → `200`
   - `/lib/rspreadsheet/rspreadsheet-editor.iife.js` → `200`
   - `/lib/rspreadsheet/rspreadsheet_wasm_bg.<hash>.wasm.gz` → `200`
4. 再打开一个 `.xls` 文件，确认 `rspreadsheet-xls-loader.<hash>.js` 与 `rspreadsheet_xls_bg.<hash>.wasm.gz` 返回 **`200`**（未打开 `.xls` 时不应触发这两个请求）。

### 4.2 若 `.wasm` 或 `.wasm.gz` 返回 404 的修复配置

在 `Startup.cs`（`Configure` 方法）或 `Program.cs` 中为 `UseStaticFiles` 补充 MIME 映射：

```csharp
using Microsoft.AspNetCore.StaticFiles;

var contentTypeProvider = new FileExtensionContentTypeProvider();
contentTypeProvider.Mappings[".wasm"] = "application/wasm";
contentTypeProvider.Mappings[".gz"] = "application/octet-stream";

app.UseStaticFiles(new StaticFileOptions
{
    ContentTypeProvider = contentTypeProvider
});
```

注意事项：
- `.gz` 请映射为 `application/octet-stream`，**不要**再手动附加 `Content-Encoding: gzip` 响应头（由前端 `DecompressionStream` 负责解压；如果站点前置 Nginx/IIS 自动加了 `Content-Encoding: gzip`，RSpreadsheet 也会根据文件头魔数自动识别并兼容）。
- 若站点启用了严格的 `Content-Security-Policy` 响应头，请在 `script-src` 中允许 WebAssembly 编译：

```http
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval';
```

---

## 5. 回退到旧引擎

RSpreadsheet 导出的文件为标准 `.xlsx`（OOXML），不引入任何专有格式或服务端数据变更。

1. 灰度上线期间，**保留原有目录**（例如 `wwwroot/lib/js-preview-excel/`、`wwwroot/lib/x-data-spreadsheet/`）不要删除。
2. 若遇到突发兼容问题需要回退，只需将 `ShowFileForm` 与 `XlsxFileEditForm` 两个视图文件回滚至改造前版本（恢复旧 `<script>` / `<link>` 标签与同步 `getExcelBlob`），刷新页面即可立刻恢复旧引擎，**无需回滚数据库或已保存的 `.xlsx` 文件**。
