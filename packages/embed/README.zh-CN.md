# RSpreadsheet 内网单脚本嵌入指南（VDS）

本目录为 RSpreadsheet 独立静态部署包，适用于无前端打包器（无 npm / Vite / Webpack）的内网页面（jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14，普通 HTTP 环境即可使用）。

- **预览页（`ShowFileForm`）**：引入 1 个 `<script>`（`rspreadsheet-viewer.iife.js`），无需额外 CSS；原有 `docx` 预览库保持不动。
- **编辑页（`XlsxFileEditForm`）**：引入 1 个 `<script>`（`rspreadsheet-editor.iife.js`），样式内嵌于 Shadow DOM，不与 Bootstrap 3.3.7 / jQuery 2.1.4 / Vue 2.7.14 样式或快捷键冲突，默认隐藏“打开 / 保存 / 局域网共享”按钮。
- **内网 HTTP 剪贴板**：即使页面通过 `http://192.168.x.x` 访问（`window.isSecureContext === false`），`Ctrl+C` / `Ctrl+V` 与右键复制仍可正常工作。

> **说明**：本文档不包含 VDS 项目视图文件的完整原始源码；下方改造步骤按真实函数名与目录结构定位，请对照 VDS 仓库中的对应函数逐项修改，切勿直接整段覆盖原有业务逻辑（如鉴权头、弹窗封装、上传接口与状态字段）。

---

## 1. 部署路径与文件说明

将本目录全部文件**整目录复制**到 VDS 站点的静态资源目录：

```text
wwwroot/lib/rspreadsheet/
```

目录内容（不含任何 `.map` 调试文件）：

| 文件 | 用途 | 加载时机 |
|---|---|---|
| `rspreadsheet-viewer.iife.js` | 预览器入口，暴露 `window.RSpreadsheetViewer` | 预览页首次加载 |
| `rspreadsheet-editor.iife.js` | 编辑器入口，暴露 `window.RSpreadsheetEditor` | 编辑页首次加载 |
| `rspreadsheet_viewer_bg.<hash>.wasm.gz` / `.wasm` | 预览器 WebAssembly 内核（优先用 `DecompressionStream` 解压 `.wasm.gz`，旧浏览器自动降级 `.wasm`） | 预览页首次加载 |
| `rspreadsheet_wasm_bg.<hash>.wasm.gz` / `.wasm` | 编辑器 WebAssembly 内核 | 编辑页首次加载 |
| `rspreadsheet-xls-loader.<hash>.js` + `rspreadsheet_xls_bg.<hash>.wasm.gz` | 旧版 `.xls`（BIFF8/BIFF5）转换模块 | **仅打开 `.xls` 时按需加载** |
| `rspreadsheet-full-loader.<hash>.js` | 预览页遇到缺少缓存值的公式时按需重算 | **仅在需要时按需加载** |
| `rspreadsheet-editor-extras.<hash>.js` | 编辑页的数据工具对话框、图表绘制与图表对话框 | **仅在打开相应对话框或工作表含图表时按需加载** |
| `rspreadsheet-charts.<hash>.js` | 预览页的图表绘制 | **仅在文件含图表时按需加载** |
| `VERSION.json` | 版本号、构建提交号（含是否 dirty 标记）与文件 SHA-256 清单 | 运维核对 |
| `LICENSE-MIT`、`LICENSE-APACHE` | 开源许可声明 | 保留在部署目录 |

> **升级覆盖提醒**：所有 `.wasm` / `.wasm.gz` / 懒加载 `.js` 均带内容哈希文件名。升级时请**整目录覆盖 `wwwroot/lib/rspreadsheet/`**（并可清理旧哈希文件），即使浏览器存在缓存，也不会把新版入口 JS 与旧版 WASM 混用。

---

## 2. 预览页改造：`ShowFileForm`

### 2.1 脚本与样式替换

1. 移除旧版 Excel 预览资源引用：
   - `/lib/vue-office/excel.umd.js`
   - `/lib/vue-office/excel.css`（或对应位置的 `excel.css`）
2. **保持 `docx` 预览库（`jsPreviewDocx` 及其 `.js` / `.css`）完全不动**，不要删除。
3. 引入单个 RSpreadsheet 预览器脚本（无需单独 CSS `<link>`）：

```html
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>
```

### 2.2 按函数名定位改造

在 `ShowFileForm` 中找到以下位置（原始实现细节以 VDS 仓库代码为准）：

1. **`createPreviewer(container, filePath, index)` 中的 `switch (ext)`**：
   - **原有结构**：`xlsx` / `xls` / `csv` 分支直接 `return jsPreviewExcel.init(container, this.previewOptions['excel'])`（注释说明 `csv` 预览时后端已转成 `.xlsx` 字节，走 Excel 预览器）；`docx` 分支调用 `jsPreviewDocx`；返回的实例保存在 `this.activePreviewers`（`Map`）。
   - **改造方式**：
     - 保持 `case 'xlsx':`、`case 'xls':`、`case 'csv':` 在同一分支中，将 `return jsPreviewExcel.init(...)` 直接替换为 `return RSpreadsheetViewer.init(...)`：
       ```js
       case 'xlsx':
       case 'xls':
       case 'csv': // csv 预览时后端已转成 xlsx 字节，走 Excel 预览器
         return RSpreadsheetViewer.init(
           container,
           Object.assign({ locale: 'zh-CN' }, this.previewOptions['excel'])
         );
       ```
       说明：
       - 请保持直接 **`return`**（不要改写为赋值后 `break` 而遗漏 `return`）。
       - `this.previewOptions['excel']` 中原有的旧参数（如 `showContextmenu`、`minColLength`、`widthOffset` 等）会被自动忽略，无需逐项清理。
       - 因为 VDS 后端在预览 `.csv` 时已经先转换为 `.xlsx` 字节流，`RSpreadsheetViewer` 按魔数识别为 `.xlsx` 即可直接预览，**无需拆出 `case 'csv':`**。
     - **`case 'docx':` 分支保持原样不动**，继续使用 `jsPreviewDocx`。
2. **`preview(blob).then(...)`、`this.activePreviewers` 与销毁逻辑**：
   - `RSpreadsheetViewer.init(...)` 返回的实例保留 `.preview(blob)`（返回 `Promise`）与 `.destroy()`，原有 `this.activePreviewers.set(index, previewer)`、`.preview(blob).then(...)`、`resize` 处理与销毁流程可继续沿用。
   - **Vue 2.7 提示**：如果 `this.activePreviewers` 目前定义在 `data()` 中，建议改为在 `created()` 挂到非响应式属性（`this.activePreviewers = new Map()`），避免 Vue 遍历内部句柄。

**改动范围**：HTML 约 2–3 行；`createPreviewer` 约 1–3 行（总计约 3–6 行）。

---

## 3. 编辑页改造：`XlsxFileEditForm`

### 3.1 脚本与样式替换

1. 移除旧版编辑资源引用：
   - `/lib/x-spreadsheet/xspreadsheet.js`
   - `/lib/x-spreadsheet/xspreadsheet.css`
   - `/lib/x-spreadsheet/locale/zh-cn.js`
   - `/lib/xlsx/xlsx.full.min.js`（若页面其他功能不再依赖 SheetJS，可一并移除；同时可删除旧的 `wsToSheetData` 双向转换函数）
2. 引入单个 RSpreadsheet 编辑器脚本（无需额外 CSS `<link>`）：

```html
<script src="/lib/rspreadsheet/rspreadsheet-editor.iife.js"></script>
```

### 3.2 保存保真范围与“不兼容内容覆盖警告”

> 请如实知悉当前 `.xlsx` 保存能力边界：
> - **保存时保留的内容**：单元格值、数字/日期/字体/填充/边框/对齐样式、单元格保护属性（`<protection>` 锁定/隐藏公式）、工作表保护（`<sheetProtection>` 原样透传保留，含密码哈希与标志；注：当前编辑界面暂不拦截对锁定单元格的直接输入）、合并单元格、标准与 Excel 365 公式、跨工作簿外部引用公式（`[n]Sheet!A1`、`externalLinks` 及缓存值；行列增删或本地工作表重命名时仅平移本地引用、外部引用原样保留，且不会自动打开外部文件）、嵌入图片与图形、冻结窗格、条件格式、数据验证、超链接、自定义名称、多工作表与隐藏工作表。
> - **保存时尚未保留的内容**：表单/ActiveX 控件（`<controls>`）以及嵌入 OLE 对象（`<oleObjects>`）。
> - 当打开的文件包含上述尚未保留的内容时，调用 `editor.saveBlob()` 会在导出前自动弹出**覆盖保存警告弹窗**，明确列出将被丢弃的项目，仅提供 **继续 / 取消** 两个操作（默认不显示无意义的“另存为”按钮，除非宿主显式传入 `onSaveAs` 回调）。
> - 若用户点击**取消**，`saveBlob()` **不会返回 `null`**，而是抛出 `SaveCancelledError`（可通过 `RSpreadsheetEditor.isSaveCancelled(err)` 识别，且不会触发 `'error'` 事件）。这样可以与“表格为空返回 `null`”及“真正的保存报错”严格区分，避免误弹 `ys.msgWarning('表格数据为空')`。

### 3.3 视图与脚本调整

1. 从视图中移除 `.action-bar`（“源文件 / 上传替换 / 保存”），这三个按钮改由编辑器功能区显示；隐藏的 `<input type="file">` 保留。
2. 删除 `mounted` 中的 `x_spreadsheet.locale('zh-cn')`。
3. 删除方法 `wsToSheetData`、`sheetDataToAoa`、`getExcelBlob`。
4. 用下面的代码替换 `initSpreadsheet`、`saveToVds`、`saveToLocal`、`hasUnsavedChanges`，并新增 `uploadToVds`：

```js
initSpreadsheet(index, arrayBuffer) {
  this.updateFileState(index, { loading: 1, error: null });
  this.$nextTick(async () => {
    const container = document.getElementById(`editor-container-${index}`);
    container.innerHTML = '';
    const editor = RSpreadsheetEditor.init(container, {
      locale: 'zh-CN',
      // 按顺序排列：'tabs' 之前的显示在左侧，之后的显示在右侧
      ribbonBar: [
        'undo', 'redo', 'locale', 'tabs', 'collapse',
        { label: '源文件', icon: 'download', run: () => this.downloadFile(index) },
        { label: '上传替换', icon: 'upload', run: () => this.triggerReplaceUpload(index) },
        { label: '保存', icon: 'save', menu: [
          { label: '保存到 VDS', icon: 'save', run: () => this.saveToVds(index) },
          { label: '保存到本地', icon: 'download', run: () => this.saveToLocal(index) }
        ] }
      ],
      // Ctrl+S
      onSave: () => this.saveToVds(index)
    });
    try {
      await editor.load(arrayBuffer);
      this.activeEditors.set(index, editor);
      editor.on('change', () => this.updateFileState(index, { isDirty: editor.isDirty() }));
      this.updateFileState(index, { isDirty: false });
    } catch (err) {
      editor.destroy();
      this.updateFileState(index, { loading: 2, error: err.message });
    }
  });
},

// 导出并上传；成功返回 Blob，失败或用户取消返回 null
async uploadToVds(index) {
  const editor = this.activeEditors.get(index);
  if (!editor) {
    ys.msgWarning('文件尚未加载完成');
    return null;
  }
  const file = this.files[index];
  let changed = false;
  let off = () => {};
  try {
    const blob = await editor.saveBlob();
    off = editor.on('change', () => { changed = true; });
    const formData = new FormData();
    formData.append('file', blob, file.name);
    formData.append('fileName', file.name);
    formData.append('fileType', file.type);
    formData.append('catalogue', file.catalogue);
    const obj = await $.ajax({
      url: '/VDSManage/VDSFiles/SaveFileBlob',
      type: 'POST',
      data: formData,
      processData: false,
      contentType: false
    });
    if (obj.Tag !== 1) throw new Error(obj.Message || '保存失败');
    // 上传期间用户又有修改时，保留“未保存”状态
    if (!changed) editor.markSaved();
    this.updateFileState(index, { isDirty: editor.isDirty() });
    ys.msgSuccess('保存成功');
    return blob;
  } catch (err) {
    if (!RSpreadsheetEditor.isSaveCancelled(err)) ys.msgError(err.message || '网络请求失败');
    return null;
  } finally {
    off();
  }
},

async saveToVds(index) {
  return (await this.uploadToVds(index)) !== null;
},

async saveToLocal(index) {
  const blob = await this.uploadToVds(index);
  if (!blob) return;
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = this.files[index].name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
},

hasUnsavedChanges() {
  return [...this.activeEditors.values()].some((editor) => editor.isDirty());
},
```

加载状态沿用原约定：`0` 加载中、`1` 已加载（`v-show="file.loading === 1"` 显示编辑器）、`2` 错误。

其余方法保持不变：`loadFileIfNeeded`、`switchTab`、`retryLoad`、`downloadFile`、`triggerReplaceUpload`、`onReplaceFileSelect`、`saveCurrentFileToVds`、`beforeDestroy`，以及供父页面调用的 `window.hasUnsavedChanges` 与 `window.saveCurrentFileToVds`。后端接口 `GetFileBlob`、`SaveFileBlob` 无需修改。

### 3.4 功能区的显示与排列

- **默认折叠**：打开时仅显示选项卡，点击选项卡即可展开。初始展开：`ribbonCollapsed: false`。
- **排列顺序**：`ribbonBar` 数组的顺序即显示顺序，`'tabs'` 之前的项目在左侧，之后的在右侧；未列出的项目不显示。

| 项目 | 内容 |
|---|---|
| `'undo'`、`'redo'` | 撤销、重做 |
| `'tabs'` | 选项卡与搜索 |
| `'locale'` | 语言切换 |
| `'theme'` | 浅色 / 深色切换 |
| `'collapse'` | 展开 / 折叠功能区 |
| `'file'` | 文件菜单（打开、导出、打印） |
| `'share'` | 局域网共享（需运行 `@rspreadsheet/server`） |
| `{ label, icon, run }` | 页面自有按钮 |
| `{ label, icon, menu: [{ label, icon, run }] }` | 页面自有下拉按钮 |

- 编辑器宽度小于 1080px 时，自有按钮仅显示图标，悬停显示名称。
- **Ctrl+S**：调用 `onSave`；未设置时下载 `.xlsx` 文件。
- 运行中调整：`editor.getElement().ribbonBar = [...]`。

### 3.5 保存警告

文件包含 ActiveX 控件或 OLE 对象时，`editor.saveBlob()` 会先弹出警告。用户取消时抛出 `SaveCancelledError`，可用 `RSpreadsheetEditor.isSaveCancelled(err)` 识别，上面的代码已处理。

---

## 4. Kestrel（ASP.NET Core）静态文件 MIME 检查与配置

### 4.1 默认行为说明

ASP.NET Core 内置的默认 `FileExtensionContentTypeProvider` **已经自带 `.wasm`（`application/wasm`）与 `.gz`（`application/x-gzip`）映射**（已在 .NET Core 3.1 / .NET 5 / 6 / 8 与 .NET 10 实测确认，默认直接返回 `200` 及 `application/x-gzip`）。

因此，**绝大多数标准 Kestrel 站点无需修改任何后端 MIME 配置**。

### 4.2 部署后浏览器核对步骤

1. 用 Chrome 或 Edge 打开 `ShowFileForm` 和 `XlsxFileEditForm`，按 **F12** 打开 **Network（网络）**，勾选 **Disable cache** 后刷新，筛选 `rspreadsheet`。
2. 确认以下请求均返回 **`200`**（而不是 `404`）：
   - `/lib/rspreadsheet/rspreadsheet-viewer.iife.js` → `200`
   - `/lib/rspreadsheet/rspreadsheet_viewer_bg.<hash>.wasm.gz` → `200`
   - `/lib/rspreadsheet/rspreadsheet-editor.iife.js` → `200`
   - `/lib/rspreadsheet/rspreadsheet_wasm_bg.<hash>.wasm.gz` → `200`
3. 再打开一个 `.xls` 文件，确认 `rspreadsheet-xls-loader.<hash>.js` 与 `rspreadsheet_xls_bg.<hash>.wasm.gz` 返回 **`200`**（未打开 `.xls` 时不应发起这两个请求）。

### 4.3 仅当 `.wasm` 或 `.gz` 返回 404 时才需要修改配置

只有当 VDS 站点**自定义/替换了 `ContentTypeProvider`**（或前置代理屏蔽了扩展名）并实际观察到 `404` 时，才需要补充映射。此时请**在站点原有的 `FileExtensionContentTypeProvider` 实例上追加**，切勿新建空映射表覆盖掉站点原本已注册的 MIME 类型：

```csharp
// 假设 VDS 原有 Startup.cs / Program.cs 已持有 provider 实例：
// 请直接向原有 provider 追加，不要 new 一个新的去替换掉原有自定义映射
provider.Mappings[".wasm"] = "application/wasm";
provider.Mappings[".gz"] = "application/octet-stream"; // 或保持默认的 "application/x-gzip"
```

补充说明：
- 无论服务端对 `.wasm.gz` 返回 `application/x-gzip` 还是 `application/octet-stream`，或者前置 Nginx/IIS 额外加了 `Content-Encoding: gzip`，RSpreadsheet 都会按魔数（`\0asm` 与 `1f 8b`）自动识别，正常加载。
- 若站点启用了严格的 `Content-Security-Policy` 响应头，请在 `script-src` 中加入 `'wasm-unsafe-eval'`：

```http
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval';
```

---

## 5. 回退到旧引擎

RSpreadsheet 保存的文件为标准 `.xlsx`（OOXML），不引入专有格式或服务端数据变更。

1. 上线初期**保留原有静态目录**（`/lib/vue-office/`、`/lib/x-spreadsheet/`、`/lib/xlsx/`）不删除。
2. 如需回退，只需将 `ShowFileForm` 与 `XlsxFileEditForm` 两个视图文件回滚至改造前版本并刷新页面，即可立即切回旧引擎，无需回滚数据库或已保存的 `.xlsx` 文件。
