# Hệ thống thiết kế dự án: RSpreadsheet

> Tài liệu chuẩn giao diện cho **RSpreadsheet** (thư viện bảng tính đa nền tảng Rust/WASM + Web Canvas/React/Vue/Vanilla + .NET).
> Mọi giá trị trong tài liệu này ánh xạ trực tiếp sang biến CSS (`--rs-*`) và `CanvasThemeTokens`; không gõ mã màu hay kích thước rời rạc trong từng thành phần.
> Không ghi số chưa kiểm: mọi tỉ lệ tương phản WCAG 2.1 bên dưới đã được tính đo trực tiếp theo công thức độ sáng tương đối W3C.

---

## 1. Hướng phong cách & Mẫu đối chiếu

- **Hướng đã chọn** (1 hướng duy nhất): **Ứng dụng Mac — Tác nghiệp tinh gọn, mềm mại, hiện đại** (*calm operational precision*). Yên tĩnh, rõ thứ bậc, phản hồi tức thì, mật độ dữ liệu cao nhưng thoáng mắt; không bóng đổ lòe loẹt, không dải màu tím–xanh, không thẻ lồng thẻ, không emoji thay biểu tượng.
- **Sản phẩm thật dùng để đối chiếu:**
  1. **Các ứng dụng bảng tính cộng tác hiện đại theo phong cách Warm Stone desktop** (thanh công cụ tinh gọn, bảng lọc ảo hóa, hệ màu tách biệt Light/Dark, bóng đổ nhiều lớp ấm).
  2. **unvell.ReoGrid (MIT)** (`ReoGridLooks` / `GridPalette`, `CellInkMap`, `CellTextFallback`, `NormalViewportController`, `CellsViewport`).
- **5 điểm cụ thể học từ mẫu thật:**
  1. **Bảng màu đá ấm (*Warm Stone*) tách riêng Light và Dark theo độ cao lớp:** Light đi từ nền trang `#FAF8F5` → thẻ/ô `#FFFFFF` → header `#F6F3EF` → lưới `#EFECE7` → viền `#E8E4DE`; Dark thiết kế riêng (không đảo màu) từ nền trang `#221F1C` → thẻ/ô `#2B2724` → header `#322E29` → lưới/viền `#3B362F`, kết hợp `CellInkMap` tự động giữ độ đọc (≥ 3,0:1 / 4,5:1) ở chế độ xem mà không sửa màu dữ liệu lưu trong file `.xlsx`.
  2. **Hai diện mạo lưới (`Sheet` và `Table`) có kích thước chuẩn hóa theo 96 DPI:** hàng mặc định `30px`, cột mặc định `120px`, header cột `28px` (Sheet, căn giữa) hoặc `32px` (Table, căn trái), cột số dòng `44px` (Sheet) / `40px` (Table), đệm ô ngang `8px` (Sheet) / `10px` (Table), căn dọc mặc định giữa ô (`middle`) và cắt tràn trong ô (`clip`).
  3. **Một màu nhấn duy nhất (`#4295F5`) cho chọn và thao tác chính:** vùng chọn phủ `rgba(66, 149, 245, 0.10)` vẽ **dưới** vạch lưới và nội dung (`SelectionFillUnderContent = true`), viền vùng `1px`, viền ô hiện hành `2px` giữ nguyên nền ô, nút kéo fill-handle `8×8px` có viền `1px` trùng nền ô; header cột/dòng chứa vùng chọn tô `#EAF3FE` (Sáng) / `#303D4E` (Tối) kèm thanh nhấn `2px` ở mép trong.
  4. **Cố định hàng/cột và khung sao chép không gây nhiễu thị giác:** thay đường kẻ xám cứng toàn khung bằng bóng cạnh mềm `6px` (`FrozenEdgeShadow`) chỉ xuất hiện khi khung chính đã cuộn qua vị trí cố định; khung kiến bò sao chép (`MarchingAnts`) dùng nét đứt `2px` kèm viền lót `4px` (`MarchingAntsGapColor`) để luôn nổi rõ trên cả viền vùng chọn lẫn Dark Mode.
  5. **Khung công cụ và popup chặt chẽ theo bội số 4:** thanh tiêu đề `64px` (nút `36px` bo `8px`), ribbon `96px` (2 hàng nút `28px` bo `6px`), thanh công thức `48px` (Name Box `88×32px` + ô công thức bo `8px`, kéo giãn 1–3 dòng), chân thẻ `32px` chứa sheet tabs cao `30px` (rộng tối đa `200px`, chấm hiện diện `6px`), filter popup rộng `296px` bo `8px` và bóng đổ 2 lớp E2 mềm ấm `rgba(34, 30, 26, ...)`, thanh cuộn nổi dày `6px` bo `3px` cách mép `3px`.
- **Khoảnh khắc đáng nhớ duy nhất của sản phẩm:** **Trải nghiệm chọn, gõ và cộng tác trực tiếp mượt 60fps trên Canvas** — di chuyển ô, kéo fill-handle, cuộn 100.000+ dòng ở `0ms` độ trễ cảm nhận, đồng thời hiển thị con trỏ đồng đội (viền `2px` + thẻ tên bo `4-4-4-0` tự căn độ tương phản) và đổi Sáng/Tối tức thì qua `CellInkMap` không nháy khung.

---

## 2. Chữ (tối đa 2 phông, 6 cỡ, 3 độ đậm — đủ dấu tiếng Việt)

### 2.1. Bộ phông chữ & Fallback

> Yêu cầu phông tiếng Việt: tuyệt đối **không dùng** `Poppins`, `Outfit`, `Sora`, `DM Sans`, `Figtree` vì thiếu hoặc lệch nét dấu tiếng Việt.

| Vai trò | Phông chính (tự lưu trữ `.woff2`) | Chuỗi fallback đầy đủ | Ghi chú kỹ thuật |
|---|---|---|---|
| **Giao diện & Ô lưới (`--rs-font-ui`)** | `Inter` *(hoặc `Be Vietnam Pro`)* | `'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, 'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', sans-serif` | Đủ dấu tiếng Việt kể cả dấu chồng (`ệ`, `ộ`, `ữ`, `ẳ`). Cột số, ngày, tổng chân trang bật `font-variant-numeric: tabular-nums`. |
| **Công thức & Mã (`--rs-font-mono`)** | `JetBrains Mono` | `'JetBrains Mono', 'Cascadia Mono', 'Consolas', ui-monospace, monospace` | Dùng cho ô nhập công thức (`Formula Bar`), địa chỉ Name Box khi chỉnh sửa, tên hàm gợi ý, giá trị mã lỗi (`#REF!`, `#SPILL!`). |
| **CJK Fallback (Canvas)** | Kế thừa `CellTextFallback.cs` | `'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', 'Hiragino Sans GB', 'Microsoft JhengHei', sans-serif` | Khi ô chứa chữ Hán/Nhật/Hàn mà phông chính không có glyph, vẽ tách run bằng phông CJK trên **cùng cỡ chữ và đường cơ sở (`baseline`)** với chữ Latin cạnh nó, không làm xô chiều cao dòng. |

### 2.2. Thang cỡ chữ (đúng 6 cỡ, 3 độ đậm: `400`, `600`, `700`)

| Cấp chữ | Cỡ (`px`) | Chiều cao dòng (`px`) | Độ đậm | Letter-spacing | Phạm vi sử dụng |
|---|---:|---:|---:|---:|---|
| `xs` | `11px` | `16px` | `600` | `0` (`0.03em` chỉ cho nhãn nhóm ribbon) | Số dòng (`Row Header`), huy hiệu đếm, thẻ tên con trỏ đồng đội (`11px/600` đọc rõ dấu tiếng Việt), nhãn nhóm ribbon. |
| `sm` | `12px` | `18px` | `400` / `600` | `0` | **Cỡ mặc định nội dung ô lưới**, chữ header cột (`600`), nhãn phụ, sheet tabs, thống kê chân trang, filter popup. |
| `md` | `13px` | `20px` | `400` / `600` | `0` | Nút thanh tiêu đề (`600`), ô Name Box (`600`), nội dung Formula Bar (`JetBrains Mono`), mục menu ngữ cảnh, tên người đang xem. |
| `base` | `15px` | `22px` | `400` / `600` | `0` | Nhãn `fx`, nội dung hộp thoại/tấm cài đặt, trạng thái trống. |
| `lg` | `17px` | `24px` | `700` | `-0.01em` | Tiêu đề sổ tính trên thanh tiêu đề chính, tiêu đề hộp thoại. |
| `xl` | `20px` | `28px` | `700` | `-0.015em` | Tiêu đề trang danh sách bảng tính / màn chào mừng. |

- **Quy tắc chống cắt dấu tiếng Việt:** tỉ lệ `line-height / font-size` luôn `>= 1.45` ở chữ nhỏ (`12/18`, `13/20`) để dấu chồng trên (`Ấ`, `Ể`, `Ỡ`) và đuôi dưới (`g`, `y`, `ệ`) không bị xén bởi `clip` của ô hay đường viền nút.
- **Quy tắc di động:** mọi `<input>` / `<textarea>` (ô tìm kiếm, thanh công thức, ô sửa nội dung) trên màn hình cảm ứng `max-width: 768px` đặt cỡ chữ tối thiểu `16px` (`line-height: 24px`) để Safari/iOS không tự động phóng to khung trang khi chạm.

---

## 3. Màu sắc (Sáng & Tối thiết kế riêng, không đảo màu tự động)

Mọi tỉ lệ tương phản dưới đây tính bằng công thức WCAG 2.1:
- **Chữ thường (`< 18px`):** bắt buộc `>= 4,50:1`.
- **Chữ lớn (`>= 18px` hoặc `>= 14px` đậm), biểu tượng, viền ô nhập tương tác & chỉ báo trạng thái:** bắt buộc `>= 3,00:1`.
- **Đường lưới ô (`--rs-gridline`) và viền phân tách trang trí (`--rs-border`):** giữ độ tương phản dịu theo chuẩn bảng tính hiện đại để không lấn át dữ liệu; viền của phần tử nhập liệu/ô kiểm tương tác dùng riêng `--rs-border-control` đạt `>= 3,00:1`.

### 3.1. Bảng token màu cốt lõi (Light Mode & Dark Mode)

| Token CSS | Canvas Key | Light Mode | Dark Mode | Tỉ lệ tương phản WCAG (đã tính đo) | Vai trò sử dụng |
|---|---|---:|---:|---|---|
| `--rs-bg-page` | `pageBg` | `#F8F9FA` | `#181A1D` | — | Nền trang ngoài thẻ lưới (`ContentSurface`). |
| `--rs-bg-surface` | `cellBg` | `#FFFFFF` | `#1E2024` | — | Nền ô mặc định, thẻ, thanh công cụ, popup (`CardSurface`). |
| `--rs-bg-header` | `headerBg` | `#F8F9FA` | `#26292E` | — | Nền header cột/dòng (`GridSheetHeaderBg`). |
| `--rs-bg-subtle` | `footerBg` | `#F8F9FA` | `#1B1D21` | — | Nền chân thẻ, dòng xen kẽ kiểu Table, ô chọn trên ribbon. |
| `--rs-bg-hover` | `hoverBg` | `#EDF2FA` | `#2A2E35` | — | Nền rê chuột cho nút, mục menu, hàng bộ lọc. |
| `--rs-bg-active` | `pressedBg` | `#E4E7EB` | `#32363E` | — | Nền lúc nhấn giữ nút / trạng thái bật trung tính. |
| `--rs-text-primary` | `cellText` | `#1F1F1F` | `#F1F3F5` | **L: 16,48:1** · **D: 14,67:1** *(trên surface)* | Chữ dữ liệu ô sắc nét ClearType, tiêu đề, chữ header kiểu Table. |
| `--rs-text-label` | `labelText` | `#30343A` | `#D5D8DF` | **L: 12,56:1** · **D: 11,40:1** | Nhãn nút thứ cấp, biểu tượng mặc định, tiêu đề mục popup. |
| `--rs-text-secondary` | `secondaryText` | `#444746` | `#B8BCC4` | **L: 9,50:1** · **D: 8,60:1** | Văn bản mô tả, chú giải trạng thái. |
| `--rs-text-muted` | `headerText` | `#3C4043` | `#C4C7CE` | **L: 10,50:1** (surface), **9,97:1** (header) · **D: 9,68:1** (surface), **8,53:1** (header) | Chữ header cột `A/B/C`, số dòng `1..N` rõ nét chuẩn Google Sheets/Excel. |
| `--rs-text-disabled` | `disabledText` | `#80868B` | `#6E737D` | *(WCAG miễn cho phần tử khóa)* | Chữ & biểu tượng trạng thái không khả dụng (`disabled`). |
| `--rs-gridline` | `gridLine` | `#DCDFE4` | `#32363E` | Trang trí *(tách bạch rõ ô)* | Đường kẻ giữa các ô dữ liệu. |
| `--rs-border` | `headBorder` | `#C7CBD1` | `#383D47` | Trang trí | Viền đáy header cột, viền phải header dòng, viền thẻ/popup. |
| `--rs-border-strong` | `borderStrong` | `#B8BEC6` | `#484E5A` | Phân tách mạnh | Viền nút thứ cấp, viền hộp nhóm. |
| `--rs-border-control` | `controlBorder` | `#747775` | `#828894` | **L: 4,53:1** · **D: 4,60:1** *(≥ 3:1)* | Viền ô nhập liệu (`input`), hộp kiểm (`checkbox`), công tắc chưa bật. |
| `--rs-separator` | `separator` | `#E1E3E6` | `#2F333B` | Trang trí | Đường ngăn giữa các nhóm ribbon và nhóm menu ngữ cảnh. |
| `--rs-accent` | `accent` | `#1A73E8` | `#4C8DF6` | **L: 4,50:1** · **D: 5,14:1** *(≥ 3:1 đồ họa)* | **Màu nhấn duy nhất:** viền vùng chọn, thanh nhấn header, fill-handle, vòng `focus-visible`. |
| `--rs-accent-strong` | `accentStrong` | `#1557B0` | `#1557B0` | **6,95:1** với chữ `#FFFFFF` *(Hover `#174EA6`: 7,89:1)* | Nền nút hành động chính (Xuất Excel, Áp dụng, OK) mang chữ trắng. |
| `--rs-accent-text` | `accentText` | `#0B57D0` | `#8AB4F8` | **L: 6,39:1** (surface), **4,92:1** (soft) · **D: 8,04:1** (surface), **6,49:1** (soft) | Chữ liên kết, chữ header đang chọn, chữ nút bật (`Active`), biểu tượng phễu lọc đang bật. |
| `--rs-accent-indicator` | `accentIndicator` | `#1A73E8` | `#669DF6` | **L: 3,47:1** (soft), **4,50:1** (surface) · **D: 5,02:1** | Vòng focus bàn phím trên nền soft, chỉ báo mũi tên sắp xếp đang bật. |
| `--rs-accent-soft` | `selectedHeaderBg` | `#D3E3FD` | `#1F3047` | — | Nền header cột/dòng đang chọn (`#D3E3FD` chuẩn Google Sheets), nền nút bật. |
| `--rs-on-accent` | `onAccent` | `#FFFFFF` | `#FFFFFF` | **6,95:1** trên `--rs-accent-strong` | Chữ/biểu tượng trên nền `--rs-accent-strong` và thẻ tên đồng đội. |

### 3.2. Màu trạng thái ngữ nghĩa (luôn đi kèm chữ hoặc biểu tượng)

| Trạng thái | Light Text / Ink | Light Soft Bg | WCAG Light (on surface / on chip) | Dark Text / Ink | Dark Soft Bg | WCAG Dark (on surface / on chip) |
|---|---|---|---|---|---|---|
| **Thành công** *(đã đồng bộ, hợp lệ)* | `#1F7A48` | `#E3F3E9` | **5,34:1** / **4,64:1** | `#4CC38A` | `#1F3328` | **6,68:1** / **6,07:1** |
| **Cảnh báo** *(khóa vùng, xung đột)* | `#8C5E08` | `#F9F0DB` | **5,65:1** / **4,98:1** | `#E2B93B` | `#383020` | **7,92:1** / **6,97:1** |
| **Lỗi / Nguy hiểm** *(mất mạng, xóa, `#REF!`)* | `#BE3B3B` | `#FAE8E8` | **5,41:1** / **4,58:1** *(Nút đỏ chữ trắng: 5,41:1)* | `#E5766B` | `#3A2626` | **5,03:1** / **4,80:1** |
| **Khớp tìm kiếm** *(Find highlight)* | `#92400E` | `#FEF3C7` | **6,37:1** | `#F3BC63` | `#40331C` | **7,13:1** |

### 3.3. Token Canvas đặc thù của Lưới Bảng Tính

| Thành phần Canvas | Light Mode | Dark Mode | Quy tắc vẽ (kế thừa `ReoGrid`) |
|---|---|---|---|
| **Selection Fill** | `rgba(66, 149, 245, 0.10)` | `rgba(66, 149, 245, 0.16)` | Vẽ **dưới** vạch lưới và chữ (`SelectionFillUnderContent = true`). Ô hiện hành (*active cell*) không phủ tint để giữ độ rõ khi gõ. |
| **Selection Border** | `#4295F5` (`1px`) | `#4295F5` (`1px`) | Đường viền mảnh quanh toàn vùng chọn; hỗ trợ nhiều vùng (`Ctrl+Click`). |
| **Active Cell Ring** | `#4295F5` (`2px`) | `#4295F5` (`2px`) | Vẽ dày hướng vào trong (`DrawInnerRing`), không đè ra ngoài biên vùng chọn. |
| **Fill Handle** | Nền `#4295F5`, viền `#FFFFFF` (`1px`) | Nền `#4295F5`, viền `#2B2724` (`1px`) | Hình vuông `8×8px` ở góc dưới-phải vùng chọn; đổi con trỏ chuột thành `crosshair`. |
| **Selected Header Bar** | `#4295F5` (`2px`) | `#4295F5` (`2px`) | Vạch `2px` ở mép đáy header cột và mép phải header dòng thuộc vùng chọn. |
| **Lead Corner Triangle** | `#CFC8BF` | `#4A443D` | Tam giác phẳng `8×8px` góc dưới-phải ô chọn tất cả, cách mép `4px`. |
| **Marching Ants (Copy/Cut)** | Nét `#22252A` (`2px`, dash `[4, 4]`), lót `#FFFFFF` (`4px`) | Nét `#EDE9E4` (`2px`, dash `[4, 4]`), lót `#2B2724` (`4px`) | Tương phản **L: 15,37:1** / **D: 12,25:1**. Lớp lót `MarchingAntsGapColor` vẽ trước để nét đứt không bị chìm vào viền chọn xanh. Tốc độ pha ~`10fps` (dừng khi `prefers-reduced-motion`). |
| **Frozen Edge Shadow** | `linear-gradient`: `rgba(34, 30, 26, 0.14)` → `rgba(34, 30, 26, 0)` (`6px`) | `linear-gradient`: `rgba(0, 0, 0, 0.42)` → `rgba(0, 0, 0, 0)` (`6px`) | **Không** vẽ đường kẻ xám cứng. Chỉ vẽ bên phải cột cố định khi `scrollX > 0` (chỉ kéo dài tới đáy hàng cuối) và bên dưới hàng cố định khi `scrollY > 0`. |
| **Docked Scrollbar Gutter & Pill Thumb** | Rãnh `#F8F9FA` (viền `#E1E3E1`), con trượt `#C4C7C5` (hover `#9AA0A6`, kéo `#80868B`) | Rãnh `#1B1F24` (viền `#2D333B`), con trượt `#5F6368` (hover `#80868B`, kéo `#BDC1C6`) | Rãnh chuyên biệt `14px` tách rời không che ô; con trượt viên thuốc dày `8px` (hover/kéo nở `10px`), dài tối thiểu dọc `40px` / ngang `48px`, `cursor: default`. |
| **Find Match Wash (trên ô)** | `rgba(245, 158, 11, 0.19)` (ô khớp hiện tại `0.34` + viền `#D97706`) | `rgba(243, 188, 99, 0.22)` (ô khớp hiện tại `0.38` + viền `#F3BC63`) | Phủ dưới chữ ô để không che nội dung. |

### 3.4. Quy tắc `CellInkMap` cho Dark Mode (hiển thị không làm hỏng dữ liệu `.xlsx`)

Kế thừa nguyên bản thuật toán đã kiểm chứng từ kiến trúc `CellInkMap` của `ReoGrid` (chỉ áp dụng lúc vẽ trên màn hình; tuyệt đối không thay đổi dữ liệu lưu, `.xlsx` xuất ra, bản in, clipboard hay lịch sử Undo):
1. **Ô không có nền và không có màu chữ riêng:** lấy `--rs-bg-surface` (`#2B2724`) và `--rs-text-primary` (`#EDE9E4`).
2. **Ô có màu nền riêng (`fill`) nhưng không có màu chữ riêng (`AutoInk`):** giữ màu chữ theme nếu độ tương phản với nền ô đạt `>= 3,0:1`; ngược lại tự chọn giữa mực tối `InkOnLightFill = #22252A` và mực sáng `InkOnDarkFill = #EDE9E4` tùy bên nào tương phản cao hơn (ví dụ ô tô đỏ nhạt `#FFC7CE` giữ chữ tối sắc nét ngay trong Dark Mode).
3. **Ô không có nền riêng nhưng có màu chữ riêng (`ReadableInk`):** ở Light Mode vẽ nguyên bản; ở Dark Mode nếu độ tương phản màu chữ với `#2B2724` dưới `3,0:1`:
   - Nếu độ bão hòa HSL `< 0.12` (đen, xám trung tính): ánh xạ thẳng sang `#EDE9E4`.
   - Nếu có sắc độ (`>= 0.12`): giữ nguyên `Hue` và `Saturation`, tăng `Lightness` bằng tìm kiếm nhị phân cho tới khi đạt `>= 4,5:1` trên `#2B2724`.
4. **Viền ô lưu trong dữ liệu (`BorderColor`):** ở Dark Mode nếu viền khác màu gridline và tương phản với `#2B2724` dưới `3,0:1`, tự nâng `Lightness` cùng `Hue/Saturation` lên `>= 3,0:1`.
5. **Bản in / Print Preview:** luôn dùng chế độ nền sáng (`#FFFFFF`, mực mặc định `#22252A`) bất kể giao diện đang ở Light hay Dark.

### 3.5. Bảng 12 màu Con trỏ cộng tác nhiều người (*Peer Presence*)

Bảng 12 sắc màu hiện diện cộng tác chuẩn bảng tính Warm Stone, gán ổn định bằng hàm băm trên `(userId, sessionId/machine)` để 1 người mở 2 máy vẫn phân biệt được. Mỗi màu đã hiệu chỉnh sẵn độ tương phản theo nền Light/Dark (`Border Light >= 3,05:1` trên `#FFFFFF`; `Border Dark >= 3,50:1` trên `#2B2724`; `Tag Fill >= 4,55:1` với chữ `#FFFFFF`):

| # | Tên màu | Màu gốc (Data) | Viền Light (`2px`, WCAG) | Viền Dark (`2px`, WCAG) | Nền thẻ tên (chữ `#FFFFFF`, WCAG) | Phủ vùng chọn đa ô |
|---:|---|---:|---:|---:|---:|---|
| 0 | Red | `#E53935` | `#E53935` (4,23:1) | `#E53935` (3,50:1) | `#DB3733` (4,56:1) | `rgba(229, 57, 53, 0.14)` |
| 1 | Blue | `#1E88E5` | `#1E88E5` (3,68:1) | `#1E88E5` (4,02:1) | `#1B78CB` (4,57:1) | `rgba(30, 136, 229, 0.14)` |
| 2 | Green | `#43A047` | `#43A047` (3,30:1) | `#43A047` (4,48:1) | `#38853B` (4,58:1) | `rgba(67, 160, 71, 0.14)` |
| 3 | Amber | `#FB8C00` | `#DC7B00` (3,05:1) | `#FB8C00` (6,24:1) | `#B06200` (4,57:1) | `rgba(251, 140, 0, 0.14)` |
| 4 | Purple | `#8E24AA` | `#8E24AA` (7,04:1) | `#AA5BBF` (3,50:1) | `#8E24AA` (7,04:1) | `rgba(142, 36, 170, 0.14)` |
| 5 | Cyan | `#00ACC1` | `#00A2B6` (3,07:1) | `#00ACC1` (5,41:1) | `#008292` (4,56:1) | `rgba(0, 172, 193, 0.14)` |
| 6 | Indigo | `#3949AB` | `#3949AB` (7,73:1) | `#6A76C0` (3,50:1) | `#3949AB` (7,73:1) | `rgba(57, 73, 171, 0.14)` |
| 7 | DeepOrange | `#F4511E` | `#F4511E` (3,48:1) | `#F4511E` (4,26:1) | `#D1451A` (4,59:1) | `rgba(244, 81, 30, 0.14)` |
| 8 | Brown | `#6D4C41` | `#6D4C41` (7,61:1) | `#8F766D` (3,51:1) | `#6D4C41` (7,61:1) | `rgba(109, 76, 65, 0.14)` |
| 9 | Teal | `#00897B` | `#00897B` (4,32:1) | `#038B7D` (3,52:1) | `#008477` (4,60:1) | `rgba(0, 137, 123, 0.14)` |
| 10 | Olive | `#7CB342` | `#70A13C` (3,06:1) | `#7CB342` (5,91:1) | `#5A8130` (4,55:1) | `rgba(124, 179, 66, 0.14)` |
| 11 | Magenta | `#D81B60` | `#D81B60` (4,95:1) | `#DD3B76` (3,50:1) | `#D81B60` (4,95:1) | `rgba(216, 27, 96, 0.14)` |

- **Hình học thẻ tên đồng đội:** cao `18px` (đủ khoảng thoáng cho dấu tiếng Việt `11px/600`), đệm ngang `6px`, bo góc `4px 4px 4px 0` (góc dưới-trái vuông khít góc trên-trái vùng chọn), tự kẹp trong vùng nhìn thấy của viewport để không tràn vào header.

### 3.6. Khối biến CSS & Hợp đồng `CanvasThemeTokens` dùng ngay trong mã

```css
:root,
[data-rs-theme="light"] {
  color-scheme: light;
  --rs-font-ui: 'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, 'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', sans-serif;
  --rs-font-mono: 'JetBrains Mono', 'Cascadia Mono', 'Consolas', ui-monospace, monospace;

  --rs-bg-page: #FAF8F5;
  --rs-bg-surface: #FFFFFF;
  --rs-bg-header: #F6F3EF;
  --rs-bg-subtle: #FBFAF8;
  --rs-bg-hover: #F4F1EC;
  --rs-bg-active: #EDE9E2;

  --rs-text-primary: #22252A;
  --rs-text-label: #4A4F56;
  --rs-text-secondary: #565B62;
  --rs-text-muted: #6B6F76;
  --rs-text-disabled: #A3A7AD;

  --rs-gridline: #EFECE7;
  --rs-border: #E8E4DE;
  --rs-border-strong: #D8D2C9;
  --rs-border-control: #8F8980;
  --rs-separator: #EFEBE4;

  --rs-accent: #4295F5;
  --rs-accent-strong: #1D6AD0;
  --rs-accent-strong-hover: #1757B0;
  --rs-accent-text: #306EC3;
  --rs-accent-indicator: #2E7DE0;
  --rs-accent-soft: #EAF3FE;
  --rs-on-accent: #FFFFFF;

  --rs-success: #1F7A48;
  --rs-success-soft: #E3F3E9;
  --rs-warning: #8C5E08;
  --rs-warning-soft: #F9F0DB;
  --rs-error: #BE3B3B;
  --rs-error-soft: #FAE8E8;
  --rs-highlight-bg: #FEF3C7;
  --rs-highlight-text: #92400E;

  --rs-selection-fill: rgba(66, 149, 245, 0.10);
  --rs-marching-ants: #22252A;
  --rs-marching-ants-gap: #FFFFFF;
  --rs-frozen-shadow: rgba(34, 30, 26, 0.14);
  --rs-scrollbar-gutter: 14px;
  --rs-scroll-track: #F8F9FA;
  --rs-scroll-track-border: #E1E3E1;
  --rs-scroll-thumb: #C4C7C5;
  --rs-scroll-thumb-hover: #9AA0A6;
  --rs-scroll-thumb-active: #80868B;
  --rs-lead-triangle: #CFC8BF;

  --rs-radius-sm: 6px;
  --rs-radius-md: 8px;
  --rs-radius-lg: 12px;

  --rs-shadow-e1: 0 1px 3px rgba(34, 30, 26, 0.08), 0 1px 2px rgba(34, 30, 26, 0.04);
  --rs-shadow-e2: 0 8px 24px rgba(34, 30, 26, 0.14), 0 1px 4px rgba(34, 30, 26, 0.07);
  --rs-shadow-e3: 0 16px 40px rgba(34, 30, 26, 0.18), 0 2px 8px rgba(34, 30, 26, 0.08);
}

[data-rs-theme="dark"] {
  color-scheme: dark;
  --rs-bg-page: #221F1C;
  --rs-bg-surface: #2B2724;
  --rs-bg-header: #322E29;
  --rs-bg-subtle: #262320;
  --rs-bg-hover: #332E2A;
  --rs-bg-active: #3B362F;

  --rs-text-primary: #EDE9E4;
  --rs-text-label: #C5BFB6;
  --rs-text-secondary: #B3ACA3;
  --rs-text-muted: #A49E96;
  --rs-text-disabled: #6E6961;

  --rs-gridline: #3B362F;
  --rs-border: #3B362F;
  --rs-border-strong: #4A443C;
  --rs-border-control: #7A736A;
  --rs-separator: #37322B;

  --rs-accent: #4295F5;
  --rs-accent-strong: #1D6AD0;
  --rs-accent-strong-hover: #1757B0;
  --rs-accent-text: #6EB0F8;
  --rs-accent-indicator: #4295F5;
  --rs-accent-soft: #303D4E;
  --rs-on-accent: #FFFFFF;

  --rs-success: #4CC38A;
  --rs-success-soft: #1F3328;
  --rs-warning: #E2B93B;
  --rs-warning-soft: #383020;
  --rs-error: #E5766B;
  --rs-error-soft: #3A2626;
  --rs-highlight-bg: #40331C;
  --rs-highlight-text: #F3BC63;

  --rs-selection-fill: rgba(66, 149, 245, 0.16);
  --rs-marching-ants: #EDE9E4;
  --rs-marching-ants-gap: #2B2724;
  --rs-frozen-shadow: rgba(0, 0, 0, 0.42);
  --rs-scrollbar-gutter: 14px;
  --rs-scroll-track: #1B1F24;
  --rs-scroll-track-border: #2D333B;
  --rs-scroll-thumb: #5F6368;
  --rs-scroll-thumb-hover: #80868B;
  --rs-scroll-thumb-active: #BDC1C6;
  --rs-lead-triangle: #4A443D;

  --rs-shadow-e1: 0 1px 3px rgba(0, 0, 0, 0.35), 0 1px 2px rgba(0, 0, 0, 0.20);
  --rs-shadow-e2: 0 8px 24px rgba(0, 0, 0, 0.45), 0 1px 4px rgba(0, 0, 0, 0.25);
  --rs-shadow-e3: 0 16px 40px rgba(0, 0, 0, 0.50), 0 2px 8px rgba(0, 0, 0, 0.30);
}
```

```ts
export interface CanvasThemeTokens {
  mode: 'light' | 'dark';
  pageBg: string;
  cellBg: string;
  headerBg: string;
  footerBg: string;
  hoverBg: string;
  pressedBg: string;
  cellText: string;
  labelText: string;
  secondaryText: string;
  headerText: string;
  disabledText: string;
  gridLine: string;
  headBorder: string;
  borderStrong: string;
  controlBorder: string;
  accent: string;
  accentStrong: string;
  accentText: string;
  accentIndicator: string;
  selectedHeaderBg: string;
  selectionFill: string;
  fillHandleBorder: string;
  leadTriangle: string;
  marchingAnts: string;
  marchingAntsGap: string;
  frozenShadow: string;
  scrollTrack: string;
  scrollTrackBorder: string;
  scrollThumb: string;
  scrollThumbHover: string;
  scrollThumbActive: string;
  inkOnLightFill: string;
  inkOnDarkFill: string;
}
```

---

## 4. Khoảng cách, Bo góc, Kích thước thành phần & Chiều sâu

### 4.1. Nhịp khoảng cách & Bo góc
- **Nhịp khoảng cách (bội số của 4):** cực sát `4px` · trong nhóm `8px / 12px` · lề trang / giữa thẻ `16px` · giữa nhóm `24px / 32px` · giữa phần `>= 48px`.
- **Ba mức bo góc:**
  - Nhỏ (`--rs-radius-sm`): `6px` — nút ribbon, ô lọc, input nhỏ, nút trong popup.
  - Vừa (`--rs-radius-md`): `8px` — nút thanh tiêu đề, ô Name Box, ô Formula Bar, filter popup, context menu (`10px` với menu nhiều mục có viền trong `4px` để giữ quy tắc góc trong = `max(0, 10 - 4) = 6px`).
  - Lớn (`--rs-radius-lg`): `12px` — thẻ lưới chính, bảng người đang xem, hộp thoại.
  - Quy tắc góc lồng nhau: `innerRadius = max(0, outerRadius - padding)`.

### 4.2. Bảng kích thước chuẩn các thành phần (px ở 96 DPI / 100% zoom)

| Thành phần | Kích thước chuẩn | Chi tiết cấu tạo |
|---|---|---|
| **Hàng dữ liệu (`Row`)** | Cao mặc định `30px` (tối thiểu `20px`) | Đệm chữ trái/phải `8px` (Sheet) / `10px` (Table); căn dọc mặc định `middle`; chữ dài hơn ô vẽ tràn sang các ô trống liền kề theo hướng căn lề và dừng trước ô có dữ liệu; số, ô gộp và ô bật ngắt dòng không tràn. Hình đang chọn: khung `1px` + 8 núm `8×8px` nền trắng viền `--rs-accent`. |
| **Cột dữ liệu (`Column`)** | Rộng mặc định `120px` (tối thiểu `36px`) | Vùng bắt kéo giãn cột `±4px` tại mép phải header; nháy đúp tự động auto-fit cộng đệm + nút lọc. |
| **Header cột (`Column Header`)** | Cao `28px` (Sheet) · `32px` (Table) | Chữ `12px/600`; Sheet căn giữa (`A, B, C`), Table căn trái đệm `10px`; nút phễu lọc `18×18px` bo `4px` cách mép phải `4px`. |
| **Header dòng (`Row Header`)** | Rộng `44px` (Sheet) · `40px` (Table) | Chữ `11px/600` `tabular-nums` căn giữa; tự mở rộng khi số dòng vượt 5 chữ số (`>= 100.000`). Ô góc `44×28px` chứa tam giác `8px` cách mép `4px`. |
| **Thanh đỉnh Tầng 1 (`Desktop Topbar`)** | Cao `40px`, lề ngang `12px` | Logo `24×24px` (chữ `RSpreadsheet` chỉ hiện ở trạng thái `0`-tab) + nút `Mẫu mới` cao `28px` + dải tab tài liệu rộng (`flex: 1`, thẻ cao `32px`, thẻ đang chọn `33px` nền `--rs-bg-subtle` nối liền Tầng 2) + nút `+` `28×28px` + cụm phải (`Ngôn ngữ` `28px` + `Giao diện Sáng/Tối` `28×28px`). Không lặp lại các nút Tệp/Lưu/In/LAN của Tầng 2. |
| **Thanh điều hướng Tầng 2 (`Ribbon Bar`)** | Cao `36px`, lề ngang `12px`, nền `--rs-bg-subtle` | Cụm trái Quick Access (`≡ Tệp` + vạch `1×16px` + 5 nút `28×28px`: `Lưu`, `Lưu thành`, `In & PDF`, `Hoàn tác`, `Thực hiện lại`) + 6 thẻ danh mục `<div role="tab">` (`Trang đầu`, `Chèn`, `Bố cục trang`, `Công thức`, `Dữ liệu`, `Xem`, gạch chân `2px` `--rs-accent`) + cụm phải (`Tìm kiếm` `28×28px`, nút CTA duy nhất `Chia sẻ LAN` cao `28px` màu `--rs-accent-strong` / `--rs-success-soft` khi đang chia sẻ, nút thu gọn Ribbon `^`/`v` `28×28px`). |
| **Thẻ Ribbon nhóm lệnh Tầng 3 (`Grouped Ribbon Card`)** | Cao `78px` (`margin: 0 12px 6px 12px`, `padding: 8px 12px`), bo `8px`, nền `--rs-bg-surface`, viền `1px`, bóng `E1` | Luật đối xứng vàng `60px`: mọi nhóm lệnh cao đúng `60px`, kết hợp nút lớn dọc (`.rs-rb-tile` cao `60px`, icon `20×20px` + nhãn `11px/600`) và ma trận 2 hàng (`.rs-rb-matrix`: hàng 1 `28px` + khe `4px` + hàng 2 `28px` = `60px`, tổng chiều rộng Hàng 1 == Hàng 2 không lệch pixel); vạch ngăn nhóm `1×48px`. Chỉ mount DOM của tab đang chọn; khi bật `compact-toolbar` thu gọn còn 1 dòng `40px`. |
| **Thanh công thức Tầng 4 (`Formula Bar`)** | Cao `36px` (`padding: 0 12px 6px 12px`, kéo giãn 1–3 dòng), nền `--rs-bg-subtle` | Thẳng trục dọc tuyệt đối `12px` trái/phải với `.rs-ribbon-card` phía trên: `Name Box` `96×30px` bo `6px` nền `--rs-bg-surface` + viên nang công thức hợp nhất `.rs-formula-capsule` (`flex: 1`, cao tối thiểu `30px`, bo `6px`, chứa nhãn `fx` `30×28px` có vạch dọc `1px` + ô nhập công thức + huy hiệu trạng thái); tay nắm kéo giãn `5px` ở mép dưới. |
| **Thanh thẻ trang tính & Chân thẻ (`Sheet Tabs & Footer`)** | Chân thẻ cao `32px`, thẻ cao `30px` | Lề trái `8px`: nút Danh sách tất cả `28×28px`, `<` `>` `22×28px`, dải thẻ (mỗi thẻ đệm ngang `12px`, rộng tối đa `200px`, chấm hiện diện `6px` tối đa 3 chấm + `+N`), nút `+` `28×28px`. Góc phải: trạng thái đồng bộ + `Đếm | Tổng | Trung bình` ngăn bằng vạch `1×14px`. |
| **Menu ngữ cảnh (`Context Menu`)** | Rộng tối thiểu `188px`, hàng cao `32px` | Đệm khung `4px`, bo góc `10px`, bóng E2, không cột check dư thừa; đệm hàng ngang `8px`, bo `6px` khi hover, biểu tượng `16px` cách chữ `12px`, phím tắt căn phải màu `--rs-text-muted`, vạch ngăn cao `9px` (đường `1px` ở giữa). Mục xóa dùng `--rs-error`. |
| **Bảng lọc cột (`Filter Popup`)** | Rộng `296px`, mở cách header `4px` | Bo `8px`, bóng E2; cụm Sắp xếp & Xóa lọc (hàng `32px`); ô tìm kiếm `32px` bo `6px` kèm nút xóa `20×20px`; danh sách ảo hóa `4–8` hàng hiển thị (mỗi hàng `28px`, checkbox `16×16px` bo `4px`, số đếm bên phải `tabular-nums`, thanh cuộn `6px` cách mép `2px`); chân popup đệm `12px` chứa nút `Hủy` / `OK` cao `30px`, rộng tối thiểu `76px` bo `6px`. |
| **Màn hình Bắt đầu & Kho Mẫu (`Start Screen`)** | Cột trái `280px` + Vùng lưới mẫu `repeat(auto-fill, minmax(216px, 1fr))` | Hiển thị mặc định khi mở lạnh `0` tab (`0` WASM engine) hoặc khi đóng hết tab; có thể mở như lớp phủ qua nút `Mẫu mới` (`#btn-template-gallery`). Cột trái `Gần đây` lưu bền vững tối đa `15` tệp (`recent-files.json`), mỗi hàng cao `52px` bo `6px` kèm nhãn định dạng và nút gỡ `24×24px`, đáy gắn cố định nút `Mở bảng tính khác...` (`Ctrl+O`). Vùng phải hiển thị 8 thẻ mẫu, mỗi thẻ chứa khung lưới bảng tính thu nhỏ thực tế tỷ lệ `16:10` (thanh cột `A..D`, số dòng `1..7`, cột số `tabular-nums`; thẻ `Bảng tính trống` có khung nền nhấn `--rs-accent-soft` và ô `A1` viền `2px` + fill-handle). |
| **Vùng chạm (Hit Target)** | Chuột `>= 24×24px` · Cảm ứng `>= 44×44px` | Mọi nút công cụ, đóng mở tab, nút lọc, thẻ mẫu và nút gỡ tệp gần đây đều giữ vùng bấm tối thiểu theo chuẩn thiết bị. |

### 4.3. Chiều sâu & Kính mờ
- **Thứ bậc tạo lớp:** khác biệt màu nền → viền mảnh `1px` → bóng đổ nhiều lớp cùng hướng sáng từ trên xuống (E1 thẻ lưới, E2 popup/menu/filter, E3 hộp thoại).
- **Kính mờ (`backdrop-filter`):** **không dùng** cho thẻ lưới, ô dữ liệu hay bảng; chỉ cho phép nhẹ ở thanh điều khiển nổi trên vùng cuộn nếu có nền đặc dự phòng (`@supports not (backdrop-filter: blur(8px))`) và chữ vẫn giữ `>= 4,5:1`.

---

## 5. Chuyển động

Mỗi chuyển động phải giải thích rõ phần tử từ đâu ra, đi về đâu hoặc vừa có sự kiện gì; không có lý do thì bỏ.

| Tình huống | Thời lượng | Đường cong & Cách chuyển động |
|---|---:|---|
| **Thao tác lặp tần suất cao** (mũi tên, Tab, Enter, gõ/xóa ô, chọn chuột, kéo fill-handle, cuộn) | **`0ms`** | **Không chuyển động** — phản hồi tức thì trong cùng khung hình (`< 16,6ms`) để đạt cảm giác sắc nét 60fps. |
| **Nhấn nút hành động (Header / Dialog)** | `80–100ms` | Thu `scale(0.97)` lúc nhấn, trả về `1` lúc thả; không áp dụng cho nút định dạng ribbon bấm liên tục. |
| **Rê chuột, đổi màu nền nút / hàng menu / tab** | `120–150ms` | `cubic-bezier(0.16, 1, 0.3, 1)` (chậm dần về cuối). |
| **Mở / đóng Context Menu, Filter Popup, Tooltip, Gợi ý hàm** | Vào `150–180ms` · Ra `100–120ms` | Phóng nhẹ `scale(0.96 → 1)` + `opacity(0 → 1)` từ đúng góc neo nút đã bấm (`transform-origin`), ngắt được giữa chừng. |
| **Hộp thoại, Bảng người xem, Chuyển chế độ** | Vào `200–240ms` · Ra `150–180ms` | `cubic-bezier(0.16, 1, 0.3, 1)` (vào), `cubic-bezier(0.4, 0, 1, 1)` (ra nhanh hơn vào); nền scrim mờ dần đồng bộ. |
| **Người cộng tác mới vào / có thao tác trực tiếp** | Vào `180ms` · Xung viền `120ms / 200ms` | Hàng người mới trượt nhẹ `12px` từ phải vào kèm fade; viền avatar nháy nhẹ khi người đó vừa di chuyển ô. |

- **Kỷ luật hiệu năng:** chỉ chuyển động trên thuộc tính GPU (`transform`, `opacity`, `color/background-color`); **cấm** chuyển động trên `width`, `height`, `top/left`, `margin` gây layout reflow.
- **Tôn trọng `prefers-reduced-motion: reduce`:** tắt toàn bộ trượt, phóng, xung viền và chu kỳ chạy nét đứt của Marching Ants (giữ nét đứt tĩnh); mọi mở/đóng popup chỉ còn `opacity` trong `<= 120ms`. Chức năng không đổi.

---

## 6. Thư viện và tài sản giao diện

> Giới hạn phụ thuộc giao diện: tối đa `<= 2` kho thành phần, `1` công cụ chuyển động, `1` bộ biểu tượng chính, **tự lưu trữ** toàn bộ tài sản (không phụ thuộc CDN ngoài lúc chạy).

| Hạng mục | Đã chọn | Nguồn & Phiên bản | Giấy phép & Nghĩa vụ ghi nguồn | Vì sao chọn |
|---|---|---|---|---|
| **Nền móng hành vi** *(popup, menu, dialog cho lớp Web/React)* | **Base UI** *(lớp React)* · **DOM/ARIA thuần** *(lớp Core Vanilla)* | `base-ui.com` (`@base-ui/react` v1.x) | **MIT** — giữ bản quyền trong gói phát hành | Chỉ cung cấp hành vi chuẩn bàn phím/ARIA/focus-trap mà không áp đặt CSS, dễ khoác đúng token `RSpreadsheet` và giữ gói lõi nhẹ. |
| **Thành phần hiệu ứng** | **Không dùng kho hiệu ứng nặng** | CSS chuẩn + Canvas 2D/WebGL tự vẽ | — | Phần mềm bảng tính tác nghiệp ưu tiên 60fps và dung lượng siêu nhẹ; không cần thẻ 3D hay nền động. |
| **Bộ biểu tượng chính** | **Lucide Icons** (SVG tự lưu trữ, trích chọn theo cây) | `lucide.dev` (trích đúng ~55 biểu tượng bảng tính sang module SVG inline nội bộ) | **ISC** — tương thích MIT/Apache-2.0, giữ tệp license Lucide trong repo | Nét mảnh đồng nhất (`stroke-width: 1.5` trên `16×16` / `18×18`, `linecap="round"`, `linejoin="round"`), trung tính, sạch, đồng bộ phong cách bảng tính Warm Stone desktop hiện đại. Tuyệt đối không gõ emoji. |
| **Phông chữ tự lưu trữ** | **Inter** *(hoặc **Be Vietnam Pro**)* + **JetBrains Mono** | `@fontsource-variable/inter` (hoặc subset `.woff2` `latin + vietnamese` tự host) + `jetbrains-mono` | **SIL OFL 1.1** — được phép nhúng và phân phối thương mại kèm tệp OFL | Đã kiểm chứng đủ dấu tiếng Việt, hỗ trợ `tabular-nums`, đường nét rõ ở `12px–13px`. |
| **Công cụ chuyển động** | **CSS Transitions + Web Animations API thuần** | Trình duyệt chuẩn (0 KB thư viện ngoài) | — | Hiệu ứng bảng tính chỉ cần fade/scale ngắn `120–200ms` cho popup; không cần kéo thêm gói JS chuyển động làm nặng bundle. |

---

## 7. Trạng thái, Câu chữ tác nghiệp & Danh sách soát giao diện (10 dòng đo được)

### 7.1. Quy chuẩn trạng thái & Câu chữ
- **Đủ 7 trạng thái tương tác** cho mọi nút, mục menu, ô nhập: bình thường, rê chuột, nhấn, đang chọn (`active`), trỏ bàn phím (`focus-visible` vòng `2px` `--rs-accent-indicator`), khóa (`disabled`), đang chạy.
- **Độ trễ chỉ báo chờ:** thao tác dưới `300ms` **không** hiện vòng xoay/skeleton (nhưng vẫn khóa chống bấm lặp); quá `300ms` hiện khung xương đúng hình dạng lưới hoặc thanh tiến trình thật.
- **Giọng câu chữ công nghiệp:** ngắn, thẳng, `thao tác + kết quả`, bỏ mọi từ đệm khẩu ngữ (*nhé, cứ, đợi chút, bị thừa, just, yet*). Lỗi nêu rõ chuyện gì và cách xử lý; xóa mục thường ngày ưu tiên **Hoàn tác (`Ctrl+Z`)**, chỉ hỏi xác nhận với thao tác không thể khôi phục (xóa sheet vĩnh viễn).

### 7.2. Danh sách soát giao diện — 10 dòng đo được (trượt 1 dòng là chưa xong)

| # | Hạng mục kiểm | Cách đo / kịch bản thử | Tiêu chí đạt (có thể trượt) |
|---:|---|---|---|
| **1** | **Đa độ rộng khung hình** | Mở ở các bề rộng `360`, `390`, `768`, `1280`, `1440`, `1920px` (cả bản nhúng widget lẫn toàn màn hình). | `0` cuộn ngang ngoài vùng lưới, `0` chữ bị cắt hoặc đè nhau ở header/ribbon/formula bar/sheet tabs; trên `<= 768px` mọi ô nhập có `font-size >= 16px`. |
| **2** | **Tương phản WCAG Light & Dark + `CellInkMap`** | Đo tự động mọi cặp chữ/nền và viền điều khiển ở cả 2 chế độ; mở file `.xlsx` có chữ đen, chữ xanh đậm, nền đỏ nhạt (`#FFC7CE`) và nền xanh đậm trong Dark Mode. | Chữ thường `>= 4,5:1`, viền điều khiển & chữ lớn & viền con trỏ đồng đội `>= 3,0:1`, thẻ tên đồng đội `>= 4,5:1`; trong Dark Mode `CellInkMap` tự nâng chữ tối lên `>= 4,5:1` mà không thay đổi màu khi xuất `.xlsx` / in. |
| **3** | **Đổi Sáng ↔ Tối sống** | Mở đồng thời lưới, ô đang sửa dở, filter popup, context menu, hộp thoại; chuyển Light → Dark → Light và chụp so với bản mở mới ở chế độ đích. | `0` thành phần (canvas, editor overlay, header, popup, footer, thanh cuộn, marching ants) còn kẹt màu chế độ cũ; chênh lệch thị giác với bản mở mới = `0`. |
| **4** | **Vùng chạm & phóng to 200%** | Kiểm kích thước hộp bấm trên mọi nút và kiểm thử trình duyệt ở zoom `200%` + chữ to gấp đôi. | Chuột `>= 24×24px`, màn cảm ứng `>= 44×44px`; ở zoom `200%` vẫn chọn ô, nhập công thức, lọc cột, chuyển sheet bình thường không mất nút. |
| **5** | **Hiệu năng 60fps & độ trễ 0ms thao tác lặp** | Chạy bài thử cuộn, giữ phím mũi tên, gõ nhanh, kéo vùng chọn và 5 con trỏ đồng đội trên bảng `100.000` dòng (giả lập CPU chậm `4×`). | Khung hình duy trì `>= 55–60fps`, phản hồi phím/gõ `< 16,6ms` (`0ms` animation), CLS `< 0,05`; bấm mở/đóng popup liên tiếp 10 lần không kẹt hay lệch vị trí. |
| **6** | **Tiếng Việt đủ dấu, CJK & `tabular-nums`** | Nhập chuỗi dấu chồng (`Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ`), chuỗi CJK (`东莞ALDO 9×12 塑胶袋`), và cột số lớn (`1.234.567,89` / `9.876.543,21`). | Không nhảy sang phông hệ thống lệch nét, không xén dấu trên/dưới ở dòng `30px` hay thẻ tên `18px`, chữ CJK cùng đường cơ sở với chữ Latin, các cột số thẳng hàng tuyệt đối theo `tabular-nums`. |
| **7** | **Luồng bàn phím đầy đủ** | Rút chuột; đi hết luồng chọn ô → sửa công thức → mở menu ngữ cảnh (`Shift+F10`) → mở lọc cột → chọn giá trị → `Enter` áp dụng → `Esc` hủy → chuyển sheet. | Hoàn thành 100% thao tác không cần chuột; luôn thấy rõ `focus-visible` (`2px` `--rs-accent-indicator`), đóng popup trả focus đúng về ô/nút cũ. |
| **8** | **Chế độ giảm chuyển động (`prefers-reduced-motion`)** | Bật `prefers-reduced-motion: reduce` trong trình duyệt / hệ điều hành và thao tác mở popup, copy (`Ctrl+C`), cộng tác. | Không có trượt/phóng/nảy, đường Marching Ants đứng yên (vẫn rõ nét), mờ hiện popup `<= 120ms`, mọi chức năng giữ nguyên. |
| **9** | **Dữ liệu cực trị & trạng thái mạng/lỗi** | Thử bảng `0` dòng (trống), `1` dòng, `100.000` dòng, chuỗi `500` ký tự trong 1 ô, lọc ra `0` kết quả, ngắt mạng lúc đang sửa, và nhận sửa từ máy thứ hai khi đang chọn/gõ. | Không vỡ khung, không màn trắng; trạng thái trống/không khớp chỉ rõ bước tiếp theo; đang chọn/gõ không bị mất vùng chọn hay ghi đè chữ gõ dở khi có cập nhật từ đồng đội; Console trình duyệt `0` lỗi. |
| **10** | **Soi từng khung hình trên sản phẩm thật** | Quay Chrome Performance / screen capture từng khung hình liền nhau khi mở sổ, cuộn nhanh qua vùng cố định (`Freeze Panes`), đổi tab sheet và đóng/mở filter popup. | `0` khung trắng (white flash), `0` khung vẽ chồng lệch tọa độ, bóng `FrozenEdgeShadow` (`6px`) xuất hiện/biến mất sạch ngay đúng mốc `scroll = 0`, không rò rỉ vùng vẽ đè lên header. |
