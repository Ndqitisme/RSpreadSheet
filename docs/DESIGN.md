# Hệ thống thiết kế dự án: RSpreadsheet

> Tài liệu chuẩn giao diện cho **RSpreadsheet** (thư viện bảng tính đa nền tảng Rust/WASM + Web Canvas/React/Vue/Vanilla + .NET).
> Mọi giá trị trong tài liệu này ánh xạ trực tiếp sang biến CSS (`--rs-*`) và `CanvasThemeTokens`; không gõ mã màu hay kích thước rời rạc trong từng thành phần.
> Không ghi số chưa kiểm: mọi tỉ lệ tương phản WCAG 2.1 bên dưới đã được tính đo trực tiếp theo công thức độ sáng tương đối W3C.

---

## 1. Hướng phong cách & Mẫu đối chiếu

- **Hướng đã chọn** (1 hướng duy nhất): **Ứng dụng Mac — Tác nghiệp tinh gọn, mềm mại, hiện đại** (*calm operational precision*). Yên tĩnh, rõ thứ bậc, phản hồi tức thì, mật độ dữ liệu cao nhưng thoáng mắt; không bóng đổ lòe loẹt, không dải màu tím–xanh, không thẻ lồng thẻ (thẻ nhóm lệnh, tấm bảng tính và viên ở chân trang đều nằm thẳng trên nền trang), không emoji thay biểu tượng.
- **Sản phẩm thật dùng để đối chiếu:**
  1. **Các ứng dụng bảng tính cộng tác hiện đại theo phong cách Warm Stone desktop** (thanh công cụ tinh gọn, bảng lọc ảo hóa, hệ màu tách biệt Light/Dark, bóng đổ nhiều lớp ấm).
  2. **unvell.ReoGrid (MIT)** (`ReoGridLooks` / `GridPalette`, `CellInkMap`, `CellTextFallback`, `NormalViewportController`, `CellsViewport`).
- **5 điểm cụ thể học từ mẫu thật:**
  1. **Bảng màu tách riêng Light và Dark theo độ cao lớp:** Light đi từ nền trang `#EAF0F5` → thẻ/ô `#FFFFFF` → header `#F4F7F9` → lưới `#DCE0E4` → viền `#C9D0D6`; Dark thiết kế riêng (không đảo màu) từ nền trang `#13171A` → thẻ/ô `#1A1F23` → header `#22282D` → lưới `#2D3339` → viền `#373E45`, kết hợp `CellInkMap` tự động giữ độ đọc (≥ 3,0:1 / 4,5:1) ở chế độ xem mà không sửa màu dữ liệu lưu trong file `.xlsx`.
  2. **Hai diện mạo lưới (`Sheet` và `Table`) có kích thước chuẩn hóa theo 96 DPI:** hàng mặc định `30px`, cột mặc định `120px`, header cột `28px` (Sheet, căn giữa) hoặc `32px` (Table, căn trái), cột số dòng `44px` (Sheet) / `40px` (Table), đệm ô ngang `8px` (Sheet) / `10px` (Table), căn dọc mặc định giữa ô (`middle`) và cắt tràn trong ô (`clip`).
  3. **Một màu nhấn duy nhất (`#107EB7` / `#44A2D9`) cho chọn và thao tác chính:** vùng chọn phủ `rgba(16, 126, 183, 0.10)` vẽ **dưới** vạch lưới và nội dung (`SelectionFillUnderContent = true`), viền vùng `1px`, viền ô hiện hành `2px` giữ nguyên nền ô, nút kéo fill-handle `8×8px` có viền `1px` trùng nền ô; header cột/dòng chứa vùng chọn tô `#CFEAFA` (Sáng) / `#1C3A4E` (Tối) kèm thanh nhấn `2px` ở mép trong.
  4. **Cố định hàng/cột và khung sao chép không gây nhiễu thị giác:** thay đường kẻ xám cứng toàn khung bằng bóng cạnh mềm `6px` (`FrozenEdgeShadow`) chỉ xuất hiện khi khung chính đã cuộn qua vị trí cố định; khung kiến bò sao chép (`MarchingAnts`) dùng nét đứt `2px` kèm viền lót `4px` (`MarchingAntsGapColor`) để luôn nổi rõ trên cả viền vùng chọn lẫn Dark Mode.
  5. **Một khung đậm ôm một mặt làm việc sáng:** thanh danh mục dọc và thanh tiêu đề cùng màu petrol đậm (`--rs-frame`) tạo thành khung chữ L; trong khung là nền trang sáng, trên đó mỗi nhóm lệnh là một thẻ có tên, thanh công thức và lưới là một tấm duy nhất, chân trang là các viên nổi. Mắt đi theo một đường: danh mục, lệnh, ô.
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
| `xl` | `28px` | `36px` | `700` | `-0.02em` | Tiêu đề màn hình bắt đầu. |

- **Quy tắc chống cắt dấu tiếng Việt:** tỉ lệ `line-height / font-size` luôn `>= 1.45` ở chữ nhỏ (`12/18`, `13/20`) để dấu chồng trên (`Ấ`, `Ể`, `Ỡ`) và đuôi dưới (`g`, `y`, `ệ`) không bị xén bởi `clip` của ô hay đường viền nút.
- **Quy tắc di động:** mọi `<input>` / `<textarea>` (ô tìm kiếm, thanh công thức, ô sửa nội dung) trên màn hình cảm ứng `max-width: 768px` đặt cỡ chữ tối thiểu `16px` (`line-height: 24px`) để Safari/iOS không tự động phóng to khung trang khi chạm.

---

## 3. Màu sắc (Sáng & Tối thiết kế riêng, không đảo màu tự động)

Mọi tỉ lệ tương phản dưới đây tính bằng công thức WCAG 2.1:
- **Chữ thường (`< 18px`):** bắt buộc `>= 4,50:1`.
- **Chữ lớn (`>= 18px` hoặc `>= 14px` đậm), biểu tượng, viền ô nhập tương tác & chỉ báo trạng thái:** bắt buộc `>= 3,00:1`.
- **Đường lưới ô (`--rs-gridline`) và viền phân tách trang trí (`--rs-border`):** giữ độ tương phản dịu theo chuẩn bảng tính hiện đại để không lấn át dữ liệu; viền của phần tử nhập liệu/ô kiểm tương tác dùng riêng `--rs-border-control` đạt `>= 3,00:1`.

### 3.0. Cách phối màu

- **Một họ màu trung tính:** mọi nền, viền và chữ cùng nghiêng nhẹ về sắc xanh của màu nhấn (OKLCH hue 240–250, chroma 0,003–0,02), nên các lớp cạnh nhau không lệch tông ấm / lạnh.
- **Màu nhấn xanh petrol** (hue 240) đối diện với cam gỉ của logo (hue 42) trên vòng màu: hai màu cân nhau mà không tranh chấp.
- **Cam gỉ `--rs-ember`** (`#D75A21` / `#F18D57`) chỉ dành cho tín hiệu ngắn: chấm chưa lưu và đầu thanh tải. Trên khung đậm nó còn là vạch của danh mục đang mở (`--rs-frame-mark`, `#F18D57`). Không dùng cho nút hay chữ.
- **Khung `--rs-frame`** (`#13384C` / `#0E1D28`) cùng sắc với màu nhấn, tối hơn nhiều. Chữ trên khung: `--rs-on-frame` `#BFD6E3` (8,2:1 / 11,4:1) và `--rs-on-frame-strong` `#FFFFFF` (12,4:1 / 17,1:1); nền rê chuột và đang chọn là trắng 8% / 16%.
- **Màu trạng thái** (xanh lá, hổ phách, đỏ) cùng độ sáng và độ rực với nhau trong mỗi chế độ, nên không màu nào nổi hơn màu nào.
- `packages/theme/src/palette.ts` và `packages/theme/src/tokens.css` là nguồn; bảng dưới chép lại từ đó.

### 3.1. Bảng token màu cốt lõi (Light Mode & Dark Mode)

| Token CSS | Canvas Key | Light Mode | Dark Mode | Tỉ lệ tương phản WCAG (đã tính đo) | Vai trò sử dụng |
|---|---|---:|---:|---|---|
| `--rs-bg-page` | `pageBg` | `#EAF0F5` | `#13171A` | — | Nền trang ngoài thẻ lưới (`ContentSurface`). |
| `--rs-bg-surface` | `cellBg` | `#FFFFFF` | `#1A1F23` | — | Nền ô mặc định, thẻ, thanh công cụ, popup (`CardSurface`). |
| `--rs-bg-card` | — | `#FFFFFF` | `#20262B` | — | Thẻ nhóm lệnh; chế độ tối sáng hơn nền ô một bậc để thẻ tách khỏi nền trang. |
| `--rs-bg-header` | `headerBg` | `#F4F7F9` | `#22282D` | — | Nền header cột/dòng (`GridSheetHeaderBg`). |
| `--rs-bg-subtle` | `footerBg` | `#F7F9FA` | `#161A1F` | — | Nền chân thẻ, dòng xen kẽ kiểu Table, ô chọn trên ribbon. |
| `--rs-bg-hover` | `hoverBg` | `#E8F0F5` | `#283038` | — | Nền rê chuột cho nút, mục menu, hàng bộ lọc. |
| `--rs-bg-active` | `pressedBg` | `#DAE5EE` | `#303A44` | — | Nền lúc nhấn giữ nút / trạng thái bật trung tính. |
| `--rs-text-primary` | `cellText` | `#1A2026` | `#EEF0F3` | **L:** 16,43:1 (surface) · **D:** 14,55:1 (surface) | Chữ dữ liệu ô sắc nét ClearType, tiêu đề, chữ header kiểu Table. |
| `--rs-text-label` | `labelText` | `#313941` | `#D1D7DC` | **L:** 11,72:1 (surface) · **D:** 11,44:1 (surface) | Nhãn nút thứ cấp, biểu tượng mặc định, tiêu đề mục popup. |
| `--rs-text-secondary` | `secondaryText` | `#454E58` | `#B4BCC3` | **L:** 8,46:1 (surface) · **D:** 8,64:1 (surface) | Văn bản mô tả, chú giải trạng thái. |
| `--rs-text-muted` | `headerText` | `#3E4751` | `#BCC3CB` | **L:** 9,44:1 (surface), 8,77:1 (header) · **D:** 9,34:1 (surface), 8,38:1 (header) | Chữ header cột `A/B/C`, số dòng `1..N` rõ nét chuẩn Google Sheets/Excel. |
| `--rs-text-disabled` | `disabledText` | `#868D95` | `#6A737B` | *(WCAG miễn cho phần tử khóa)* | Chữ & biểu tượng trạng thái không khả dụng (`disabled`). |
| `--rs-gridline` | `gridLine` | `#DCE0E4` | `#2D3339` | Trang trí *(tách bạch rõ ô)* | Đường kẻ giữa các ô dữ liệu. |
| `--rs-border` | `headBorder` | `#C9D0D6` | `#373E45` | Trang trí | Viền đáy header cột, viền phải header dòng, viền thẻ/popup. |
| `--rs-border-strong` | `borderStrong` | `#B2BCC4` | `#454E58` | Phân tách mạnh | Viền nút thứ cấp, viền hộp nhóm. |
| `--rs-border-control` | `controlBorder` | `#6D7982` | `#808B95` | **L:** 4,46:1 (surface) · **D:** 4,78:1 (surface) | Viền ô nhập liệu (`input`), hộp kiểm (`checkbox`), công tắc chưa bật. |
| `--rs-separator` | `separator` | `#E1E5E9` | `#2C3238` | Trang trí | Đường ngăn giữa các nhóm ribbon và nhóm menu ngữ cảnh. |
| `--rs-accent` | `accent` | `#107EB7` | `#44A2D9` | **L:** 4,48:1 (surface) · **D:** 5,87:1 (surface) | **Màu nhấn duy nhất:** viền vùng chọn, thanh nhấn header, fill-handle, vòng `focus-visible`. |
| `--rs-accent-strong` | `accentStrong` | `#026392` | `#0C6797` | chữ `#FFFFFF`: **L:** 6,56:1 · **D:** 6,17:1 | Nền nút hành động chính (Xuất Excel, Áp dụng, OK) mang chữ trắng. |
| `--rs-accent-text` | `accentText` | `#005D8C` | `#7EC8F2` | **L:** 7,13:1 (surface), 5,71:1 (soft) · **D:** 9,04:1 (surface), 6,48:1 (soft) | Chữ liên kết, chữ header đang chọn, chữ nút bật (`Active`), biểu tượng phễu lọc đang bật. |
| `--rs-accent-indicator` | `accentIndicator` | `#107EB7` | `#55AFE3` | **L:** 3,58:1 (soft), 4,48:1 (surface) · **D:** 4,89:1 (soft), 6,82:1 (surface) | Vòng focus bàn phím trên nền soft, chỉ báo mũi tên sắp xếp đang bật. |
| `--rs-accent-soft` | `selectedHeaderBg` | `#CFEAFA` | `#1C3A4E` | — | Nền header cột/dòng đang chọn, nền nút bật. |
| `--rs-on-accent` | `onAccent` | `#FFFFFF` | `#FFFFFF` | xem `--rs-accent-strong` | Chữ/biểu tượng trên nền `--rs-accent-strong` và thẻ tên đồng đội. |

### 3.2. Màu trạng thái ngữ nghĩa (luôn đi kèm chữ hoặc biểu tượng)

| Trạng thái | Light Text / Ink | Light Soft Bg | WCAG Light (surface / chip) | Dark Text / Ink | Dark Soft Bg | WCAG Dark (surface / chip) |
|---|---|---|---|---|---|---|
| **Thành công** | `#1F6B41` | `#E0F7E9` | 6,49:1 / 5,76:1 | `#67CC95` | `#1E3328` | 8,42:1 / 6,83:1 |
| **Cảnh báo** | `#84550F` | `#FEF2D9` | 6,39:1 / 5,75:1 | `#E4BB5F` | `#3A2E1B` | 9,15:1 / 7,29:1 |
| **Lỗi / Nguy hiểm** | `#B32E2F` | `#FFEBEA` | 6,27:1 / 5,47:1 | `#F1938C` | `#422626` | 7,35:1 / 6,05:1 |
| **Khớp tìm kiếm** | `#804810` | `#FDF1C3` | 7,36:1 / 6,50:1 | `#F3D173` | `#443416` | 11,22:1 / 8,11:1 |

### 3.3. Token Canvas đặc thù của Lưới Bảng Tính

| Thành phần Canvas | Light Mode | Dark Mode | Quy tắc vẽ (kế thừa `ReoGrid`) |
|---|---|---|---|
| **Selection Fill** | `rgba(16, 126, 183, 0.10)` | `rgba(68, 162, 217, 0.17)` | Vẽ **dưới** vạch lưới và chữ (`SelectionFillUnderContent = true`). Ô hiện hành (*active cell*) không phủ tint để giữ độ rõ khi gõ. |
| **Selection Border** | `#107EB7` (`1px`) | `#44A2D9` (`1px`) | Đường viền mảnh quanh toàn vùng chọn; hỗ trợ nhiều vùng (`Ctrl+Click`). |
| **Active Cell Ring** | `#107EB7` (`2px`) | `#44A2D9` (`2px`) | Vẽ dày hướng vào trong (`DrawInnerRing`), không đè ra ngoài biên vùng chọn. |
| **Fill Handle** | Nền `#107EB7`, viền `#FFFFFF` (`1px`) | Nền `#44A2D9`, viền `#1A1F23` (`1px`) | Hình vuông `8×8px` ở góc dưới-phải vùng chọn; đổi con trỏ chuột thành `crosshair`. |
| **Selected Header Bar** | `#107EB7` (`2px`) | `#44A2D9` (`2px`) | Vạch `2px` ở mép đáy header cột và mép phải header dòng thuộc vùng chọn. |
| **Lead Corner Triangle** | `#B2BCC4` | `#454E58` | Tam giác phẳng `8×8px` góc dưới-phải ô chọn tất cả, cách mép `4px`. |
| **Marching Ants (Copy/Cut)** | Nét `#1A2026` (`2px`, dash `[4, 4]`), lót `#FFFFFF` (`4px`) | Nét `#EEF0F3` (`2px`, dash `[4, 4]`), lót `#1A1F23` (`4px`) | Tương phản **L: 16,43:1** / **D: 14,55:1**. Lớp lót `MarchingAntsGapColor` vẽ trước để nét đứt không bị chìm vào viền chọn xanh. Tốc độ pha ~`10fps` (dừng khi `prefers-reduced-motion`). |
| **Frozen Edge Shadow** | `linear-gradient`: `rgba(26, 32, 38, 0.14)` → `rgba(26, 32, 38, 0)` (`6px`) | `linear-gradient`: `rgba(0, 0, 0, 0.44)` → `rgba(0, 0, 0, 0)` (`6px`) | **Không** vẽ đường kẻ xám cứng. Chỉ vẽ bên phải cột cố định khi `scrollX > 0` (chỉ kéo dài tới đáy hàng cuối) và bên dưới hàng cố định khi `scrollY > 0`. |
| **Docked Scrollbar Gutter & Pill Thumb** | Rãnh `#F7F9FA` (viền `#E1E5E9`), con trượt `#BAC2C8` (hover `#929DA6`, kéo `#737F88`) | Rãnh `#161A1F` (viền `#2C3238`), con trượt `#535C65` (hover `#77828C`, kéo `#A9B2BB`) | Rãnh chuyên biệt `14px` tách rời không che ô; con trượt viên thuốc dày `8px` (hover/kéo nở `10px`), dài tối thiểu dọc `40px` / ngang `48px`, `cursor: default`. |
| **Find Match Wash (trên ô)** | `rgba(232, 164, 40, 0.20)` (ô khớp hiện tại `0.38` + viền `#B7791F`) | `rgba(243, 209, 115, 0.22)` (ô khớp hiện tại `0.38` + viền `#F3D173`) | Phủ dưới chữ ô để không che nội dung. |

### 3.4. Quy tắc `CellInkMap` cho Dark Mode (hiển thị không làm hỏng dữ liệu `.xlsx`)

Kế thừa nguyên bản thuật toán đã kiểm chứng từ kiến trúc `CellInkMap` của `ReoGrid` (chỉ áp dụng lúc vẽ trên màn hình; tuyệt đối không thay đổi dữ liệu lưu, `.xlsx` xuất ra, bản in, clipboard hay lịch sử Undo):
1. **Ô không có nền và không có màu chữ riêng:** lấy `--rs-bg-surface` (`#1A1F23`) và `--rs-text-primary` (`#EEF0F3`).
2. **Ô có màu nền riêng (`fill`) nhưng không có màu chữ riêng (`AutoInk`):** giữ màu chữ theme nếu độ tương phản với nền ô đạt `>= 3,0:1`; ngược lại tự chọn giữa mực tối `InkOnLightFill = #1A2026` và mực sáng `InkOnDarkFill = #EEF0F3` tùy bên nào tương phản cao hơn (ví dụ ô tô đỏ nhạt `#FFC7CE` giữ chữ tối sắc nét ngay trong Dark Mode).
3. **Ô không có nền riêng nhưng có màu chữ riêng (`ReadableInk`):** ở Light Mode vẽ nguyên bản; ở Dark Mode nếu độ tương phản màu chữ với `#1A1F23` dưới `3,0:1`:
   - Nếu độ bão hòa HSL `< 0.12` (đen, xám trung tính): ánh xạ thẳng sang `#EEF0F3`.
   - Nếu có sắc độ (`>= 0.12`): giữ nguyên `Hue` và `Saturation`, tăng `Lightness` bằng tìm kiếm nhị phân cho tới khi đạt `>= 4,5:1` trên `#1A1F23`.
4. **Viền ô lưu trong dữ liệu (`BorderColor`):** ở Dark Mode nếu viền khác màu gridline và tương phản với `#1A1F23` dưới `3,0:1`, tự nâng `Lightness` cùng `Hue/Saturation` lên `>= 3,0:1`.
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

Khối CSS đầy đủ nằm ở `packages/theme/src/tokens.css`; tài liệu không chép lại để tránh lệch số.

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
- **Bốn mức bo góc:**
  - Nhỏ (`--rs-radius-sm`): `7px` — nút lệnh, ô nhập, nút trong popup, hàng menu.
  - Vừa (`--rs-radius-md`): `10px` — thẻ trang tính, ô số liệu, nút trong chân hộp thoại.
  - Thẻ (`--rs-radius-card`, `--rs-radius-menu`): `12px` — thẻ nhóm lệnh, tấm bảng tính, mục danh mục, menu, bảng lọc.
  - Lớn (`--rs-radius-lg`): `16px` — hộp thoại, thẻ mẫu, thẻ tệp gần đây.
  - Quy tắc góc lồng nhau: `innerRadius = max(0, outerRadius - padding)`.

- **Hai bố cục, một bộ thành phần:** `.rs-root[data-nav]` do `element.ts` đặt theo kích thước vùng chứa.
  - `rail` khi rộng `>= 1100px` và cao `>= 560px`: danh mục đứng dọc bên trái, mặt làm việc bo góc `14px` phía khung, lề `10px`, các tấm cách nhau `8px`.
  - `top` ở vùng nhỏ hơn, hoặc khi có `ribbon="top"`: danh mục nằm trong thanh đậm phía trên, lưới dùng trọn chiều rộng, thẻ lệnh bỏ tên nhóm. Dưới `640px` các nhóm dùng chung một thẻ.

### 4.2. Bảng kích thước chuẩn các thành phần (px ở 96 DPI / 100% zoom)

| Thành phần | Kích thước chuẩn | Chi tiết cấu tạo |
|---|---|---|
| **Hàng dữ liệu (`Row`)** | Cao mặc định `30px` (tối thiểu `20px`) | Đệm chữ trái/phải `8px` (Sheet) / `10px` (Table); căn dọc mặc định `middle`; chữ dài hơn ô vẽ tràn sang các ô trống liền kề theo hướng căn lề và dừng trước ô có dữ liệu; số, ô gộp và ô bật ngắt dòng không tràn. Hình đang chọn: khung `1px` + 8 núm `8×8px` nền trắng viền `--rs-accent`. |
| **Cột dữ liệu (`Column`)** | Rộng mặc định `120px` (tối thiểu `36px`) | Vùng bắt kéo giãn cột `±4px` tại mép phải header; nháy đúp tự động auto-fit cộng đệm + nút lọc. |
| **Header cột (`Column Header`)** | Cao `28px` (Sheet) · `32px` (Table) | Chữ `12px/600`; Sheet căn giữa (`A, B, C`), Table căn trái đệm `10px`; nút phễu lọc `18×18px` bo `4px` cách mép phải `4px`. |
| **Header dòng (`Row Header`)** | Rộng `44px` (Sheet) · `40px` (Table) | Chữ `11px/600` `tabular-nums` căn giữa; tự mở rộng khi số dòng vượt 5 chữ số (`>= 100.000`). Ô góc `44×28px` chứa tam giác `8px` cách mép `4px`. |
| **Thanh tiêu đề (`Desktop Topbar`)** | Cao `40px`, lề ngang `12px`, nền `--rs-frame` | Logo `24×24px` (chữ `RSpreadsheet` chỉ hiện khi chưa mở tài liệu) + nút `Mẫu mới` cao `28px` + dải tài liệu (thẻ cao `30px` bo `10px`; tài liệu đang mở là viên sáng `--rs-bg-surface`) + nút `+` `28×28px` + `Ngôn ngữ` và `Sáng/Tối`. Không lặp lại các nút Tệp/Lưu/In/LAN của thanh danh mục. |
| **Thanh danh mục (`Category Rail`, `.rs-ribbon-bar`)** | Dọc: rộng `76px` (cảm ứng `112px`) · Ngang: cao `40px`; nền `--rs-frame` | Trên cùng nút `Tệp` `60×46px`; giữa là 6 danh mục `role="radio"` rộng `60px`, cao tối thiểu `50px`, biểu tượng `20px` trên nhãn `11px`, vạch `3px` `--rs-frame-mark` ở mép trái mục đang mở; dưới cùng các nút hằng ngày xếp hai cột (`Hoàn tác`, `Làm lại`, `Lưu`, `Lưu thành`, `In`, `Tìm kiếm`, `Sáng/Tối`, thu gọn). Mũi tên lên/xuống và trái/phải đều chuyển danh mục. Bản ngang bỏ biểu tượng, vạch nằm dưới nhãn. |
| **Thẻ nhóm lệnh (`.rs-ribbon-group`)** | Cao `86px` có tên nhóm (`72px` ở bản ngang), bo `12px`, nền `--rs-bg-card`, cách nhau `5px` | Ruột luôn cao đúng `60px`: nút lớn dọc (`.rs-rb-tile`, biểu tượng `20px` màu nhấn + nhãn `11px/600`) hoặc ma trận hai hàng `28px` + khe `4px`. Tên nhóm `10,5px` ở đáy lấy từ `aria-label`, nên trình đọc màn hình và mắt thấy cùng một tên. Chỉ gắn DOM của danh mục đang mở. `compact-toolbar` thu lại còn một thẻ `40px`. |
| **Tấm bảng tính (`Formula Bar` + lưới)** | Bo `12px`, viền `1px`, lề `10px` (tràn viền ở bản ngang) | Thanh công thức cao `34px` là đầu tấm: `Name Box` `104×28px` dạng viên nền `--rs-bg-page`, vạch dọc `1px`, nhãn `fx`, ô nhập không viền có vạch nhấn `2px` khi đang gõ; kéo mép dưới để giãn. Lưới là thân tấm. |
| **Chân trang (`Sheet Tabs & Footer`)** | Cao `42px` (`36px` ở bản ngang), nằm trên nền trang | Trái: nút Danh sách tất cả, dải thẻ dạng viên cao `28px`, thẻ đang mở nền trắng trượt từ thẻ cũ sang, màu thẻ là vạch `3px` ở đáy, nút `+`. Phải: `Đếm`, `Tổng`, `TB`, `Min`, `Max` trong một viên trắng (bấm để chép), nút chế độ xem liền khối, thu phóng. |
| **Menu ngữ cảnh (`Context Menu`)** | Rộng tối thiểu `188px`, hàng cao `32px` | Đệm khung `6px`, bo góc `12px`, bóng E2; đệm hàng ngang `8px`, bo `7px` khi rê chuột, biểu tượng `16px` cách chữ `12px`, phím tắt căn phải màu `--rs-text-muted`, vạch ngăn `1px`. Mục xóa dùng `--rs-error`. |
| **Hộp thoại (`.rs-dialog`)** | Bo `16px`, lề `20px` | Tiêu đề `17px/700` không có vạch dưới; chân hộp thoại là dải nền `--rs-bg-page` với nút cao `34px`, rộng tối thiểu `84px`. Bảng neo bên phải (thống kê cột) dùng cùng khuôn, chân nằm sát đáy. |
| **Bảng lọc cột (`Filter Popup`)** | Rộng `296px`, mở cách header `4px` | Bo `8px`, bóng E2; cụm Sắp xếp & Xóa lọc (hàng `32px`); ô tìm kiếm `32px` bo `6px` kèm nút xóa `20×20px`; danh sách ảo hóa `4–8` hàng hiển thị (mỗi hàng `28px`, checkbox `16×16px` bo `4px`, số đếm bên phải `tabular-nums`, thanh cuộn `6px` cách mép `2px`); chân popup đệm `12px` chứa nút `Hủy` / `OK` cao `30px`, rộng tối thiểu `76px` bo `6px`. |
| **Màn hình Bắt đầu & Kho Mẫu (`Start Screen`)** | Dải đầu màu khung + lưới mẫu `repeat(auto-fill, minmax(216px, 1fr))` + thẻ `Gần đây` rộng `312px` | Hiển thị khi chưa mở tài liệu nào (`0` WASM engine) hoặc như lớp phủ qua nút `Mẫu mới`. Dải đầu nối liền thanh tiêu đề, có lưới kẻ mờ, tiêu đề `28px/700` và hai việc hay làm nhất: `Bảng tính trống` (`Ctrl+N`), `Mở bảng tính khác...` (`Ctrl+O`). Hàng thẻ mẫu đầu tiên đứng nửa trên dải đầu, nửa trên nền trang. Mỗi mẫu là một thẻ bo `16px` chứa bảng tính thu nhỏ thật tỷ lệ `16:10`. `Gần đây` lưu tối đa `15` tệp, đứng yên khi cuộn. |
| **Vùng chạm (Hit Target)** | Chuột `>= 24×24px` · Cảm ứng `>= 44×44px` | Mọi nút công cụ, đóng mở tab, nút lọc, thẻ mẫu và nút gỡ tệp gần đây đều giữ vùng bấm tối thiểu theo chuẩn thiết bị. |

### 4.3. Chiều sâu & Kính mờ
- **Thứ bậc tạo lớp:** khác biệt màu nền → viền mảnh `1px` → bóng đổ nhiều lớp cùng hướng sáng từ trên xuống (E1 thẻ lưới, E2 popup/menu/filter, E3 hộp thoại).
- **Kính mờ (`backdrop-filter`):** **không dùng** cho thẻ lưới, ô dữ liệu hay bảng; chỉ cho phép nhẹ ở thanh điều khiển nổi trên vùng cuộn nếu có nền đặc dự phòng (`@supports not (backdrop-filter: blur(8px))`) và chữ vẫn giữ `>= 4,5:1`.

---

## 5. Chuyển động

Mỗi chuyển động phải cho biết phần tử từ đâu ra, đi về đâu, hoặc vừa có việc gì xảy ra; không có lý do thì bỏ.

**Ba luật:**
1. **Lưới không chờ:** gõ, chọn, cuộn và kéo có `0ms` chuyển động.
2. **Trạng thái đến trước, chuyển động theo sau:** CSS đã hiện đúng kết quả ngay khung hình đầu; `motion.ts` chỉ trượt nó từ chỗ cũ tới. Popup đóng là đóng hẳn, bản mờ dần chỉ là bản sao không bấm được, nằm trong shadow root đóng.
3. **Vào chậm hơn ra:** mở `150–220ms`, đóng `100–140ms`.

| Tình huống | Thời lượng | Cách chuyển động | Ý tưởng từ |
|---|---:|---|---|
| **Thao tác lặp tần suất cao** (mũi tên, Tab, Enter, gõ/xóa ô, chọn chuột, kéo fill-handle, cuộn) | **`0ms`** | Không chuyển động | — |
| **Nhấn nút** (`--rs-duration-press`) | `80ms` | Nút lệnh: chỉ biểu tượng thu nhỏ, nút giữ nguyên cỡ. Hoàn tác / Làm lại xoay theo chiều của nó. Nút chính và phụ: `scale(0.97)` | Animate UI (Icons) |
| **Rê chuột, đổi màu, viền ô nhập** (`--rs-duration-hover`) | `120ms` | Chỉ đổi màu; ô đang gõ có quầng sáng `4px` | Cult UI (Halo Input) |
| **Nền và vạch của danh mục, viên thẻ trang tính, nút chế độ xem, hàng đang trỏ trong menu, gợi ý hàm** (`--rs-duration-glide`) | `160ms` | Một vệt chọn duy nhất trượt từ mục cũ sang mục mới, đi tiếp từ giữa đường khi bị ngắt | Motion Primitives (Animated Background), Animate UI (Tabs, Dropdown Menu), Aceternity UI (Tabs) |
| **Đổi danh mục** | `180ms` | Nhóm lệnh vào từ phía của thẻ vừa chọn (`12px`) | Cult UI (Direction Aware Tabs) |
| **Menu, popup lọc, gợi ý, tìm kiếm** | Vào `150ms` · Ra `100ms` | Mở từ đúng nút hoặc điểm bấm | Animate UI (Dropdown Menu), Cult UI (Popover) |
| **Hộp thoại** | Vào `220ms` · Ra `140ms` | Dâng `10px`, nền tối mờ dần cùng lúc; hộp thoại nối tiếp giữ nguyên nền | Aceternity UI (Animated Modal) |
| **Ô đánh dấu** | `160ms` | Dấu tích bật từ giữa ô | Animate UI (Checkbox) |
| **Thông báo** | `220ms` | Dâng `8px`, chấm màu bật sau | Animate UI (Toast), Cult UI (Halo Toast) |
| **Điền xong một vùng** | `420ms` | Vùng vừa điền sáng lên một lần rồi tắt; phủ trên canvas, không vẽ lại lưới | React Bits (Micro Interactions) |
| **Tổng, trung bình ở chân trang đổi số** | `200ms` | Chỉ số vừa đổi hiện dần; đang kéo chọn thì không | Animate UI (Sliding Number) |
| **Thẻ trang tính** | `180ms` | Thẻ đổi chỗ trượt tới chỗ mới, thẻ mới dâng lên | Motion Primitives (Drag to Reorder) |
| **Thanh tải** | `1,2s` lặp | Đầu thanh ánh cam gỉ | Libraries.dev (Border Beam) |
| **Kho mẫu của ứng dụng desktop** | `320ms`, lệch `25ms` | Thẻ mẫu lần lượt dâng lên, bấm được ngay; rê chuột nhấc `3px` | Aceternity UI (Card Hover Effect), React Bits |

Các thư viện trên chỉ được tham khảo ý tưởng; không có dòng mã nào chép từ chúng. React Bits và Animate UI dùng giấy phép MIT kèm Commons Clause, Aceternity UI có điều khoản riêng, nên mã của ba nơi này không được đưa vào kho.

- **Kỷ luật hiệu năng:** chuyển động chỉ dùng `transform`, `scale`, `rotate`, `translate`, `opacity` và màu; **cấm** `width`, `height`, `top/left`, `margin`. Ngoại lệ duy nhất là độ dài thanh tải, vì nó là số liệu.
- **Tôn trọng `prefers-reduced-motion: reduce`:** không gì trượt, phóng, xoay hay lặp; Marching Ants đứng yên; popup và hộp thoại chỉ mờ hiện trong `<= 110ms`. Chức năng không đổi.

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
