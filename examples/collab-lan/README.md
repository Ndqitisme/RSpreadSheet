# LAN Real-Time Collaboration Example (`examples/collab-lan`)

Ví dụ cộng tác trực tiếp qua mạng nội bộ (LAN) giữa **2 tab trình duyệt** sử dụng `<r-spreadsheet>`, `@rspreadsheet/wasm`, và `LanCollabClient` + `createOfflineOpStore` (IndexedDB) từ `@rspreadsheet/collab` kết nối tới máy chủ `rspreadsheet-server` (`RSWS v1`).

## Tính năng minh họa

- Xác thực **mã PIN 6 số** qua khung bắt tay nhị phân `CLIENT_HELLO` / `SERVER_WELCOME`.
- **Con trỏ & vùng chọn đa người dùng** (`PRESENCE_UPDATE` tiết lưu tối đa 20 gói/giây, bảng màu phân biệt 12 slot từ `@rspreadsheet/theme`).
- **Hoàn tác theo từng peer (Per-Peer Undo):** Tab A sửa ô `A1`, Tab B sửa ô `B1`, khi Tab A bấm **Hoàn tác (Peer Undo)** chỉ lùi đúng thao tác của Tab A mà không ảnh hưởng dữ liệu Tab B.
- **Hàng đợi ngoại tuyến (Offline-First IndexedDB):** Nếu dừng máy chủ tạm thời và tiếp tục gõ, các `OP_DELTA` được lưu bền vững vào IndexedDB (`IndexedDbOpStore`) và tự phát lại (replay) cho tới khi nhận `ACK_CHECKPOINT` khi máy chủ chạy lại.

## Cách chạy thử 2 tab trình duyệt

### Bước 1: Khởi động máy chủ LAN cục bộ

Từ thư mục gốc repo (đã build `rspreadsheet-server`):

```bash
# Chạy binary Rust trực tiếp với mã PIN cố định để thử nhanh
RSPREADSHEET_PIN=482910 cargo run --release -p rspreadsheet-server -- --bind 127.0.0.1 --port 8787 --room demo-lan --data-dir ./tmp-collab-data
```

Hoặc dùng gói CLI `@rspreadsheet/server`:

```bash
RSPREADSHEET_PIN=482910 npx @rspreadsheet/server --bind 127.0.0.1 --port 8787 --room demo-lan --data-dir ./tmp-collab-data
```

### Bước 2: Phục vụ tệp tĩnh từ thư mục gốc repo

Trong một terminal khác tại thư mục gốc repo:

```bash
python -m http.server 8080
```

### Bước 3: Mở 2 tab trình duyệt và đồng bộ

1. Mở Tab 1 tại `http://localhost:8080/examples/collab-lan/`.
2. Nhập PIN `482910`, tên `Người dùng A`, rồi bấm **Kết nối**.
3. Bấm **Mở Tab thứ 2** (tự điền sẵn phòng `demo-lan`, PIN `482910`, tên `Người dùng B`) và bấm **Kết nối**.
4. Gõ công thức hoặc số ở Tab 1 → quan sát dữ liệu và con trỏ đồng bộ tức thì sang Tab 2.
5. Thử dừng `rspreadsheet-server` (Ctrl+C), gõ thêm vài ô ở Tab 1 để thấy bộ đếm **Hàng đợi offline (IndexedDB)** tăng lên, rồi bật lại server để thấy dữ liệu tự nối lại và hội tụ.
