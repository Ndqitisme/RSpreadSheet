# Hướng dẫn Tự Triển khai Máy chủ Cộng tác LAN / On-Premise (`rspreadsheet-server`)

`rspreadsheet-server` là máy chủ cộng tác bảng tính thời gian thực (`RSWS v2`) viết bằng Rust (`#![forbid(unsafe_code)]`, `0` phụ thuộc cơ sở dữ liệu ngoài), lưu bền vững bằng Write-Ahead Log `.rswal` có kiểm tổng CRC-32 và ghi tệp `.xlsx` nguyên tử kèm bản sao lưu `.xlsx.bak`.

---

## 1. Ba Cách Khởi chạy

### Cách 1: Binary Rust độc lập (`rspreadsheet-server`)

```bash
# Chế độ nhiều phòng (tự sinh PIN 6 số bằng CSPRNG và in ra console tương tác)
rspreadsheet-server --bind 0.0.0.0 --port 8787 --data-dir ./rspreadsheet-data

# Chế độ chia sẻ 1 tệp .xlsx cụ thể + lưu nguyên tử mỗi 30 giây
RSPREADSHEET_PIN=482910 rspreadsheet-server \
  --bind 0.0.0.0 \
  --port 8787 \
  --xlsx ./du-toan-q4.xlsx \
  --save-interval-secs 30
```

### Cách 2: Node.js CLI (`npx @rspreadsheet/server`) & API lập trình

CLI `@rspreadsheet/server` tự động định vị binary native (hoặc dùng `RSPREADSHEET_SERVER_BIN`), **luôn chuyển mọi cờ bí mật (`--pin`, `--token`, `--read-only-token`, `--hmac-secret`) sang biến môi trường `RSPREADSHEET_*`** để không lộ bí mật trong danh sách tiến trình (`ps` / `Get-Process`).

```bash
# Chạy qua CLI
RSPREADSHEET_TOKEN="rw-secret-token" \
RSPREADSHEET_READ_ONLY_TOKEN="ro-viewer-token" \
npx @rspreadsheet/server --bind 0.0.0.0 --port 8787 --room finance-q4 --data-dir ./data
```

Nhúng trực tiếp trong ứng dụng Node.js:

```ts
import { startRSpreadsheetServer } from '@rspreadsheet/server';

const handle = await startRSpreadsheetServer({
  bind: '127.0.0.1',
  port: 8787,
  room: 'finance-q4',
  dataDir: './data',
  pin: '482910', // Tự động truyền qua RSPREADSHEET_PIN (không xuất hiện trong argv)
  saveIntervalSecs: 30,
});

console.log('Health URL:', handle.healthUrl);
// Dừng êm để flush WAL và lưu .xlsx nguyên tử:
await handle.stop();
```

### Cách 3: Docker & Docker Compose (Non-root UID `10001`)

Kho mã cung cấp sẵn [`packages/server/Dockerfile`](../packages/server/Dockerfile) (multi-stage `rust:1.89-bookworm` → `debian:bookworm-slim`, người dùng không đặc quyền `rspreadsheet` **UID/GID `10001`**, `STOPSIGNAL SIGINT`, `HEALTHCHECK` tới `/health`) và [`packages/server/docker-compose.yml`](../packages/server/docker-compose.yml) (`read_only: true`, `no-new-privileges:true`, `tmpfs: /tmp`).

1. Tạo tệp `.env` cạnh `packages/server/docker-compose.yml` (không đưa `.env` lên Git):

```env
RSPREADSHEET_PORT=8787
RSPREADSHEET_ROOM=finance-q4
RSPREADSHEET_PIN=482910
# Hoặc dùng Bearer / HMAC thay cho PIN:
# RSPREADSHEET_TOKEN=<random-rw-token>
# RSPREADSHEET_READ_ONLY_TOKEN=<random-ro-token>
# RSPREADSHEET_HMAC_SECRET=<random-32-byte-secret>
RSPREADSHEET_SAVE_INTERVAL_SECS=30
```

2. Build và chạy từ `packages/server/`:

```bash
cd packages/server
docker compose up -d --build
```

> **Lưu ý quyền thư mục khi đổi từ named volume sang host bind mount:** Container chạy dưới **UID/GID `10001`**. Nếu thay `rspreadsheet-data:/data` bằng `./data:/data`, hãy cấp quyền trước:
> ```bash
> mkdir -p ./data && sudo chown -R 10001:10001 ./data
> ```

---

## 2. Bảng Cờ Lệnh & Biến Môi trường (Đối chiếu `main.rs` & `@rspreadsheet/server`)

Khi cùng đặt cả hai, **cờ CLI ghi đè biến môi trường**. Luôn ưu tiên đặt bí mật qua biến môi trường.

| Cờ CLI | Biến môi trường | Mặc định | Ý nghĩa |
|---|---|---|---|
| `--bind <IP>` | `RSPREADSHEET_BIND` | `0.0.0.0` | Địa chỉ IP lắng nghe (IPv4/IPv6). |
| `--port <PORT>` | `RSPREADSHEET_PORT` | `8787` | Cổng TCP (`0` = để hệ điều hành cấp cổng động). |
| `--room <ROOM_ID>` | `RSPREADSHEET_ROOM` | `default` *(hoặc suy từ tên `--xlsx`)* | Khóa cố định 1 phòng (`[a-zA-Z0-9_-]{1,64}`, chặn path traversal & tên thiết bị Windows). |
| `--data-dir <DIR>` | `RSPREADSHEET_DATA_DIR` | `rspreadsheet-data` *(hoặc `.rspreadsheet-wal` cạnh `--xlsx`)* | Thư mục lưu `.rswal` WAL và `.xlsx` bền vững (không bao giờ mặc định vào `%TEMP%`). |
| `--xlsx <FILE.xlsx>` | `RSPREADSHEET_XLSX` | *(không)* | Chia sẻ 1 tệp `.xlsx` cụ thể kèm lưu nguyên tử & sao lưu `.xlsx.bak`. |
| `--timezone <OFFSET>` | `RSPREADSHEET_TIMEZONE` | `UTC` | Múi giờ của phòng cộng tác (`UTC`, `Z`, `+07:00`, `-05:00`, `-720..+840` phút), đồng bộ qua `SERVER_WELCOME` để `TODAY()`/`NOW()` khớp nhau giữa các máy khách và bản xuất từ máy chủ. |
| `--pin <6-DIGITS>` | `RSPREADSHEET_PIN` | *(tự sinh CSPRNG nếu không có auth nào khác)* | Mã PIN 6 chữ số (`000000..999999`) quyền đọc-ghi. |
| `--token <TOKEN>` | `RSPREADSHEET_TOKEN` | *(không)* | Bearer token tĩnh quyền đọc-ghi (`ReadWrite`). |
| `--read-only-token <TOKEN>` | `RSPREADSHEET_READ_ONLY_TOKEN` | *(không)* | Bearer token tĩnh quyền chỉ xem (`ReadOnly`, phải khác `--token`). |
| `--hmac-secret <SECRET>` | `RSPREADSHEET_HMAC_SECRET` | *(không)* | Khóa bí mật xác thực token có chữ ký `HMAC-SHA256` (`rsws1.*`). |
| `--static-dir <DIR>` | `RSPREADSHEET_STATIC_DIR` | *(không)* | Phục vụ thư mục giao diện web tĩnh (từ chối nếu trùng/bao trùm `--data-dir` hoặc `--xlsx`). |
| `--save-interval-secs <SECS>` | `RSPREADSHEET_SAVE_INTERVAL_SECS` | `30` | Chu kỳ tự động lưu `.xlsx` nguyên tử (`0` = chỉ lưu khi tắt máy chủ). |
| `--allowed-origin <ORIGIN>` | `RSPREADSHEET_ALLOWED_ORIGINS` | *(chỉ mặc định nội bộ)* | Cho phép thêm `Origin` trình duyệt WebSocket (lặp được nhiều lần trên CLI hoặc phân tách dấu phẩy qua env; khớp chính xác `scheme://host[:port]`, không hỗ trợ `*`). |
| *(chỉ wrapper Node)* | `RSPREADSHEET_SERVER_BIN` | *(tự dò)* | Đường dẫn tường minh tới tệp thực thi `rspreadsheet-server`. |
| `-h`, `--help` | — | — | In hướng dẫn sử dụng. |
| `-V`, `--version` | — | — | In phiên bản máy chủ. |

---

## 3. Ba Cơ chế Xác thực & Phòng chống Tấn công

Mọi điểm cuối HTTP và bắt tay WebSocket `CLIENT_HELLO` đều đi qua một cổng kiểm soát thống nhất (`AuthManager::verify_room_access`):

1. **Mã PIN 6 số (`RSPREADSHEET_PIN` / `--pin`):**
   - Nếu không cấu hình cơ chế xác thực nào khác, máy chủ tự sinh mã PIN 6 chữ số bằng CSPRNG khi khởi động và chỉ in ra console tương tác (`IsTerminal`), tự ẩn khi stdout bị chuyển hướng sang tệp log hoặc pipe.
   - Mã PIN đã cấu hình sẵn qua `RSPREADSHEET_PIN` / `--pin` không bao giờ được in ra stdout hay log. Khi chạy nền / Docker / chuyển hướng log, hãy luôn cấu hình rõ `RSPREADSHEET_PIN`, `RSPREADSHEET_TOKEN` hoặc `RSPREADSHEET_HMAC_SECRET`.
   - So sánh hằng thời gian (SHA-256 + `subtle::ConstantTimeEq`).
2. **Bearer Token tĩnh (`RSPREADSHEET_TOKEN` & `RSPREADSHEET_READ_ONLY_TOKEN`):**
   - Tách rõ 2 vai trò: `ReadWrite` (được gửi `OP_DELTA`) và `ReadOnly` (xem dữ liệu, xuất `.xlsx`, trao đổi con trỏ `PRESENCE_UPDATE`, nhưng mọi `OP_DELTA` bị từ chối và không tạo phòng rác trên đĩa).
   - Hỗ trợ gửi qua header `Authorization: Bearer <token>`, `X-Room-Pin`, hoặc khung `CLIENT_HELLO`.
3. **Token năng lực có chữ ký `HMAC-SHA256` (`RSPREADSHEET_HMAC_SECRET`):**
   - Định dạng: `rsws1.<hex_claims>.<hex_sig>` chứa `room` (ID phòng cụ thể hoặc `"*"`), vai trò (`ReadOnly`/`ReadWrite`) và thời điểm hết hạn `exp_unix_ms`.
   - Khi nhận `CLIENT_HELLO`, máy chủ luôn đối chiếu lại đúng `room_id` đích và `exp_unix_ms` để chặn tái sử dụng token chéo phòng hoặc quá hạn.

### Kiểm soát `Origin` WebSocket (chống CSWSH)

Khi trình duyệt hoặc WebView mở kết nối WebSocket tới `/ws` hoặc `/ws/{room}`, máy chủ luôn kiểm tra header `Origin` trước bước xác thực:

- **Cho phép sẵn:** kết nối không có header `Origin` (client Node/Rust/CLI), loopback (`localhost`, `127.0.0.1`, `[::1]`), WebView của ứng dụng Desktop (`rspreadsheet://localhost`, `http(s)://rspreadsheet.localhost`), control WinForms (`https://rspreadsheet.local`, đúng `https` và không có cổng), và cùng nguồn khớp với header `Host`.
- **Chặn mặc định (`403 Forbidden`):** `Origin: null`, trang web ngoài không tin cậy, giao diện web chạy khác cổng trên tên máy nội bộ (ví dụ `http://maychu:3000` gọi tới `Host: maychu:8787`), hoặc chạy trên máy LAN khác (`http://192.168.1.10:3000` gọi tới `192.168.1.20:8787`). Khi chặn, máy chủ ghi rõ giá trị `Origin` bị từ chối và cách mở khóa ra `stderr`.
- **Mở thêm nguồn tin cậy:** dùng cờ lặp `--allowed-origin <ORIGIN>`, biến môi trường `RSPREADSHEET_ALLOWED_ORIGINS` (phân tách bằng dấu phẩy), hoặc `allowedOrigins` trong `startRSpreadsheetServer(...)`. Máy chủ so khớp chính xác `scheme + host + port` và **không hỗ trợ ký tự đại diện `*`**.

```bash
rspreadsheet-server \
  --bind 0.0.0.0 --port 8787 \
  --allowed-origin http://maychu:3000 \
  --allowed-origin http://192.168.1.10:3000
```

### Giới hạn mặc định bảo vệ tài nguyên

- **Chống brute-force theo IP:** tối đa `5` lần xác thực sai trong cửa sổ `60 giây` → khóa IP đó `60 giây` (`429 Too Many Requests` / `RSWS RATE_LIMITED`).
- **Giới hạn WebSocket:** tối đa `1.024` kết nối đồng thời, `128` bắt tay chờ xác thực đồng thời, giới hạn khung trước xác thực `256 KiB` (nâng lên tối đa `16 MiB` sau khi `CLIENT_HELLO` hợp lệ), timeout bắt tay `10 giây`, tiết lưu `PRESENCE_UPDATE` tối đa `20 gói/giây` (`>= 50 ms`), và token-bucket `OP_DELTA` (`200 gói/giây`, burst `400`).

---

## 4. Độ bền Dữ liệu: WAL `.rswal` & Lưu `.xlsx` Nguyên tử

### Write-Ahead Log `.rswal` (`RSWAL\x01`)

- Mỗi phòng lưu nối tiếp các `OP_DELTA` vào `<room>.rswal` (header `20 byte` có `RSWAL\x01` + CRC-32; mỗi bản ghi có header `17 byte` kèm CRC-32 trên toàn bộ payload).
- Khi khởi động lại sau mất điện đột ngột, nếu bản ghi cuối bị ghi dở hoặc sai CRC-32, máy chủ tự cắt gọn an toàn về ranh giới bản ghi hợp lệ gần nhất và `fsync` trước khi mở nhận kết nối.

### Quy trình lưu `.xlsx` nguyên tử (5 bước)

1. Xuất `Workbook` ra bộ đệm `.xlsx`, từ chối nếu rỗng (`0 B`) hoặc vượt ngưỡng `max_xlsx_file_bytes` (`128 MiB`).
2. Ghi ra `<file>.xlsx.tmp`, `flush()` và gọi `File::sync_all()` (`fsync`).
3. Đọc ngược `<file>.xlsx.tmp` từ đĩa, kiểm tra toàn vẹn OPC ZIP + CRC-32 + sự tồn tại của `[Content_Types].xml` và `xl/workbook.xml`. Nếu hỏng, xóa `.tmp` và giữ nguyên tệp gốc.
4. Nếu `<file>.xlsx` cũ đang hợp lệ, giữ lại bản sao lưu an toàn `<file>.xlsx.bak`.
5. Thay thế nguyên tử `<file>.xlsx.tmp` → `<file>.xlsx`.

### Hạn mức lưu trữ mặc định (`StorageLimits`)

- 1 bản ghi delta `RSOP` / khung `RSWS`: tối đa **`16 MiB`**
- 1 bản chụp nén `CompactedSnapshot` (`RSSN v2`): tối đa **`512 MiB`** (tách riêng khỏi giới hạn khung WebSocket; nếu nén thất bại vẫn ưu tiên lưu `.xlsx` và giãn chu kỳ thử lại)
- 1 tệp `.rswal`: tối đa **`512 MiB`**
- 1 tệp `.xlsx`: tối đa **`128 MiB`**
- Tổng dung lượng `--data-dir`: tối đa **`2 GiB`**

### Múi giờ chuẩn trong phòng cộng tác (`NOW()`, `TODAY()` và định dạng theo ngày)

- Khi mở bảng tính cục bộ (không kết nối phòng cộng tác), `NOW()`, `TODAY()` và quy tắc định dạng có điều kiện theo thời gian (`TimePeriod`, ví dụ *Hôm nay*) luôn dùng **múi giờ cục bộ của trình duyệt/hệ điều hành** (tự cập nhật khi chuyển giờ mùa hè DST).
- Khi kết nối vào một phòng cộng tác trên `rspreadsheet-server`, mặc định mọi thành viên dùng chung **UTC (`+00:00`)**. Đội nhóm làm việc trong cùng một múi giờ có thể đặt múi giờ chung cho phòng qua cờ `--timezone` (ví dụ `--timezone +07:00`) hoặc biến môi trường `RSPREADSHEET_TIMEZONE=+07:00` (chấp nhận `UTC`, `±HH:MM`, `UTC±H`, hoặc số phút `-720..=840`; cờ CLI ghi đè biến môi trường). Máy chủ gửi múi giờ phòng qua `SERVER_WELCOME` để mọi trình duyệt/ứng dụng và tệp `.xlsx` xuất ra từ máy chủ luôn tính `TODAY()`, `NOW()` và quy tắc `TimePeriod` trùng khớp tuyệt đối; khi rời phòng, múi giờ cục bộ của thiết bị được khôi phục ngay.

---

## 5. Danh mục HTTP & WebSocket Endpoints

| Endpoint | Phương thức | Xác thực | Mô tả |
|---|---|---|---|
| `/health` | `GET` | Kiểm IP lockout | Trả JSON `{ "status": "ok", "protocol": "rsws-v2", "protocol_version": 2, "active_rooms": N }`. |
| `/api/rooms/{room}/info` | `GET` | Bắt buộc | Trả thống kê phòng (`active_peers`, `sheet_count`, `oplog_len`, `wal_bytes`, `dirty_since_save`, `role`, `room_timezone_offset_minutes`). |
| `/api/rooms/{room}/export.xlsx` | `GET` | Bắt buộc | Tải về ảnh chụp `.xlsx` mới nhất của phòng. |
| `/ws` và `/ws/{room}` | `GET` (Upgrade) | Qua `CLIENT_HELLO` (hoặc HTTP header) | Kênh nhị phân `RSWS v2` đồng bộ `OP_DELTA`, `PRESENCE_UPDATE` và múi giờ phòng qua `SERVER_WELCOME`. |

---

## 6. Cấu hình Reverse Proxy TLS (HTTPS / WSS)

Khi mở rộng ra ngoài mạng LAN nội bộ hoặc cần `wss://`, đặt `rspreadsheet-server` sau Nginx hoặc Caddy với TLS kết cuối và nâng cấp WebSocket:

### Nginx

```nginx
server {
    listen 443 ssl http2;
    server_name sheets.example.local;

    ssl_certificate     /etc/ssl/certs/sheets.crt;
    ssl_certificate_key /etc/ssl/private/sheets.key;

    client_max_body_size 20m;

    location /ws {
        proxy_pass http://127.0.0.1:8787;
        proxy_http_version 1.1;
        proxy_set_header Upgrade $http_upgrade;
        proxy_set_header Connection "upgrade";
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        proxy_read_timeout 3600s;
        proxy_send_timeout 3600s;
    }

    location / {
        proxy_pass http://127.0.0.1:8787;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```

### Caddy

```caddyfile
sheets.example.local {
    reverse_proxy 127.0.0.1:8787
}
```

> Khi chạy sau Reverse Proxy cùng máy chủ, hãy gắn `--bind 127.0.0.1` để `rspreadsheet-server` không mở trực tiếp cổng không mã hóa ra ngoài mạng.
