# So sánh với IronCalc

[IronCalc](https://github.com/ironcalc/IronCalc) là bộ tính bảng tính mã nguồn mở viết bằng Rust, cùng giấy phép MIT hoặc Apache-2.0. Bản được so là `1795219c` (v0.10.0).

## Hàm

| | RSpreadsheet | IronCalc |
|---|---|---|
| Số hàm | 506 | 498 |
| Giá trị do Excel tính, khớp | 5.808 / 5.809 | 5.759 / 5.809 |
| Ví dụ và quy tắc của Microsoft, khớp | 1.408 / 1.412 | 1.269 / 1.412 |

- 494 hàm có ở cả hai bên. Chỉ IronCalc có tên `FORECAST.ETS`, `.CONFINT`, `.SEASONALITY` và `.STAT`, nhưng cả bốn đều trả `#N/IMPL!`.
- Chỉ bên này có `ARRAYFORMULA`, `COUNTUNIQUE`, `COUNTUNIQUEIFS`, `FLATTEN`, `GROUPBY`, `JOIN`, `PIVOTBY`, `REGEXMATCH`, `SORTN` và `SPLIT`.
- Cả hai chạy cùng 8.795 trường hợp trong [`tests/conformance`](../crates/rspreadsheet-calc/tests/conformance/README.md), thêm khoảng 58.000 công thức với giá trị biên. Bộ thử riêng và 346 tệp Excel của IronCalc cũng được chạy trên bên này. Nơi hai bên lệch nhau được phân xử theo tài liệu của Excel, và các lỗi tìm thấy ở bên này ghi trong [`FUNCTION_ACCURACY.md`](FUNCTION_ACCURACY.md).

## Tốc độ

Thời gian tính bằng mili giây, bộ nhớ bằng MB. Cả hai là bản phát hành chạy trực tiếp (không qua trình duyệt), trên cùng một máy Xeon 2,1 GHz, mỗi số là lần nhanh nhất trong tối đa năm lần.

| Việc | Bên này | IronCalc |
|---|---|---|
| **Sổ bán hàng, 100.000 dòng, 400.000 công thức** | | |
| Mở tệp | 2.154 | 4.123 |
| Sửa một ô | dưới 0,1 | 316 |
| Chèn một dòng | 369 | 392 |
| Tính lại tất cả | 932 | **299** |
| Lưu tệp | 1.093 | 1.283 |
| Bộ nhớ | 504 | **88** |
| **300.000 công thức gồm nhiều hàm** | | |
| Sửa một ô | dưới 0,1 | 218 |
| Chèn một dòng | 336 | **251** |
| Tính lại tất cả | 787 | **214** |
| Bộ nhớ | 478 | **40** |
| **100.000 ô, ô sau đọc ô trước** | | |
| Sửa ô đầu | 164 | **21** |
| Tính lại tất cả | 140 | **21** |
| **20.000 `VLOOKUP` chính xác trên 20.000 dòng** | | |
| Tính lại tất cả | 74 | 31.839 |
| **20.000 `VLOOKUP` gần đúng** | | |
| Tính lại tất cả | 55 | 7.236 |
| **20.000 `COUNTIF`** | | |
| Tính lại tất cả | 41 | 8.244 |
| Sửa một ô | dưới 0,1 | 8.456 |
| **20.000 `SUMIFS` hai điều kiện** | | |
| Tính lại tất cả | 124 | 53.409 |
| **20.000 tổng cộng dồn** | | |
| Tính lại tất cả | 28 | 2.700 |
| **1.000.000 số, không công thức** | | |
| Mở tệp | 113 | 365 |
| Chèn một dòng | 1 | 41 |

Bên này nhanh hơn khi sửa ô, vì chỉ tính những công thức đọc ô đó, còn IronCalc tính lại cả sổ sau mỗi lần sửa. Tra cứu và tính tổng có điều kiện cũng nhanh hơn, vì các công thức dùng chung một chỉ mục của cột thay vì mỗi công thức đọc lại cả cột.

Bên này chậm hơn khi phải tính lại mọi công thức đơn giản, và tốn bộ nhớ hơn khoảng 6 đến 12 lần. Đó là giá của việc nhớ công thức nào đọc ô nào, và của tham chiếu gắn với chính dòng cột thay vì với vị trí, điều mà sửa chung nhiều người cần.

### Đo lại

```bash
cd scripts/bench/ironcalc
python3 make_books.py books
cargo build --release
for engine in ours ironcalc; do
  for book in books/*.xlsx; do timeout 240 target/release/ironcalc-bench $engine $book; done
done
```

`python3 make_books.py books 0.1` tạo các tệp nhỏ bằng một phần mười.

## Ý tưởng đã học

Mã ở đây được viết riêng, chỉ ý tưởng là của IronCalc.

- **Tính thẳng công thức đơn giản:** IronCalc duyệt cây công thức trực tiếp. Bên này nay cũng tính thẳng các công thức chỉ gồm ô đơn, phép tính và hàm thông dụng, không qua bộ máy dành cho mảng.
- **Định dạng theo công thức gõ vào:** `=TODAY()` hiện ngày, `=A1+7` theo định dạng của `A1`, như Excel.

Đáng làm tiếp:

- **Dùng chung công thức của cả cột:** IronCalc giữ một bản cho mọi ô được kéo xuống từ một công thức. Đây là cách giảm bộ nhớ nhiều nhất, nhưng bên này cần tham chiếu tương đối theo dòng cột ổn định trước.
- **Lưu số liền nhau theo dòng:** 8 byte cho mỗi số, kiểu và công thức để riêng.
