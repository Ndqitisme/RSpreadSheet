# Độ chính xác của các hàm

Bảng này cho biết từng hàm trong 506 hàm có sẵn trả kết quả đúng hay không, và kết quả đó được đối chiếu với nguồn nào. Excel là chuẩn; các hàm chỉ có ở Google Sheets thì theo tài liệu của Google.

| Trạng thái | Số hàm | Ý nghĩa |
|---|---|---|
| Đúng | 227 | Khớp mọi trường hợp đối chiếu ngay từ trước. |
| Đã sửa | 270 | Trước đây sai ít nhất một trường hợp, nay khớp hết. Trong đó 94 hàm chỉ sai khi nhận mảng hoặc vùng nhiều ô: ra một giá trị thay vì tràn ô. |
| Còn sai một phần | 7 | Dùng thông thường thì đúng, nhưng còn thiếu tính năng ghi ở cột cuối. |
| Chưa xác minh được | 2 | Không có nguồn độc lập đủ để kết luận. |

8.795 trường hợp đối chiếu nằm trong [`crates/rspreadsheet-calc/tests/conformance`](../crates/rspreadsheet-calc/tests/conformance/README.md), trong đó có 715 trường hợp về toán tử, tham chiếu và chuyển kiểu. Chạy lại:

```bash
cargo test -p rspreadsheet-calc --test function_conformance
```

Cột **Nguồn** đếm số trường hợp theo nơi lấy kết quả chuẩn:

- **Excel**: giá trị do Microsoft Excel tính, lưu trong các tệp kiểm thử của IronCalc và Apache POI.
- **Microsoft**, **Google**: ví dụ và quy tắc trên trang tài liệu của hàm.
- **LibreOffice**: LibreOffice 24.2 tính lại cùng công thức.
- **Định nghĩa**: định nghĩa toán học, tính độc lập bằng mpmath, SciPy hoặc bằng tay.
- **Web**: ví dụ có in kết quả trên trang khác.

## Khác biệt giữ lại có chủ đích

- **Độ chính xác số học:** `BESSELI/J/K/Y`, `TAN` gần cực, `XIRR`, `IRR`, `ODDFYIELD` và `FV`/`PV` với lãi suất rất nhỏ chính xác hơn Excel, nên lệch với Excel ở các chữ số cuối. `RATE` tìm ra nghiệm ở vài trường hợp Excel báo `#NUM!`.
- **Sai số dấu phẩy động trong ngoặc:** `=(0.1+0.2-0.3)*1E16` cho 0, còn Excel cho 0,555.
- **Tham chiếu vòng:** trả `#CALC!`, còn Excel cảnh báo rồi hiện 0.
- **Công thức kiểu cũ:** trong tệp không có dữ liệu mảng động, các hàm ra đời cùng mảng động như `FILTER` và `SEQUENCE` vẫn tràn ô, vì nhiều chương trình khác ghi thiếu dữ liệu này.

## Còn thiếu, không gắn với riêng một hàm

- Tệp `.xls` mất dấu hiệu công thức mảng khi mở, nên các công thức này sai khi được tính lại.
- Ngoặc thừa và dấu cách mà người dùng gõ không được giữ trong thanh công thức và `FORMULATEXT`.
- Excel xử lý một vùng nhiều ô truyền vào các hàm Analysis ToolPak cũ (`EDATE`, `EFFECT`, `BIN2DEC`…) ra sao chưa có nguồn xác nhận; ở đây chúng tràn ô.
- `=A:A` gõ ở dòng 2 trở xuống tràn ra phần có dữ liệu, còn Excel báo `#SPILL!`.

## Bảng từng hàm

| Hàm | Trạng thái | Số trường hợp | Nguồn | Ghi chú |
|---|---|---|---|---|
| `ABS` | Đúng | 11 | Excel 8, Microsoft 2, Định nghĩa 1 |  |
| `ACCRINT` | Đã sửa | 37 | Excel 32, Microsoft 4, Định nghĩa 1 | `=ACCRINT(39508,39691,39569,0.1,,2,0)` ra `#NUM!`, đúng là `~16.666667` |
| `ACCRINTM` | Đúng | 18 | Excel 16, Microsoft 1, Định nghĩa 1 |  |
| `ACOS` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `ACOSH` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `ACOT` | Đúng | 11 | Excel 9, Microsoft 1, Định nghĩa 1 |  |
| `ACOTH` | Đúng | 11 | Excel 9, Microsoft 1, Định nghĩa 1 |  |
| `ADDRESS` | Đã sửa | 22 | Excel 11, Microsoft 6, Định nghĩa 5 | `=ADDRESS(2,3,3,TRUE,"[Book1]Sheet1")` ra `"'[Book1]Sheet1'!$C2"`, đúng là `"[Book1]Sheet1!$C2"` |
| `AGGREGATE` | Đã sửa | 29 | Excel 24, Microsoft 4, Định nghĩa 1 | `=AGGREGATE(3,4,E1:E2)` ra `#DIV/0!`, đúng là `2` |
| `AMORDEGRC` | Chưa xác minh được | 10 | Microsoft 5, LibreOffice 2, Định nghĩa 3 | chỉ kỳ đầu có kết quả chuẩn; các kỳ sau chưa có nguồn đối chiếu |
| `AMORLINC` | Đúng | 12 | Excel 1, Microsoft 2, LibreOffice 1, Định nghĩa 8 |  |
| `ANCHORARRAY` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `AND` | Đã sửa | 31 | Excel 31 | `=AND(E21,)` ra `#VALUE!`, đúng là `FALSE` |
| `ARABIC` | Đã sửa | 13 | Excel 9, Microsoft 3, Định nghĩa 1 | `=ARABIC("- V")` ra `-5`, đúng là `#VALUE!` |
| `AREAS` | Đúng | 7 | Excel 4, Microsoft 3 |  |
| `ARRAYFORMULA` | Đúng | 3 | Google 2, Định nghĩa 1 |  |
| `ARRAYTOTEXT` | Đã sửa | 6 | Excel 2, Microsoft 4 | `=ARRAYTOTEXT(A1:B6,1)` ra `"{12,0.1;12.56,FALSE;-34.67,T…`, đúng là `"{12,0.1;12.56,FALSE;-34.67,T…` |
| `ASC` | Đã sửa | 7 | Microsoft 1, LibreOffice 6 | `=ASC("ＥＸＣＥＬエクセル")` ra `"EXCELエクセル"`, đúng là `"EXCELｴｸｾﾙ"` |
| `ASIN` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `ASINH` | Đúng | 11 | Excel 9, Định nghĩa 2 |  |
| `ATAN` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `ATAN2` | Đúng | 14 | Excel 9, Microsoft 4, Định nghĩa 1 |  |
| `ATANH` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `AVEDEV` | Đúng | 10 | Excel 4, Microsoft 1, LibreOffice 2, Định nghĩa 3 |  |
| `AVERAGE` | Đã sửa | 13 | Excel 10, Microsoft 2, LibreOffice 1 | `=AVERAGE(4,)` ra `4`, đúng là `2` |
| `AVERAGEA` | Đã sửa | 11 | Excel 9, Microsoft 1, LibreOffice 1 | `=AVERAGEA(4,)` ra `4`, đúng là `2` |
| `AVERAGEIF` | Đúng | 15 | Excel 8, Microsoft 6, Định nghĩa 1 |  |
| `AVERAGEIFS` | Đúng | 9 | Excel 4, Microsoft 5 |  |
| `BASE` | Đã sửa | 29 | Excel 18, Microsoft 9, Định nghĩa 2 | `=BASE(0,2,0)` ra `"0"`, đúng là `""` |
| `BESSELI` | Đã sửa | 21 | Excel 11, Định nghĩa 10 | `=BESSELI({1;2},0)` ra `1.2660658777520082;EMPTY`, đúng là `{1.2660658777520083;2.2795853…` |
| `BESSELJ` | Đã sửa | 21 | Excel 11, Định nghĩa 10 | `=BESSELJ({1;2},0)` ra `0.7651976865579666;EMPTY`, đúng là `{0.76519768655796655;0.223890…` |
| `BESSELK` | Đã sửa | 23 | Excel 14, Định nghĩa 9 | `=BESSELK({1;2},0)` ra `0.4210244382407083;EMPTY`, đúng là `{0.42102443824070833;0.113893…` |
| `BESSELY` | Đã sửa | 23 | Excel 14, Định nghĩa 9 | `=BESSELY({1;2},0)` ra `0.088256964215677;EMPTY`, đúng là `{0.088256964215676958;0.51037…` |
| `BETA.DIST` | Đã sửa | 14 | Excel 10, Định nghĩa 4 | `=BETA.DIST({0.1,0.5},2,3,TRUE)` ra `0.052300000000000006,EMPTY`, đúng là `{0.0523,0.6875}` |
| `BETA.INV` | Đã sửa | 18 | Excel 7, Microsoft 6, Định nghĩa 5 | `=BETA.INV({0.1,0.9},2,3)` ra `0.1425593167100307,EMPTY`, đúng là `{0.142559316710031,0.67953941…` |
| `BETADIST` | Đã sửa | 12 | Microsoft 7, Định nghĩa 5 | `=BETADIST({0.1,0.5},2,3)` ra `0.052300000000000006,EMPTY`, đúng là `{0.0523,0.6875}` |
| `BETAINV` | Đã sửa | 11 | Microsoft 6, Định nghĩa 5 | `=BETAINV({0.1,0.9},2,3)` ra `0.1425593167100307,EMPTY`, đúng là `{0.142559316710031,0.67953941…` |
| `BIN2DEC` | Đã sửa | 16 | Excel 12, Microsoft 3, LibreOffice 1 | `=BIN2DEC({10;11})` ra `2;EMPTY`, đúng là `{2;3}` |
| `BIN2HEX` | Đã sửa | 23 | Excel 16, Microsoft 6, LibreOffice 1 | `=BIN2HEX({10;1111})` ra `"2";EMPTY`, đúng là `{"2";"F"}` |
| `BIN2OCT` | Đã sửa | 23 | Excel 16, Microsoft 6, LibreOffice 1 | `=BIN2OCT({10;1111})` ra `"2";EMPTY`, đúng là `{"2";"17"}` |
| `BINOM.DIST` | Đã sửa | 21 | Excel 11, Microsoft 6, Định nghĩa 4 | `=BINOM.DIST({1,2},{5;6},0.5,FALSE)` ra `0.15625000000000003,EMPTY;EMP…`, đúng là `{0.15625,0.3125;0.09375,0.234…` |
| `BINOM.DIST.RANGE` | Đã sửa | 17 | Excel 10, Microsoft 4, Định nghĩa 3 | `=BINOM.DIST.RANGE(10,0.5,{3,4})` ra `0.11718749999999994,EMPTY`, đúng là `{0.1171875,0.205078125}` |
| `BINOM.INV` | Đã sửa | 18 | Excel 9, Microsoft 7, Định nghĩa 2 | `=BINOM.INV(100,0.5,{0.05,0.95})` ra `42,EMPTY`, đúng là `{42,58}` |
| `BINOMDIST` | Đã sửa | 10 | Microsoft 6, Định nghĩa 4 | `=BINOMDIST({1,2},{5;6},0.5,FALSE)` ra `0.15625000000000003,EMPTY;EMP…`, đúng là `{0.15625,0.3125;0.09375,0.234…` |
| `BITAND` | Đúng | 17 | Excel 14, Microsoft 2, LibreOffice 1 |  |
| `BITLSHIFT` | Đúng | 18 | Excel 16, Microsoft 1, LibreOffice 1 |  |
| `BITOR` | Đúng | 15 | Excel 13, LibreOffice 1, Định nghĩa 1 |  |
| `BITRSHIFT` | Đúng | 18 | Excel 16, LibreOffice 1, Định nghĩa 1 |  |
| `BITXOR` | Đúng | 15 | Excel 13, LibreOffice 1, Định nghĩa 1 |  |
| `BYCOL` | Đã sửa | 7 | Excel 1, Microsoft 5, Web 1 | `=BYCOL(A1:C2,LAMBDA(a,b,SUM(a)))` ra `5,7`, đúng là `#VALUE!` |
| `BYROW` | Đúng | 7 | Excel 2, Microsoft 4, Web 1 |  |
| `CEILING` | Đúng | 15 | Excel 9, Microsoft 5, Định nghĩa 1 |  |
| `CEILING.MATH` | Đã sửa | 17 | Excel 12, Microsoft 4, Định nghĩa 1 | `=CEILING.MATH(A9,T2)` ra `0`, đúng là `#VALUE!` |
| `CEILING.PRECISE` | Đã sửa | 14 | Excel 7, Microsoft 6, Định nghĩa 1 | `=CEILING.PRECISE({4.3;-4.3},2)` ra `6;EMPTY`, đúng là `{6;-4}` |
| `CELL` | Đúng | 27 | Excel 23, Microsoft 4 |  |
| `CHAR` | Đã sửa | 19 | Excel 16, Microsoft 1, LibreOffice 1, Định nghĩa 1 | `=CHAR(A61)` ra `#NUM!`, đúng là `#VALUE!` |
| `CHIDIST` | Đã sửa | 9 | Microsoft 5, Định nghĩa 4 | `=CHIDIST(A1:A3,2)` ra `0.6065306597126334;EMPTY;EMPTY`, đúng là `{0.606530659712633;0.36787944…` |
| `CHIINV` | Đã sửa | 8 | Microsoft 5, Định nghĩa 3 | `=CHIINV({0.1,0.9},3)` ra `6.251388631170326,EMPTY`, đúng là `{6.25138863117032,0.584374374…` |
| `CHISQ.DIST` | Đã sửa | 21 | Excel 11, Microsoft 6, Định nghĩa 4 | `=CHISQ.DIST(A1:A3,2,TRUE)` ra `0.3934693402873665;EMPTY;EMPTY`, đúng là `{0.393469340287367;0.63212055…` |
| `CHISQ.DIST.RT` | Đã sửa | 18 | Excel 10, Microsoft 4, Định nghĩa 4 | `=CHISQ.DIST.RT(A1:A3,2)` ra `0.6065306597126334;EMPTY;EMPTY`, đúng là `{0.606530659712633;0.36787944…` |
| `CHISQ.INV` | Đã sửa | 17 | Excel 8, Microsoft 6, Định nghĩa 3 | `=CHISQ.INV({0.1,0.9},3)` ra `0.5843743741551837,EMPTY`, đúng là `{0.584374374155183,6.25138863…` |
| `CHISQ.INV.RT` | Đã sửa | 14 | Excel 6, Microsoft 5, Định nghĩa 3 | `=CHISQ.INV.RT({0.1,0.9},3)` ra `6.251388631170326,EMPTY`, đúng là `{6.25138863117032,0.584374374…` |
| `CHISQ.TEST` | Đúng | 17 | Excel 11, Microsoft 3, LibreOffice 1, Định nghĩa 2 |  |
| `CHITEST` | Đúng | 6 | Microsoft 3, LibreOffice 1, Định nghĩa 2 |  |
| `CHOOSE` | Đã sửa | 25 | Excel 12, Microsoft 8, Định nghĩa 5 | `=CHOOSE({1;5},7,8)` ra `#VALUE!`, đúng là `{7;#VALUE!}` |
| `CHOOSECOLS` | Đúng | 8 | Excel 2, Microsoft 5, Định nghĩa 1 |  |
| `CHOOSEROWS` | Đúng | 6 | Excel 1, Microsoft 5 |  |
| `CLEAN` | Đúng | 7 | Microsoft 3, LibreOffice 4 |  |
| `CODE` | Đúng | 9 | Excel 4, LibreOffice 2, Định nghĩa 3 |  |
| `COLUMN` | Đã sửa | 15 | Excel 10, Microsoft 3, Định nghĩa 2 | `=MAX((2:2<>"")*COLUMN(2:2))` ra `#N/A`, đúng là `4` |
| `COLUMNS` | Đúng | 17 | Excel 12, Microsoft 2, Định nghĩa 3 |  |
| `COMBIN` | Đã sửa | 15 | Excel 9, Microsoft 3, Định nghĩa 3 | `=COMBIN(1E20,1)` ra `18446744073709552000`, đúng là `1E+20` |
| `COMBINA` | Đã sửa | 13 | Excel 9, Microsoft 2, Định nghĩa 2 | `=COMBINA(1E20,1)` tràn số, đúng là `1E+20` |
| `COMPLEX` | Đã sửa | 24 | Excel 16, Microsoft 7, LibreOffice 1 | `=COMPLEX(A22,B22,C22)` ra `#VALUE!`, đúng là `"0"` |
| `CONCAT` | Đúng | 12 | Excel 7, Microsoft 4, LibreOffice 1 |  |
| `CONCATENATE` | Đã sửa | 9 | Excel 8, Định nghĩa 1 | `=CONCATENATE(A1:A3,"!")` ra `"a!";EMPTY;EMPTY`, đúng là `{"a!";"b!";"c!"}` |
| `CONFIDENCE` | Đã sửa | 8 | Microsoft 6, Định nghĩa 2 | `=CONFIDENCE({0.05,0.1},1,50)` ra `0.27718076486993554,EMPTY`, đúng là `{0.277180764869936,0.23261743…` |
| `CONFIDENCE.NORM` | Đã sửa | 11 | Excel 9, Định nghĩa 2 | `=CONFIDENCE.NORM({0.05,0.1},1,50)` ra `0.27718076486993554,EMPTY`, đúng là `{0.277180764869936,0.23261743…` |
| `CONFIDENCE.T` | Đã sửa | 18 | Excel 10, Microsoft 5, Định nghĩa 3 | `=CONFIDENCE.T({0.05,0.1},1,10)` ra `0.7153569059706648,EMPTY`, đúng là `{0.715356905970665,0.57968120…` |
| `CONVERT` | Đã sửa | 223 | Excel 175, Microsoft 43, LibreOffice 1, Định nghĩa 4 | `=CONVERT(1,"hweight","lbm")` ra `#N/A`, đúng là `112` |
| `CORREL` | Đúng | 12 | Excel 5, Microsoft 3, LibreOffice 2, Định nghĩa 2 |  |
| `COS` | Đúng | 13 | Excel 9, Microsoft 3, Định nghĩa 1 |  |
| `COSH` | Đúng | 13 | Excel 9, Microsoft 2, Định nghĩa 2 |  |
| `COT` | Đã sửa | 16 | Excel 9, Microsoft 5, Định nghĩa 2 | `=COT(2^27)` ra `-0.8461088354187338`, đúng là `#NUM!` |
| `COTH` | Đúng | 11 | Excel 9, Microsoft 1, Định nghĩa 1 |  |
| `COUNT` | Đã sửa | 14 | Excel 9, Microsoft 4, LibreOffice 1 | `=COUNT(1,)` ra `1`, đúng là `2` |
| `COUNTA` | Đúng | 13 | Excel 9, LibreOffice 4 |  |
| `COUNTBLANK` | Đúng | 9 | Excel 7, Microsoft 2 |  |
| `COUNTIF` | Đã sửa | 44 | Excel 31, Microsoft 10, LibreOffice 2, Định nghĩa 1 | `=COUNTIF(A1:A6,)` ra `2`, đúng là `0` |
| `COUNTIFS` | Đã sửa | 13 | Excel 6, Microsoft 6, LibreOffice 1 | `=COUNTIFS(A2:A7, "<5",B2:B7,"<5/3/2011")` ra `0`, đúng là `2` |
| `COUNTUNIQUE` | Đúng | 4 | Google 4 |  |
| `COUNTUNIQUEIFS` | Đúng | 4 | Google 4 |  |
| `COUPDAYBS` | Đã sửa | 24 | Excel 17, Microsoft 6, Định nghĩa 1 | `=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COUPDAYS` | Đã sửa | 27 | Excel 20, Microsoft 6, Định nghĩa 1 | `=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COUPDAYSNC` | Đã sửa | 24 | Excel 17, Microsoft 6, Định nghĩa 1 | `=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COUPNCD` | Đã sửa | 26 | Excel 19, Microsoft 6, Định nghĩa 1 | `=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COUPNUM` | Đã sửa | 24 | Excel 17, Microsoft 6, Định nghĩa 1 | `=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COUPPCD` | Đã sửa | 27 | Excel 20, Microsoft 6, Định nghĩa 1 | `=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),3,NA())` ra `#NUM!`, đúng là `#N/A` |
| `COVAR` | Đúng | 6 | Microsoft 3, LibreOffice 1, Định nghĩa 2 |  |
| `COVARIANCE.P` | Đúng | 14 | Excel 8, Microsoft 3, LibreOffice 1, Định nghĩa 2 |  |
| `COVARIANCE.S` | Đúng | 15 | Excel 8, Microsoft 5, LibreOffice 1, Định nghĩa 1 |  |
| `CRITBINOM` | Đã sửa | 11 | Excel 2, Microsoft 7, Định nghĩa 2 | `=CRITBINOM(100,0.5,{0.05,0.95})` ra `42,EMPTY`, đúng là `{42,58}` |
| `CSC` | Đã sửa | 12 | Excel 9, Microsoft 2, Định nghĩa 1 | `=CSC(-2^27)` ra `1.3099237234944812`, đúng là `#NUM!` |
| `CSCH` | Đúng | 11 | Excel 9, Microsoft 1, Định nghĩa 1 |  |
| `CUMIPMT` | Đã sửa | 22 | Excel 18, Microsoft 4 | `=CUMIPMT(A18,B18,C18,D18,E18,F18)` ra `-1692.479387785607`, đúng là `#NUM!` |
| `CUMPRINC` | Đã sửa | 22 | Excel 18, Microsoft 4 | `=CUMPRINC(A18,B18,C18,D18,E18,F18)` ra `-236.46873581462586`, đúng là `#NUM!` |
| `DATE` | Đã sửa | 67 | Excel 53, Microsoft 6, LibreOffice 2, Định nghĩa 6 | `=DATE(9999,12,32)` ra `2957004`, đúng là `#NUM!` |
| `DATEDIF` | Đã sửa | 68 | Excel 60, Microsoft 3, LibreOffice 2, Định nghĩa 3 | `=DATEDIF(A7,B7,"YD")` ra `1`, đúng là `0` |
| `DATEVALUE` | Đã sửa | 80 | Excel 61, Microsoft 10, LibreOffice 2, Định nghĩa 7 | `="3/4/2026"+0` ra `46115`, đúng là `46085` |
| `DAVERAGE` | Đã sửa | 16 | Excel 8, Microsoft 6, Định nghĩa 2 | `=DAVERAGE(A1:C5,"Sales",E1:E2)` ra `#DIV/0!`, đúng là `6436` |
| `DAY` | Đã sửa | 18 | Excel 14, LibreOffice 1, Định nghĩa 3 | `=DAY("5/3/2026")` ra `5`, đúng là `3` |
| `DAYS` | Đã sửa | 22 | Excel 18, Microsoft 2, LibreOffice 1, Định nghĩa 1 | `=DAYS(A2,A3)` ra `#VALUE!`, đúng là `364` |
| `DAYS360` | Đã sửa | 44 | Excel 41, Microsoft 3 | `=DAYS360("1/1/28","1/1/29")` ra `#VALUE!`, đúng là `360` |
| `DB` | Đã sửa | 22 | Excel 14, Microsoft 8 | `=DB(1000000,100000,6,{1,2},7)` ra `186083.33333333334,EMPTY`, đúng là `{~186083.33,~259639.42}` |
| `DCOUNT` | Đúng | 11 | Excel 8, Microsoft 3 |  |
| `DCOUNTA` | Đúng | 11 | Excel 8, Microsoft 3 |  |
| `DDB` | Đã sửa | 23 | Excel 15, Microsoft 5, LibreOffice 3 | `=ISERROR(DDB(2400,300,10,1,))` ra `FALSE`, đúng là `TRUE` |
| `DEC2BIN` | Đã sửa | 21 | Excel 16, Microsoft 4, LibreOffice 1 | `=DEC2BIN({10;3})` ra `"1010";EMPTY`, đúng là `{"1010";"11"}` |
| `DEC2HEX` | Đã sửa | 23 | Excel 16, Microsoft 6, LibreOffice 1 | `=DEC2HEX({10;3})` ra `"A";EMPTY`, đúng là `{"A";"3"}` |
| `DEC2OCT` | Đã sửa | 19 | Excel 16, LibreOffice 1, Định nghĩa 2 | `=DEC2OCT({10;3})` ra `"12";EMPTY`, đúng là `{"12";"3"}` |
| `DECIMAL` | Đã sửa | 20 | Excel 16, Microsoft 3, Định nghĩa 1 | `=DECIMAL("",2)` ra `#NUM!`, đúng là `0` |
| `DEGREES` | Đúng | 11 | Excel 9, Định nghĩa 2 |  |
| `DELTA` | Đã sửa | 20 | Excel 16, Microsoft 3, LibreOffice 1 | `=DELTA({1;2;3},2)` ra `0;EMPTY;EMPTY`, đúng là `{0;1;0}` |
| `DEVSQ` | Đã sửa | 12 | Excel 5, Microsoft 1, LibreOffice 2, Định nghĩa 4 | `=DEVSQ(E15:E17)` ra `0`, đúng là `#NUM!` |
| `DGET` | Đúng | 11 | Excel 8, Microsoft 2, Định nghĩa 1 |  |
| `DISC` | Đã sửa | 17 | Excel 14, Microsoft 2, Định nghĩa 1 | `=DISC(,39614,97,100)` ra `0.0002766039185555131`, đúng là `#N/A` |
| `DMAX` | Đúng | 11 | Excel 8, Định nghĩa 3 |  |
| `DMIN` | Đúng | 11 | Excel 8, Microsoft 1, Định nghĩa 2 |  |
| `DOLLAR` | Đã sửa | 9 | Microsoft 2, LibreOffice 7 | `=DOLLAR(A2,)` ra `"$1,234.57"`, đúng là `"$1,235"` |
| `DOLLARDE` | Đã sửa | 16 | Excel 12, Microsoft 2, Định nghĩa 2 | `=DOLLARDE(1.5,)` ra `#DIV/0!`, đúng là `#N/A` |
| `DOLLARFR` | Đã sửa | 16 | Excel 12, Microsoft 2, Định nghĩa 2 | `=DOLLARFR(1.5,)` ra `#DIV/0!`, đúng là `#N/A` |
| `DPRODUCT` | Đúng | 11 | Excel 8, Microsoft 1, Định nghĩa 2 |  |
| `DROP` | Đúng | 11 | Excel 3, Microsoft 6, Định nghĩa 2 |  |
| `DSTDEV` | Đúng | 10 | Excel 8, Microsoft 1, Định nghĩa 1 |  |
| `DSTDEVP` | Đúng | 11 | Excel 8, Microsoft 1, Định nghĩa 2 |  |
| `DSUM` | Đúng | 15 | Excel 9, Microsoft 3, Định nghĩa 3 |  |
| `DURATION` | Đúng | 13 | Excel 1, Microsoft 4, Định nghĩa 8 |  |
| `DVAR` | Đúng | 10 | Excel 8, Microsoft 1, Định nghĩa 1 |  |
| `DVARP` | Đúng | 10 | Excel 8, Microsoft 1, Định nghĩa 1 |  |
| `ECMA.CEILING` | Chưa xác minh được | 5 | Định nghĩa 5 | không tìm thấy tài liệu của Microsoft |
| `EDATE` | Đã sửa | 32 | Excel 25, Microsoft 3, LibreOffice 1, Định nghĩa 3 | `=EDATE(0,1)` ra `#NUM!`, đúng là `31` |
| `EFFECT` | Đã sửa | 18 | Excel 15, Microsoft 1, Định nghĩa 2 | `=EFFECT(A20,B20)` ra `10`, đúng là `#VALUE!` |
| `ENCODEURL` | Đã sửa | 17 | Excel 17 | `=ENCODEURL(A32)` ra `"1.00E%2B20"`, đúng là `"1E%2B20"` |
| `EOMONTH` | Đã sửa | 29 | Excel 25, Microsoft 2, LibreOffice 1, Định nghĩa 1 | `=EOMONTH(A11,B11)` ra `45046`, đúng là `#VALUE!` |
| `ERF` | Đã sửa | 24 | Excel 16, Microsoft 2, Định nghĩa 6 | `=ERF({0;1})` ra `0;EMPTY`, đúng là `{0;0.84270079294971487}` |
| `ERF.PRECISE` | Đã sửa | 16 | Excel 11, Định nghĩa 5 | `=ERF.PRECISE({0;1})` ra `0;EMPTY`, đúng là `{0;0.84270079294971487}` |
| `ERFC` | Đã sửa | 16 | Excel 10, Định nghĩa 6 | `=ERFC({0;1})` ra `1;EMPTY`, đúng là `{1;0.15729920705028513}` |
| `ERFC.PRECISE` | Đã sửa | 16 | Excel 10, Định nghĩa 6 | `=ERFC.PRECISE({0;1})` ra `1;EMPTY`, đúng là `{1;0.15729920705028513}` |
| `ERROR.TYPE` | Đúng | 12 | Excel 12 |  |
| `EVEN` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `EXACT` | Đúng | 12 | Excel 11, Định nghĩa 1 |  |
| `EXP` | Đúng | 13 | Excel 9, Định nghĩa 4 |  |
| `EXPAND` | Đúng | 14 | Excel 10, Microsoft 4 |  |
| `EXPON.DIST` | Đã sửa | 19 | Excel 11, Microsoft 5, Định nghĩa 3 | `=EXPON.DIST(A1:A3,1,TRUE)` ra `0.6321205588285577;EMPTY;EMPTY`, đúng là `{0.632120558828558;0.86466471…` |
| `EXPONDIST` | Đã sửa | 8 | Microsoft 5, Định nghĩa 3 | `=EXPONDIST(A1:A3,1,TRUE)` ra `0.6321205588285577;EMPTY;EMPTY`, đúng là `{0.632120558828558;0.86466471…` |
| `F.DIST` | Đã sửa | 12 | Excel 2, Microsoft 6, Định nghĩa 4 | `=F.DIST(A1:A3,4,6,TRUE)` ra `0.5248;EMPTY;EMPTY`, đúng là `{0.5248;0.786339025406081;0.8…` |
| `F.DIST.RT` | Đã sửa | 11 | Excel 2, Microsoft 5, Định nghĩa 4 | `=F.DIST.RT(A1:A3,4,6)` ra `0.47519999999999996;EMPTY;EMP…`, đúng là `{0.4752;0.213660974593919;0.1…` |
| `F.INV` | Đã sửa | 10 | Excel 2, Microsoft 5, Định nghĩa 3 | `=F.INV({0.1,0.9},4,6)` ra `0.249392149489051,EMPTY`, đúng là `{0.249392149489051,3.18076286…` |
| `F.INV.RT` | Đã sửa | 11 | Excel 2, Microsoft 6, Định nghĩa 3 | `=F.INV.RT(A2,A3,1E+10)` ra `2.8019823067567566`, đúng là `#NUM!` |
| `F.TEST` | Đã sửa | 11 | Excel 5, Microsoft 3, Định nghĩa 3 | `=F.TEST(A2:A5,B2:B11)` ra `1`, đúng là `~0.985265907972` |
| `FACT` | Đúng | 11 | Excel 3, Microsoft 4, LibreOffice 1, Định nghĩa 3 |  |
| `FACTDOUBLE` | Đã sửa | 11 | Excel 3, Microsoft 4, LibreOffice 1, Định nghĩa 3 | `=FACTDOUBLE(-1)` ra `1`, đúng là `#NUM!` |
| `FALSE` | Đúng | 3 | Excel 1, Microsoft 1, Định nghĩa 1 |  |
| `FDIST` | Đã sửa | 12 | Microsoft 8, Định nghĩa 4 | `=FDIST(A2,1E+10,A4)` ra `0.007926504197833051`, đúng là `#NUM!` |
| `FILTER` | Đã sửa | 14 | Excel 6, Microsoft 7, Định nghĩa 1 | `=ISREF(FILTER(A2:A3,{0;0},A4:A5))` ra `TRUE`, đúng là `FALSE` |
| `FIND` | Đã sửa | 24 | Excel 19, LibreOffice 4, Định nghĩa 1 | `=FIND("a","abc",)` ra `1`, đúng là `#VALUE!` |
| `FINDB` | Đúng | 6 | LibreOffice 6 |  |
| `FINV` | Đã sửa | 11 | Microsoft 8, Định nghĩa 3 | `=FINV(A2,1E+10,A4)` ra `13.46305070279519`, đúng là `#NUM!` |
| `FISHER` | Đã sửa | 13 | Excel 9, Định nghĩa 4 | `=FISHER(1E-10)` ra `0.0000000001000000082640371`, đúng là `1.0e-10` |
| `FISHERINV` | Đúng | 12 | Excel 8, Định nghĩa 4 |  |
| `FIXED` | Đã sửa | 16 | Excel 9, Microsoft 5, LibreOffice 1, Định nghĩa 1 | `=FIXED(1,128)` ra `"1.00000000000000000000000000…`, đúng là `#VALUE!` |
| `FLATTEN` | Đúng | 4 | Google 3, Định nghĩa 1 |  |
| `FLOOR` | Đúng | 16 | Excel 10, Microsoft 5, Định nghĩa 1 |  |
| `FLOOR.MATH` | Đã sửa | 17 | Excel 12, Microsoft 4, Định nghĩa 1 | `=FLOOR.MATH($A103,Y$2)` ra `0`, đúng là `#NAME?` |
| `FLOOR.PRECISE` | Đã sửa | 15 | Excel 9, Microsoft 5, Định nghĩa 1 | `=FLOOR.PRECISE($A56,Y$2)` ra `0`, đúng là `#NAME?` |
| `FORECAST` | Đã sửa | 11 | Excel 4, Microsoft 3, LibreOffice 2, Định nghĩa 2 | `=FORECAST({0;1},{3,5,7},{1,2,3})` ra `1;EMPTY`, đúng là `{1;3}` |
| `FORECAST.LINEAR` | Đã sửa | 11 | Excel 4, Microsoft 3, LibreOffice 2, Định nghĩa 2 | `=FORECAST.LINEAR({0;1},{3,5,7},{1,2,3})` ra `1;EMPTY`, đúng là `{1;3}` |
| `FORMULATEXT` | Đã sửa | 12 | Excel 8, Microsoft 4 | `=FORMULATEXT(A3)` ra `does not parse: ParseError { …`, đúng là `#N/A` |
| `FREQUENCY` | Đúng | 12 | Excel 5, Microsoft 2, LibreOffice 1, Định nghĩa 4 |  |
| `FTEST` | Đã sửa | 7 | Excel 1, Microsoft 3, Định nghĩa 3 | `=FTEST(A2:A5,B2:B11)` ra `1`, đúng là `~0.985265907972` |
| `FV` | Đã sửa | 25 | Excel 19, Microsoft 4, Định nghĩa 2 | `=FV(-1,-2,1)` ra `#NUM!`, đúng là `#DIV/0!` |
| `FVSCHEDULE` | Đã sửa | 10 | Excel 5, Microsoft 3, Định nghĩa 2 | `=FVSCHEDULE(1,B1:B2)` ra `2.2`, đúng là `#VALUE!` |
| `GAMMA` | Đã sửa | 16 | Excel 9, LibreOffice 1, Định nghĩa 6 | `=GAMMA(-1E-10)` ra `-9999999173.173578`, đúng là `-10000000000.5772` |
| `GAMMA.DIST` | Đã sửa | 20 | Excel 11, Microsoft 6, Định nghĩa 3 | `=GAMMA.DIST(A1:A3,2,1,FALSE)` ra `0.36787944117144233;EMPTY;EMP…`, đúng là `{0.367879441171442;0.27067056…` |
| `GAMMA.INV` | Đã sửa | 13 | Excel 9, Định nghĩa 4 | `=GAMMA.INV({0.1,0.9},2,1)` ra `0.5318116083896121,EMPTY`, đúng là `{0.531811608389612,3.88972016…` |
| `GAMMADIST` | Đã sửa | 9 | Microsoft 6, Định nghĩa 3 | `=GAMMADIST(A1:A3,2,1,TRUE)` ra `0.2642411176571153;EMPTY;EMPTY`, đúng là `{0.264241117657115;0.59399415…` |
| `GAMMAINV` | Đã sửa | 4 | Định nghĩa 4 | `=GAMMAINV({0.1,0.9},2,1)` ra `0.5318116083896121,EMPTY`, đúng là `{0.531811608389612,3.88972016…` |
| `GAMMALN` | Đã sửa | 14 | Excel 9, Định nghĩa 5 | `=GAMMALN(1.0000001)` ra `-0.00000005772155819983027`, đúng là `-5.77215582991851e-8` |
| `GAMMALN.PRECISE` | Đã sửa | 14 | Excel 9, Định nghĩa 5 | `=GAMMALN.PRECISE(1.0000001)` ra `-0.00000005772155819983027`, đúng là `-5.77215582991851e-8` |
| `GAUSS` | Đã sửa | 11 | Excel 8, Định nghĩa 3 | `=GAUSS(1E-10)` ra `0.00000000003989419905536806`, đúng là `3.98942280401433e-11` |
| `GCD` | Đã sửa | 20 | Excel 13, Microsoft 7 | `=GCD(2^53, 1)` ra `1`, đúng là `#NUM!` |
| `GEOMEAN` | Đúng | 8 | Excel 1, Microsoft 3, LibreOffice 1, Định nghĩa 3 |  |
| `GESTEP` | Đã sửa | 21 | Excel 16, Microsoft 4, LibreOffice 1 | `=GESTEP({1;2;3},2)` ra `0;EMPTY;EMPTY`, đúng là `{0;1;1}` |
| `GROUPBY` | Còn sai một phần | 20 | Microsoft 12, Định nghĩa 1, Web 7 | vectơ hàm dọc `VSTACK(SUM,AVERAGE)` |
| `GROWTH` | Đúng | 19 | Excel 13, LibreOffice 1, Định nghĩa 5 |  |
| `HARMEAN` | Đúng | 8 | Excel 1, Microsoft 3, LibreOffice 2, Định nghĩa 2 |  |
| `HEX2BIN` | Đã sửa | 18 | Excel 14, Microsoft 3, LibreOffice 1 | `=HEX2BIN({"F";"3"})` ra `"1111";EMPTY`, đúng là `{"1111";"11"}` |
| `HEX2DEC` | Đã sửa | 20 | Excel 16, Microsoft 3, LibreOffice 1 | `=HEX2DEC({"F";"10"})` ra `15;EMPTY`, đúng là `{15;16}` |
| `HEX2OCT` | Đã sửa | 19 | Excel 16, LibreOffice 1, Định nghĩa 2 | `=HEX2OCT({"F";"10"})` ra `"17";EMPTY`, đúng là `{"17";"20"}` |
| `HLOOKUP` | Đúng | 23 | Excel 14, Microsoft 9 |  |
| `HOUR` | Đã sửa | 23 | Excel 16, Microsoft 4, LibreOffice 3 | `=HOUR("6:45 PM")` ra `#VALUE!`, đúng là `18` |
| `HSTACK` | Đúng | 7 | Excel 4, Microsoft 2, Định nghĩa 1 |  |
| `HYPERLINK` | Đúng | 10 | Excel 5, Microsoft 5 |  |
| `HYPGEOM.DIST` | Đã sửa | 13 | Excel 2, Microsoft 8, Định nghĩa 3 | `=HYPGEOM.DIST({0,1,2},4,8,20,FALSE)` ra `0.1021671826625387,EMPTY,EMPTY`, đúng là `{0.102167182662539,0.36326109…` |
| `HYPGEOMDIST` | Đã sửa | 11 | Microsoft 8, Định nghĩa 3 | `=HYPGEOMDIST({0,1,2},4,8,20)` ra `0.1021671826625387,EMPTY,EMPTY`, đúng là `{0.102167182662539,0.36326109…` |
| `IF` | Đúng | 16 | Excel 6, LibreOffice 9, Định nghĩa 1 |  |
| `IFERROR` | Đúng | 10 | Excel 4, Microsoft 5, LibreOffice 1 |  |
| `IFNA` | Đúng | 9 | Excel 8, Định nghĩa 1 |  |
| `IFS` | Đúng | 17 | Excel 17 |  |
| `IMABS` | Đã sửa | 12 | Excel 9, LibreOffice 1, Định nghĩa 2 | `=IMABS({"3+4i";"5+12i"})` ra `5;EMPTY`, đúng là `{5;13}` |
| `IMAGINARY` | Đã sửa | 13 | Excel 9, LibreOffice 1, Định nghĩa 3 | `=IMAGINARY({"3+4i";"5"})` ra `4;EMPTY`, đúng là `{4;0}` |
| `IMARGUMENT` | Đúng | 10 | Excel 9, Microsoft 1 |  |
| `IMCONJUGATE` | Đúng | 9 | Excel 6, LibreOffice 2, Định nghĩa 1 |  |
| `IMCOS` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMCOSH` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMCOT` | Đã sửa | 27 | Excel 16, Định nghĩa 11 | `=IMREAL(IMCOT(D2))` ra `-0.000011128189522717`, đúng là `-1.11281895226721e-05` |
| `IMCSC` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMCSCH` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMDIV` | Đã sửa | 14 | Excel 11, Microsoft 1, LibreOffice 1, Định nghĩa 1 | `=IMDIV("4+2i",{2;"2i"})` ra `"2+i";EMPTY`, đúng là `{"2+i";"1-2i"}` |
| `IMEXP` | Đúng | 24 | Excel 16, Định nghĩa 8 |  |
| `IMLN` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMLOG10` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMLOG2` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMPOWER` | Đúng | 9 | Excel 1, Microsoft 3, Định nghĩa 5 |  |
| `IMPRODUCT` | Đã sửa | 12 | Excel 8, Microsoft 1, Định nghĩa 3 | `=IMPRODUCT(A10,B10)` ra `"7"`, đúng là `"0"` |
| `IMREAL` | Đã sửa | 16 | Excel 13, LibreOffice 1, Định nghĩa 2 | `=IMREAL({"3+4i";"5"})` ra `3;EMPTY`, đúng là `{3;5}` |
| `IMSEC` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMSECH` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMSIN` | Đã sửa | 24 | Excel 16, Định nghĩa 8 | `=IMSIN("1E-9+j")` ra `"0.00000000154308063481524+1.…`, đúng là `"1.54308063481524E-09+1.17520…` |
| `IMSINH` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMSQRT` | Đúng | 23 | Excel 16, Định nghĩa 7 |  |
| `IMSUB` | Đã sửa | 11 | Excel 8, Microsoft 1, LibreOffice 1, Định nghĩa 1 | `=IMSUB({"3+4i";"1"},"1+i")` ra `"2+3i";EMPTY`, đúng là `{"2+3i";"-i"}` |
| `IMSUM` | Đúng | 12 | Excel 8, Microsoft 1, LibreOffice 1, Định nghĩa 2 |  |
| `IMTAN` | Đã sửa | 27 | Excel 16, Định nghĩa 11 | `=IMREAL(IMTAN(D2))` ra `-0.0000111280735120697`, đúng là `-1.11280735120837e-05` |
| `INDEX` | Đúng | 28 | Excel 16, Microsoft 8, Định nghĩa 4 |  |
| `INDIRECT` | Đã sửa | 52 | Excel 35, Microsoft 9, Định nghĩa 8 | `=INDIRECT("R2C2",)` ra `#REF!`, đúng là `5` |
| `INFO` | Đã sửa | 7 | Microsoft 5, LibreOffice 2 | `=INFO("totmem")` ra `#VALUE!`, đúng là `#N/A` |
| `INT` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `INTERCEPT` | Đã sửa | 13 | Excel 5, Microsoft 4, LibreOffice 2, Định nghĩa 2 | `=INTERCEPT(D2:D6,B2:B6)` ra `#DIV/0!`, đúng là `#N/A` |
| `INTRATE` | Đúng | 11 | Excel 5, Microsoft 5, Định nghĩa 1 |  |
| `IPMT` | Đã sửa | 30 | Excel 27, Microsoft 3 | `=IPMT(A17,B17,C17,D17)` ra `#NUM!`, đúng là `-30.51485756246893±3e-08` |
| `IRR` | Đã sửa | 29 | Excel 21, Microsoft 4, Định nghĩa 4 | `=IRR({1,-2,1})` ra `0.0000050268611994986225`, đúng là `0±1e-6` |
| `ISBLANK` | Đúng | 10 | Excel 7, LibreOffice 1, Định nghĩa 2 |  |
| `ISERR` | Đúng | 9 | Excel 7, Microsoft 1, Định nghĩa 1 |  |
| `ISERROR` | Đúng | 9 | Excel 7, Microsoft 1, Định nghĩa 1 |  |
| `ISEVEN` | Đúng | 31 | Excel 28, Microsoft 3 |  |
| `ISFORMULA` | Đúng | 5 | Excel 1, LibreOffice 3, Định nghĩa 1 |  |
| `ISLOGICAL` | Đúng | 9 | Excel 7, Microsoft 2 |  |
| `ISNA` | Đúng | 9 | Excel 7, Microsoft 2 |  |
| `ISNONTEXT` | Đúng | 8 | Excel 7, Microsoft 1 |  |
| `ISNUMBER` | Đúng | 11 | Excel 8, Microsoft 3 |  |
| `ISO.CEILING` | Đúng | 14 | Excel 7, Microsoft 6, Định nghĩa 1 |  |
| `ISODD` | Đúng | 19 | Excel 16, Microsoft 3 |  |
| `ISOMITTED` | Đã sửa | 5 | Excel 3, Microsoft 1, Định nghĩa 1 | `=LAMBDA(x,[y],ISOMITTED(y))(1)` ra `does not parse: ParseError { …`, đúng là `TRUE` |
| `ISOWEEKNUM` | Đã sửa | 23 | Excel 14, Microsoft 1, LibreOffice 1, Định nghĩa 7 | `=ISOWEEKNUM(0)` ra `#NUM!`, đúng là `53` |
| `ISPMT` | Đúng | 11 | Excel 11 |  |
| `ISREF` | Đã sửa | 16 | Excel 15, Microsoft 1 | `=ISREF(FILTER(L1:L2,M1:M2,L1:L2))` ra `TRUE`, đúng là `FALSE` |
| `ISTEXT` | Đúng | 9 | Excel 7, Microsoft 1, LibreOffice 1 |  |
| `JOIN` | Đúng | 5 | Google 4, Định nghĩa 1 |  |
| `KURT` | Đúng | 10 | Excel 1, Microsoft 3, LibreOffice 4, Định nghĩa 2 |  |
| `LAMBDA` | Đã sửa | 21 | Excel 12, Microsoft 8, Định nghĩa 1 | `=LAMBDA(x,y,x+y)(1)` ra `1`, đúng là `#VALUE!` |
| `LARGE` | Đúng | 23 | Excel 13, Microsoft 5, LibreOffice 2, Định nghĩa 3 |  |
| `LCM` | Đã sửa | 20 | Excel 15, Microsoft 5 | `=LCM(G35:H35)` ra `5`, đúng là `0` |
| `LEFT` | Đã sửa | 15 | Excel 10, Microsoft 2, LibreOffice 2, Định nghĩa 1 | `=LEFT("Calc",)` ra `"C"`, đúng là `""` |
| `LEFTB` | Đúng | 5 | LibreOffice 5 |  |
| `LEN` | Đúng | 11 | Excel 6, LibreOffice 3, Định nghĩa 2 |  |
| `LENB` | Đúng | 5 | LibreOffice 5 |  |
| `LET` | Đã sửa | 12 | Excel 7, Microsoft 3, Định nghĩa 2 | `=LET(sum,5,SUM(sum,1))` ra `#CALC!`, đúng là `6` |
| `LINEST` | Đúng | 21 | Excel 6, Microsoft 8, Định nghĩa 7 |  |
| `LN` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `LOG` | Đã sửa | 16 | Excel 11, Microsoft 3, Định nghĩa 2 | `=LOG(A49,)` ra `2`, đúng là `#NUM!` |
| `LOG10` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `LOGEST` | Đúng | 13 | Excel 8, Định nghĩa 5 |  |
| `LOGINV` | Đã sửa | 4 | Định nghĩa 4 | `=LOGINV({0.25,0.75},0,1)` ra `0.5094162838632775,EMPTY`, đúng là `{0.509416283863277,1.96303108…` |
| `LOGNORM.DIST` | Đã sửa | 14 | Excel 11, Định nghĩa 3 | `=LOGNORM.DIST(A1:A3,0,1,TRUE)` ra `0.5;EMPTY;EMPTY`, đúng là `{0.5;0.755891404214417;0.8640…` |
| `LOGNORM.INV` | Đã sửa | 14 | Excel 10, Định nghĩa 4 | `=LOGNORM.INV({0.25,0.75},0,1)` ra `0.5094162838632775,EMPTY`, đúng là `{0.509416283863277,1.96303108…` |
| `LOGNORMDIST` | Đã sửa | 7 | Microsoft 4, Định nghĩa 3 | `=LOGNORMDIST(A1:A3,0,1)` ra `0.5;EMPTY;EMPTY`, đúng là `{0.5;0.755891404214417;0.8640…` |
| `LOOKUP` | Đã sửa | 22 | Excel 14, Microsoft 6, Định nghĩa 1, Web 1 | `=LOOKUP(,E1:E3)` ra `#N/A`, đúng là `0` |
| `LOWER` | Đã sửa | 10 | Excel 8, LibreOffice 1, Định nghĩa 1 | `=LOWER(A16)` ra `"ασ"`, đúng là `"ας"` |
| `MAKEARRAY` | Đã sửa | 5 | Excel 2, Microsoft 3 | `=MAKEARRAY(2,2,LAMBDA(r,r))` ra `#VALUE!,#VALUE!;#VALUE!,#VALU…`, đúng là `#VALUE!` |
| `MAP` | Đã sửa | 6 | Excel 2, Microsoft 3, Web 1 | `=MAP(A1:C2,LAMBDA(a,b,a))` ra `1,2;4,5`, đúng là `#VALUE!` |
| `MATCH` | Đã sửa | 38 | Excel 24, Microsoft 11, Định nghĩa 3 | `=MATCH(40,B2:B5,-1)` ra `3`, đúng là `#N/A` |
| `MAX` | Đã sửa | 13 | Excel 10, Định nghĩa 3 | `=MAX(,-1)` ra `-1`, đúng là `0` |
| `MAXA` | Đúng | 7 | Excel 2, Microsoft 5 |  |
| `MAXIFS` | Đã sửa | 10 | Excel 4, Microsoft 6 | `=MAXIFS(A2:A7,B2:B7,"b",D2:D7,A8)` ra `0`, đúng là `12` |
| `MDETERM` | Đúng | 11 | Excel 1, Microsoft 6, LibreOffice 1, Định nghĩa 3 |  |
| `MDURATION` | Đúng | 12 | Excel 1, Microsoft 4, Định nghĩa 7 |  |
| `MEDIAN` | Đúng | 18 | Excel 13, LibreOffice 2, Định nghĩa 3 |  |
| `MID` | Đúng | 14 | Excel 9, Microsoft 3, LibreOffice 1, Định nghĩa 1 |  |
| `MIDB` | Đúng | 5 | LibreOffice 5 |  |
| `MIN` | Đã sửa | 12 | Excel 10, Định nghĩa 2 | `=MIN(5,)` ra `5`, đúng là `0` |
| `MINA` | Đúng | 6 | Excel 4, LibreOffice 1, Định nghĩa 1 |  |
| `MINIFS` | Đã sửa | 10 | Excel 4, Microsoft 6 | `=MINIFS(A2:A7,B2:B7,"b",D2:D7,A8)` ra `0`, đúng là `1` |
| `MINUTE` | Đã sửa | 20 | Excel 16, LibreOffice 2, Định nghĩa 2 | `=MINUTE("6:45 PM")` ra `#VALUE!`, đúng là `45` |
| `MINVERSE` | Đúng | 11 | Excel 4, Microsoft 4, Định nghĩa 3 |  |
| `MIRR` | Đã sửa | 22 | Excel 19, Microsoft 3 | `=-MIRR(A7:B7,C7,D7)` ra `#DIV/0!`, đúng là `1` |
| `MMULT` | Đúng | 12 | Excel 8, LibreOffice 1, Định nghĩa 3 |  |
| `MOD` | Đã sửa | 17 | Excel 11, Microsoft 5, Định nghĩa 1 | `=MOD(A20,B20)` ra `0.0000000001000000082740371`, đúng là `9.999945316252479e-11` |
| `MODE` | Đã sửa | 13 | Excel 7, Microsoft 2, LibreOffice 2, Định nghĩa 2 | `=MODE(B9,2,D7)` ra `2`, đúng là `#VALUE!` |
| `MODE.MULT` | Đúng | 9 | Excel 6, Microsoft 1, Định nghĩa 2 |  |
| `MODE.SNGL` | Đúng | 10 | Excel 6, LibreOffice 2, Định nghĩa 2 |  |
| `MONTH` | Đã sửa | 18 | Excel 14, LibreOffice 1, Định nghĩa 3 | `=MONTH("5/3/2026")` ra `3`, đúng là `5` |
| `MROUND` | Đã sửa | 16 | Excel 11, Microsoft 4, Định nghĩa 1 | `=MROUND(,B34)` ra `0`, đúng là `#N/A` |
| `MULTINOMIAL` | Đã sửa | 13 | Excel 9, Microsoft 3, Định nghĩa 1 | `=MULTINOMIAL(F19,2)` ra `1`, đúng là `#VALUE!` |
| `MUNIT` | Đúng | 9 | Excel 6, Microsoft 3 |  |
| `N` | Đúng | 16 | Excel 11, Microsoft 5 |  |
| `NA` | Đúng | 3 | Microsoft 1, LibreOffice 2 |  |
| `NEGBINOM.DIST` | Đã sửa | 19 | Excel 10, Microsoft 7, Định nghĩa 2 | `=NEGBINOM.DIST({0,1},2,0.5,FALSE)` ra `0.25000000000000006,EMPTY`, đúng là `{0.25,0.25}` |
| `NEGBINOMDIST` | Đã sửa | 4 | Định nghĩa 4 | `=NEGBINOMDIST({0,1},2,0.5)` ra `0.25000000000000006,EMPTY`, đúng là `{0.25,0.25}` |
| `NETWORKDAYS` | Đã sửa | 30 | Excel 26, Microsoft 3, Định nghĩa 1 | `=NETWORKDAYS(B33,A33)` ra `0`, đúng là `#VALUE!` |
| `NETWORKDAYS.INTL` | Đã sửa | 50 | Excel 45, Microsoft 4, LibreOffice 1 | `=NETWORKDAYS.INTL(B55,A55)` ra `1`, đúng là `#NUM!` |
| `NOMINAL` | Đã sửa | 17 | Excel 15, Microsoft 1, Định nghĩa 1 | `=NOMINAL(A20,B20)` ra `10`, đúng là `#VALUE!` |
| `NORM.DIST` | Đã sửa | 16 | Excel 11, Định nghĩa 5 | `=NORM.DIST(1,{0,1},1,FALSE)` ra `0.24197072451914337,EMPTY`, đúng là `{0.241970724519143,0.39894228…` |
| `NORM.INV` | Đã sửa | 12 | Excel 8, Định nghĩa 4 | `=NORM.INV({0.1;0.9},0,1)` ra `-1.2815515655446008;EMPTY`, đúng là `{-1.2815515655446;1.281551565…` |
| `NORM.S.DIST` | Đã sửa | 14 | Excel 9, Định nghĩa 5 | `=NORM.S.DIST(1,{TRUE,FALSE})` ra `0.8413447460685429,EMPTY`, đúng là `{0.841344746068543,0.24197072…` |
| `NORM.S.INV` | Đúng | 13 | Excel 8, Định nghĩa 5 |  |
| `NORMDIST` | Đã sửa | 5 | Định nghĩa 5 | `=NORMDIST(1,{0,1},1,FALSE)` ra `0.24197072451914337,EMPTY`, đúng là `{0.241970724519143,0.39894228…` |
| `NORMINV` | Đã sửa | 4 | Định nghĩa 4 | `=NORMINV({0.1;0.9},0,1)` ra `-1.2815515655446008;EMPTY`, đúng là `{-1.2815515655446;1.281551565…` |
| `NORMSDIST` | Đúng | 4 | Định nghĩa 4 |  |
| `NORMSINV` | Đúng | 5 | Định nghĩa 5 |  |
| `NOT` | Đã sửa | 32 | Excel 32 | `=NOT(A31)` ra `FALSE`, đúng là `#VALUE!` |
| `NOW` | Đúng | 5 | Định nghĩa 5 |  |
| `NPER` | Đã sửa | 17 | Excel 13, Microsoft 3, Định nghĩa 1 | `=NPER(0.000000000001,-1,120)` ra `119.98934279925494`, đúng là `120.00000000726` |
| `NPV` | Đã sửa | 25 | Excel 21, Microsoft 3, Định nghĩa 1 | `=NPV(-1,B6)` ra `#DIV/0!`, đúng là `#N/A` |
| `NUMBERVALUE` | Đã sửa | 32 | Excel 23, Microsoft 5, LibreOffice 2, Định nghĩa 2 | `=NUMBERVALUE("%")` ra `#VALUE!`, đúng là `0` |
| `OCT2BIN` | Đã sửa | 19 | Excel 16, Microsoft 2, LibreOffice 1 | `=OCT2BIN({7;10})` ra `"111";EMPTY`, đúng là `{"111";"1000"}` |
| `OCT2DEC` | Đã sửa | 12 | Excel 9, Microsoft 2, LibreOffice 1 | `=OCT2DEC({7;10})` ra `7;EMPTY`, đúng là `{7;8}` |
| `OCT2HEX` | Đã sửa | 19 | Excel 16, Microsoft 2, LibreOffice 1 | `=OCT2HEX({17;10})` ra `"F";EMPTY`, đúng là `{"F";"8"}` |
| `ODD` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `ODDFPRICE` | Đã sửa | 35 | Excel 16, Microsoft 6, Định nghĩa 13 | `=ODDFPRICE(DATE(2009,3,1),DATE(2021,3,1),DATE(2008,10,15),D…` ra `91.77819580716152`, đúng là `#NUM!` |
| `ODDFYIELD` | Đã sửa | 20 | Excel 8, Microsoft 4, Định nghĩa 8 | `=ODDFYIELD(DATE(2009,3,1),DATE(2021,3,1),DATE(2008,10,15),D…` ra `0.06230926215971583`, đúng là `#NUM!` |
| `ODDLPRICE` | Đã sửa | 25 | Excel 10, Microsoft 4, Định nghĩa 11 | `=ODDLPRICE(DATE(2007,10,15),DATE(2008,6,15),DATE(2008,2,7),…` ra `99.89484752891693`, đúng là `#NUM!` |
| `ODDLYIELD` | Đã sửa | 18 | Excel 9, Microsoft 5, Định nghĩa 4 | `=ODDLYIELD(DATE(2007,10,15),DATE(2008,6,15),DATE(2008,2,7),…` ra `0.06628787878787865`, đúng là `#NUM!` |
| `OFFSET` | Đã sửa | 25 | Excel 17, Microsoft 4, Định nghĩa 4 | `=SUM(OFFSET(C9,0,0,-2,-2))` ra `#REF!`, đúng là `47` |
| `OR` | Đã sửa | 27 | Excel 27 | `=OR("", TRUE)` ra `#VALUE!`, đúng là `TRUE` |
| `PDURATION` | Đúng | 19 | Excel 17, Microsoft 2 |  |
| `PEARSON` | Đã sửa | 11 | Excel 4, Microsoft 3, LibreOffice 2, Định nghĩa 2 | `=PEARSON(D3:D7,B3:B7)` ra `#DIV/0!`, đúng là `#N/A` |
| `PERCENTILE` | Đúng | 9 | Microsoft 3, LibreOffice 2, Định nghĩa 4 |  |
| `PERCENTILE.EXC` | Đúng | 12 | Excel 9, LibreOffice 1, Định nghĩa 2 |  |
| `PERCENTILE.INC` | Đúng | 15 | Excel 9, LibreOffice 2, Định nghĩa 4 |  |
| `PERCENTOF` | Đúng | 4 | Microsoft 3, Định nghĩa 1 |  |
| `PERCENTRANK` | Đã sửa | 9 | Microsoft 6, LibreOffice 1, Định nghĩa 2 | `=PERCENTRANK(D2:D10,1)` ra `#N/A`, đúng là `#NUM!` |
| `PERCENTRANK.EXC` | Đã sửa | 12 | Excel 4, Microsoft 5, LibreOffice 1, Định nghĩa 2 | `=PERCENTRANK.EXC(D2:D10,1)` ra `#N/A`, đúng là `#NUM!` |
| `PERCENTRANK.INC` | Đã sửa | 13 | Excel 4, Microsoft 6, LibreOffice 1, Định nghĩa 2 | `=PERCENTRANK.INC(D2:D10,1)` ra `#N/A`, đúng là `#NUM!` |
| `PERMUT` | Đã sửa | 17 | Excel 8, LibreOffice 2, Định nghĩa 7 | `=PERMUT(1E15,1E15)` làm treo máy, đúng là `#NUM!` |
| `PERMUTATIONA` | Đúng | 15 | Excel 8, LibreOffice 1, Định nghĩa 6 |  |
| `PHI` | Đúng | 9 | Excel 6, Định nghĩa 3 |  |
| `PI` | Đúng | 3 | Excel 1, Định nghĩa 2 |  |
| `PIVOTBY` | Còn sai một phần | 10 | Microsoft 9, Web 1 | vectơ hàm dọc `VSTACK(SUM,AVERAGE)` |
| `PMT` | Đã sửa | 27 | Excel 22, Microsoft 3, Định nghĩa 2 | `=PMT(A8,B8,C8)` ra `290.90909090909093`, đúng là `#NUM!` |
| `POISSON` | Đã sửa | 11 | Excel 2, Microsoft 5, Định nghĩa 4 | `=POISSON(A1:A3,2,TRUE)` ra `0.4060058497098382;EMPTY;EMPTY`, đúng là `{0.406005849709838;0.67667641…` |
| `POISSON.DIST` | Đã sửa | 20 | Excel 11, Microsoft 5, Định nghĩa 4 | `=POISSON.DIST(A1:A3,2,TRUE)` ra `0.4060058497098382;EMPTY;EMPTY`, đúng là `{0.406005849709838;0.67667641…` |
| `POWER` | Đã sửa | 15 | Excel 12, Định nghĩa 3 | `=POWER(-8,1/3)` ra `#NUM!`, đúng là `-2` |
| `PPMT` | Đã sửa | 29 | Excel 27, Microsoft 2 | `=PPMT(A17,B17,C17,D17)` ra `#NUM!`, đúng là `-3186.4035714405527±3e-06` |
| `PRICE` | Đã sửa | 32 | Excel 15, Microsoft 5, Định nghĩa 12 | `=PRICE(DATE(2008,2,15),DATE(2013,11,10),0.05,,100,2)` ra `128.68055555555554`, đúng là `#N/A` |
| `PRICEDISC` | Đúng | 11 | Microsoft 6, Định nghĩa 5 |  |
| `PRICEMAT` | Đã sửa | 10 | Microsoft 5, Định nghĩa 5 | `=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),…` ra `99.02678674581475`, đúng là `#N/A` |
| `PROB` | Đã sửa | 16 | Excel 8, Microsoft 3, LibreOffice 1, Định nghĩa 4 | `=PROB(A3:A6,B3:B6,2)` ra `0.1`, đúng là `#NUM!` |
| `PRODUCT` | Đã sửa | 14 | Excel 9, Microsoft 3, LibreOffice 2 | `=PRODUCT(5,)` ra `5`, đúng là `0` |
| `PROPER` | Đã sửa | 15 | Excel 12, Microsoft 1, LibreOffice 2 | `=PROPER(A8)` ra `"SS"`, đúng là `"ß"` |
| `PV` | Đã sửa | 19 | Excel 16, Microsoft 1, Định nghĩa 2 | `=PV(-1,20,300)` ra `#NUM!`, đúng là `#DIV/0!` |
| `QUARTILE` | Đúng | 9 | Microsoft 4, LibreOffice 1, Định nghĩa 4 |  |
| `QUARTILE.EXC` | Đúng | 13 | Excel 9, LibreOffice 1, Định nghĩa 3 |  |
| `QUARTILE.INC` | Đúng | 14 | Excel 9, LibreOffice 1, Định nghĩa 4 |  |
| `QUOTIENT` | Đã sửa | 13 | Excel 9, Microsoft 3, Định nghĩa 1 | `=QUOTIENT(A39,B39)` ra `1`, đúng là `#VALUE!` |
| `RADIANS` | Đúng | 11 | Excel 9, Định nghĩa 2 |  |
| `RAND` | Đúng | 2 | Định nghĩa 2 |  |
| `RANDARRAY` | Đúng | 6 | Microsoft 5, Định nghĩa 1 |  |
| `RANDBETWEEN` | Đúng | 5 | Microsoft 2, LibreOffice 2, Định nghĩa 1 |  |
| `RANK` | Đã sửa | 8 | Microsoft 2, LibreOffice 2, Định nghĩa 4 | `=RANK(10,A1:A3,0.5)` xếp giảm dần, đúng là tăng dần |
| `RANK.AVG` | Đúng | 10 | Excel 4, LibreOffice 2, Định nghĩa 4 |  |
| `RANK.EQ` | Đúng | 10 | Excel 4, LibreOffice 2, Định nghĩa 4 |  |
| `RATE` | Đã sửa | 31 | Excel 27, Microsoft 2, Định nghĩa 2 | `=RATE(48,-0.0000000002,0.000000008)` ra `0.00773300798041486`, đúng là `0.007701472488202` |
| `RECEIVED` | Đã sửa | 11 | Microsoft 5, Định nghĩa 6 | `=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000,,)` ra `#NUM!`, đúng là `#N/A` |
| `REDUCE` | Đúng | 5 | Excel 1, Microsoft 3, Định nghĩa 1 |  |
| `REGEXEXTRACT` | Còn sai một phần | 10 | Excel 1, Microsoft 4, Google 1, Định nghĩa 4 | thiếu lookaround, tham chiếu ngược, `\p{…}` |
| `REGEXMATCH` | Còn sai một phần | 6 | Google 3, Định nghĩa 3 | thiếu `\p{…}` |
| `REGEXREPLACE` | Còn sai một phần | 8 | Excel 1, Microsoft 5, Định nghĩa 2 | thiếu lookaround, tham chiếu ngược, `\p{…}` |
| `REGEXTEST` | Còn sai một phần | 10 | Excel 3, Microsoft 6, Định nghĩa 1 | thiếu lookaround, tham chiếu ngược, `\p{…}` |
| `REPLACE` | Đúng | 10 | Excel 1, Microsoft 3, LibreOffice 6 |  |
| `REPLACEB` | Đúng | 3 | LibreOffice 3 |  |
| `REPT` | Đúng | 20 | Excel 15, Microsoft 4, Định nghĩa 1 |  |
| `RIGHT` | Đã sửa | 12 | Excel 8, Microsoft 2, LibreOffice 1, Định nghĩa 1 | `=RIGHT("Calc",)` ra `"c"`, đúng là `""` |
| `RIGHTB` | Đúng | 5 | LibreOffice 5 |  |
| `ROMAN` | Đúng | 19 | Microsoft 10, LibreOffice 7, Định nghĩa 2 |  |
| `ROUND` | Đúng | 20 | Excel 12, Microsoft 7, Định nghĩa 1 |  |
| `ROUNDDOWN` | Đã sửa | 16 | Excel 9, Microsoft 5, LibreOffice 1, Định nghĩa 1 | `=ROUNDDOWN(8.94-8,2)` ra `0.93`, đúng là `0.94` |
| `ROUNDUP` | Đã sửa | 16 | Excel 10, Microsoft 5, Định nghĩa 1 | `=ROUNDUP(A47,B47)` ra `#NUM!`, đúng là `7.123` |
| `ROW` | Đã sửa | 17 | Excel 10, Microsoft 3, Định nghĩa 4 | `=MAX((B:B<>"")*ROW(B:B))` ra `#N/A`, đúng là `5` |
| `ROWS` | Đúng | 16 | Excel 12, Microsoft 2, Định nghĩa 2 |  |
| `RRI` | Đúng | 13 | Excel 11, Microsoft 2 |  |
| `RSQ` | Đã sửa | 12 | Excel 5, Microsoft 4, LibreOffice 2, Định nghĩa 1 | `=RSQ(D3:D9,B3:B9)` ra `#DIV/0!`, đúng là `#N/A` |
| `SCAN` | Đúng | 5 | Excel 2, Microsoft 2, Định nghĩa 1 |  |
| `SEARCH` | Đã sửa | 31 | Excel 25, Microsoft 4, LibreOffice 2 | `=SEARCH(1,0.00001)` ra `1`, đúng là `7` |
| `SEARCHB` | Đúng | 4 | LibreOffice 4 |  |
| `SEC` | Đã sửa | 13 | Excel 9, Microsoft 3, Định nghĩa 1 | `=SEC(2^27)` ra `1.5481740275720066`, đúng là `#NUM!` |
| `SECH` | Đúng | 12 | Excel 9, Microsoft 2, Định nghĩa 1 |  |
| `SECOND` | Đã sửa | 19 | Excel 16, LibreOffice 2, Định nghĩa 1 | `=SECOND("17:20:05")` ra `#VALUE!`, đúng là `5` |
| `SEQUENCE` | Đã sửa | 22 | Excel 12, Microsoft 5, Định nghĩa 5 | `=SEQUENCE(1048577)` ra `#SPILL!`, đúng là `#VALUE!` |
| `SERIESSUM` | Đúng | 10 | Excel 6, Microsoft 2, Định nghĩa 2 |  |
| `SHEET` | Đúng | 9 | Excel 4, Microsoft 4, LibreOffice 1 |  |
| `SHEETS` | Đúng | 2 | LibreOffice 2 |  |
| `SIGN` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `SIN` | Đúng | 14 | Excel 9, Microsoft 4, Định nghĩa 1 |  |
| `SINGLE` | Đã sửa | 16 | Excel 10, Microsoft 4, Định nghĩa 2 | `=OFFSET(@A1:A3,1,0)` ra `#VALUE!`, đúng là `6` |
| `SINH` | Đúng | 13 | Excel 9, Microsoft 1, Định nghĩa 3 |  |
| `SKEW` | Đúng | 11 | Excel 3, Microsoft 3, LibreOffice 3, Định nghĩa 2 |  |
| `SKEW.P` | Đúng | 7 | Excel 3, LibreOffice 2, Định nghĩa 2 |  |
| `SLN` | Đã sửa | 13 | Excel 11, Microsoft 1, Định nghĩa 1 | `=SLN(100,10,{5,10})` ra `18,EMPTY`, đúng là `{18,9}` |
| `SLOPE` | Đã sửa | 13 | Excel 5, Microsoft 4, LibreOffice 2, Định nghĩa 2 | `=SLOPE(D3:D9,B3:B9)` ra `#DIV/0!`, đúng là `#N/A` |
| `SMALL` | Đúng | 19 | Excel 15, LibreOffice 2, Định nghĩa 2 |  |
| `SORT` | Đúng | 12 | Excel 5, Microsoft 4, Định nghĩa 3 |  |
| `SORTBY` | Đúng | 7 | Excel 2, Microsoft 5 |  |
| `SORTN` | Đã sửa | 7 | Google 7 | `=SORTN(A2:C6,3,2,B2:B6,FALSE)` ra `"Alice",100,90;"Devon",100,95…`, đúng là `{"Alice",100,90;"Carol",80,85…` |
| `SPLIT` | Đã sửa | 7 | Google 7 | `=SPLIT("1,2,3",",")` ra `"1","2","3"`, đúng là `{1,2,3}` |
| `SQRT` | Đúng | 11 | Excel 9, Định nghĩa 2 |  |
| `SQRTPI` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `STANDARDIZE` | Đã sửa | 13 | Excel 7, Microsoft 3, LibreOffice 1, Định nghĩa 2 | `=STANDARDIZE(A1:A3,42,2)` ra `-1;EMPTY;EMPTY`, đúng là `{-1;0;1}` |
| `STDEV` | Đúng | 14 | Excel 6, LibreOffice 4, Định nghĩa 4 |  |
| `STDEV.P` | Đúng | 14 | Excel 7, LibreOffice 2, Định nghĩa 5 |  |
| `STDEV.S` | Đúng | 15 | Excel 7, LibreOffice 4, Định nghĩa 4 |  |
| `STDEVA` | Đúng | 10 | Excel 4, Microsoft 1, LibreOffice 2, Định nghĩa 3 |  |
| `STDEVP` | Đúng | 10 | Excel 3, LibreOffice 2, Định nghĩa 5 |  |
| `STDEVPA` | Đúng | 9 | Excel 4, LibreOffice 2, Định nghĩa 3 |  |
| `STEYX` | Đúng | 12 | Excel 5, Microsoft 4, LibreOffice 1, Định nghĩa 2 |  |
| `SUBSTITUTE` | Đã sửa | 27 | Excel 23, Microsoft 3, LibreOffice 1 | `=SUBSTITUTE(A1,"-","+",)` ra `"a+b+c"`, đúng là `#VALUE!` |
| `SUBTOTAL` | Đã sửa | 11 | Excel 7, Microsoft 2, LibreOffice 2 | `=SUBTOTAL(3,B1:B4)` ra `#DIV/0!`, đúng là `4` |
| `SUM` | Đúng | 13 | Excel 11, Định nghĩa 2 |  |
| `SUMIF` | Đã sửa | 23 | Excel 14, Microsoft 8, Định nghĩa 1 | `=SUMIF(A1:A6,D1,B1:B6)` ra `1020`, đúng là `212` |
| `SUMIFS` | Đúng | 11 | Excel 6, Microsoft 2, LibreOffice 2, Định nghĩa 1 |  |
| `SUMPRODUCT` | Còn sai một phần | 12 | Excel 5, Microsoft 2, LibreOffice 1, Định nghĩa 4 | cột trọn vẹn trong phép tính mảng bị cắt ở dòng cuối có dữ liệu |
| `SUMSQ` | Đúng | 11 | Excel 9, Định nghĩa 2 |  |
| `SUMX2MY2` | Đã sửa | 8 | Excel 4, Microsoft 4 | `=SUMX2MY2(E8:E14,F8:F14)` ra `0`, đúng là `#DIV/0!` |
| `SUMX2PY2` | Đã sửa | 6 | Excel 2, Microsoft 3, Định nghĩa 1 | `=SUMX2PY2(B14:B16,E15:E17)` ra `0`, đúng là `#DIV/0!` |
| `SUMXMY2` | Đã sửa | 6 | Excel 2, Microsoft 3, Định nghĩa 1 | `=SUMXMY2(E15:E16,C15:C16)` ra `0`, đúng là `#DIV/0!` |
| `SWITCH` | Đúng | 16 | Excel 11, Microsoft 5 |  |
| `SYD` | Đúng | 17 | Excel 15, Microsoft 2 |  |
| `T` | Đúng | 11 | Excel 7, Microsoft 3, LibreOffice 1 |  |
| `T.DIST` | Đã sửa | 20 | Excel 12, Microsoft 3, Định nghĩa 5 | `=T.DIST(A1:A3,5,TRUE)` ra `0.8183912661754382;EMPTY;EMPTY`, đúng là `{0.818391266175439;0.94903026…` |
| `T.DIST.2T` | Đã sửa | 15 | Excel 11, Định nghĩa 4 | `=T.DIST.2T(A1:A3,5)` ra `0.36321746764912344;EMPTY;EMP…`, đúng là `{0.363217467649123;0.10193947…` |
| `T.DIST.RT` | Đã sửa | 16 | Excel 11, Định nghĩa 5 | `=T.DIST.RT(A1:A3,5)` ra `0.18160873382456172;EMPTY;EMP…`, đúng là `{0.181608733824561;0.05096973…` |
| `T.INV` | Đã sửa | 12 | Excel 9, Định nghĩa 3 | `=T.INV({0.1,0.9},5)` ra `-1.4758840488244804,EMPTY`, đúng là `{-1.47588404882448,1.47588404…` |
| `T.INV.2T` | Đã sửa | 13 | Excel 10, Định nghĩa 3 | `=T.INV.2T(0.05,A1:A3)` ra `12.706204736174707;EMPTY;EMPTY`, đúng là `{12.7062047361747;4.302652729…` |
| `T.TEST` | Đã sửa | 12 | Excel 3, Microsoft 4, Định nghĩa 5 | `=T.TEST(A1:A6,B1:B6,{1,2},2)` ra `0.17626811244761698,EMPTY`, đúng là `{0.176268112447617,0.35253622…` |
| `TAKE` | Đã sửa | 15 | Excel 9, Microsoft 6 | `=TAKE(A2:C3,,)` ra `#VALUE!,EMPTY,EMPTY;EMPTY,EMP…`, đúng là `{1,2,3;4,5,6}` |
| `TAN` | Đúng | 12 | Excel 8, Microsoft 3, Định nghĩa 1 |  |
| `TANH` | Đúng | 12 | Excel 9, Định nghĩa 3 |  |
| `TBILLEQ` | Đã sửa | 17 | Excel 13, Microsoft 3, Định nghĩa 1 | `=TBILLEQ(DATE(2008,3,31),,0.09)` ra `#NUM!`, đúng là `#N/A` |
| `TBILLPRICE` | Đã sửa | 17 | Excel 13, Microsoft 3, Định nghĩa 1 | `=TBILLPRICE(DATE(2008,3,31),,0.09)` ra `#NUM!`, đúng là `#N/A` |
| `TBILLYIELD` | Đã sửa | 17 | Excel 13, Microsoft 3, Định nghĩa 1 | `=TBILLYIELD(DATE(2008,3,31),,0.09)` ra `#NUM!`, đúng là `#N/A` |
| `TDIST` | Đã sửa | 11 | Microsoft 6, Định nghĩa 5 | `=TDIST(2,5,{1,2})` ra `0.0509697394149291,EMPTY`, đúng là `{0.0509697394149292,0.1019394…` |
| `TEXT` | Đã sửa | 87 | Excel 67, Microsoft 7, LibreOffice 10, Định nghĩa 3 | `=TEXT(5,"")` ra `"5"`, đúng là `""` |
| `TEXTAFTER` | Đã sửa | 21 | Excel 14, Microsoft 6, Định nghĩa 1 | `=TEXTAFTER(A25,B25,C25,D25,E25,F25)` ra `0`, đúng là `""` |
| `TEXTBEFORE` | Đã sửa | 18 | Excel 14, Microsoft 3, Định nghĩa 1 | `=TEXTBEFORE(A16,B16,C16,D16,E16, F16)` ra `"123 the 456 "`, đúng là `"123 "` |
| `TEXTJOIN` | Đã sửa | 19 | Excel 18, Microsoft 1 | `=TEXTJOIN("-",,"a",,"b")` ra `"a--b"`, đúng là `"a-b"` |
| `TEXTSPLIT` | Đã sửa | 19 | Excel 14, Microsoft 2, Định nghĩa 3 | `=TEXTSPLIT(A2, "")` ra `"Hello"`, đúng là `#VALUE!` |
| `TIME` | Đúng | 31 | Excel 25, Microsoft 5, LibreOffice 1 |  |
| `TIMEVALUE` | Đã sửa | 55 | Excel 50, Microsoft 2, LibreOffice 2, Định nghĩa 1 | `=TIMEVALUE("12PM")` ra `#VALUE!`, đúng là `0.5` |
| `TINV` | Đã sửa | 12 | Excel 4, Microsoft 5, Định nghĩa 3 | `=TINV(0.05,A1:A3)` ra `12.706204736174707;EMPTY;EMPTY`, đúng là `{12.7062047361747;4.302652729…` |
| `TOCOL` | Đúng | 10 | Excel 5, Microsoft 4, Định nghĩa 1 |  |
| `TODAY` | Đúng | 5 | Định nghĩa 5 |  |
| `TOROW` | Đúng | 4 | Microsoft 3, Định nghĩa 1 |  |
| `TRANSPOSE` | Đúng | 10 | Excel 8, Microsoft 1, Định nghĩa 1 |  |
| `TREND` | Đúng | 20 | Excel 14, LibreOffice 1, Định nghĩa 5 |  |
| `TRIM` | Đúng | 10 | Excel 6, Microsoft 3, LibreOffice 1 |  |
| `TRIMMEAN` | Đã sửa | 16 | Excel 7, Microsoft 3, LibreOffice 1, Định nghĩa 5 | `=TRIMMEAN(E1:E10,{0.4,0.8})` ra `5.5,EMPTY`, đúng là `{5.5,5.5}` |
| `TRIMRANGE` | Đã sửa | 11 | Excel 2, Microsoft 9 | `=ROWS(B:.B)` ra `1048574`, đúng là `3` |
| `TRUE` | Đúng | 4 | Excel 1, LibreOffice 2, Định nghĩa 1 |  |
| `TRUNC` | Đã sửa | 14 | Excel 10, Định nghĩa 4 | `=TRUNC(A48,B48)` ra `#NUM!`, đúng là `1e100` |
| `TTEST` | Đã sửa | 9 | Microsoft 4, Định nghĩa 5 | `=TTEST(A1:A6,B1:B6,{1,2},2)` ra `0.17626811244761698,EMPTY`, đúng là `{0.176268112447617,0.35253622…` |
| `TYPE` | Đúng | 9 | Excel 4, Microsoft 4, LibreOffice 1 |  |
| `UNICHAR` | Đúng | 14 | Excel 10, Microsoft 2, LibreOffice 1, Định nghĩa 1 |  |
| `UNICODE` | Đúng | 13 | Excel 9, Microsoft 1, LibreOffice 3 |  |
| `UNIQUE` | Đúng | 11 | Excel 5, Microsoft 4, Định nghĩa 2 |  |
| `UPPER` | Đã sửa | 13 | Excel 11, LibreOffice 1, Định nghĩa 1 | `=UPPER(A4)` ra `"ʼN"`, đúng là `"ŉ"` |
| `VALUE` | Đã sửa | 21 | Excel 12, Microsoft 2, LibreOffice 5, Định nghĩa 2 | `=VALUE("5-")` ra `#VALUE!`, đúng là `-5` |
| `VALUETOTEXT` | Đã sửa | 14 | Excel 8, Microsoft 6 | `=VALUETOTEXT(A11)` ra `"7.12E-09"`, đúng là `"0.000000007123456"` |
| `VAR` | Đúng | 14 | Excel 6, LibreOffice 4, Định nghĩa 4 |  |
| `VAR.P` | Đúng | 14 | Excel 7, LibreOffice 2, Định nghĩa 5 |  |
| `VAR.S` | Đúng | 15 | Excel 7, LibreOffice 4, Định nghĩa 4 |  |
| `VARA` | Đúng | 9 | Excel 4, LibreOffice 2, Định nghĩa 3 |  |
| `VARP` | Đúng | 14 | Excel 7, LibreOffice 2, Định nghĩa 5 |  |
| `VARPA` | Đúng | 9 | Excel 4, LibreOffice 2, Định nghĩa 3 |  |
| `VDB` | Đã sửa | 18 | Microsoft 6, LibreOffice 7, Định nghĩa 5 | `=ISERROR(VDB(100,0,10,0,1,))` ra `FALSE`, đúng là `TRUE` |
| `VLOOKUP` | Đúng | 31 | Excel 20, Microsoft 9, LibreOffice 1, Định nghĩa 1 |  |
| `VSTACK` | Đúng | 9 | Excel 6, Microsoft 3 |  |
| `WEEKDAY` | Đúng | 51 | Excel 45, Microsoft 3, LibreOffice 2, Định nghĩa 1 |  |
| `WEEKNUM` | Đã sửa | 49 | Excel 45, Microsoft 2, LibreOffice 1, Định nghĩa 1 | `=WEEKNUM(0)` ra `1`, đúng là `0` |
| `WEIBULL` | Đã sửa | 9 | Microsoft 6, Định nghĩa 3 | `=WEIBULL(A1:A3,2,3,TRUE)` ra `0.10516068318563022;EMPTY;EMP…`, đúng là `{0.10516068318563;0.358819611…` |
| `WEIBULL.DIST` | Đã sửa | 14 | Excel 11, Định nghĩa 3 | `=WEIBULL.DIST(A1:A3,2,3,TRUE)` ra `0.10516068318563022;EMPTY;EMP…`, đúng là `{0.10516068318563;0.358819611…` |
| `WORKDAY` | Đã sửa | 29 | Excel 25, Microsoft 2, LibreOffice 1, Định nghĩa 1 | `=WORKDAY(,)` ra `0`, đúng là `#N/A` |
| `WORKDAY.INTL` | Đã sửa | 49 | Excel 45, Microsoft 4 | `=WORKDAY.INTL(,)` ra `0`, đúng là `#N/A` |
| `WRAPCOLS` | Đã sửa | 12 | Excel 7, Microsoft 5 | `=WRAPCOLS(IF(1=0, {1,2,3}),2)` ra `FALSE;#N/A`, đúng là `FALSE` |
| `WRAPROWS` | Đã sửa | 10 | Excel 5, Microsoft 5 | `=WRAPROWS(A2:C2,5)` ra `"A","B","C",#N/A`, đúng là `{"A","B","C"}` |
| `XIRR` | Đã sửa | 18 | Excel 11, Microsoft 4, Định nghĩa 3 | `=XIRR(A3:A7,)` ra `#NUM!`, đúng là `#N/A` |
| `XLOOKUP` | Đã sửa | 39 | Excel 26, Microsoft 12, Định nghĩa 1 | `=XLOOKUP(,L:L,M:M,,1,2)` ra `#N/A`, đúng là `6` |
| `XMATCH` | Đúng | 26 | Excel 18, Microsoft 7, Định nghĩa 1 |  |
| `XNPV` | Đã sửa | 16 | Excel 13, Microsoft 2, Định nghĩa 1 | `=XNPV(O7,A7:F7,H7:M7)` ra `39.46425844095462`, đúng là `#NUM!` |
| `XOR` | Đã sửa | 35 | Excel 33, Microsoft 2 | `=XOR("", TRUE)` ra `#VALUE!`, đúng là `TRUE` |
| `YEAR` | Đúng | 17 | Excel 13, LibreOffice 1, Định nghĩa 3 |  |
| `YEARFRAC` | Đã sửa | 39 | Excel 34, Microsoft 4, LibreOffice 1 | `=YEARFRAC($B$3,$A$3,H8)` ra `0.9972677595628415`, đúng là `#VALUE!` |
| `YIELD` | Đúng | 28 | Excel 16, Microsoft 6, Định nghĩa 6 |  |
| `YIELDDISC` | Đúng | 10 | Microsoft 5, Định nghĩa 5 |  |
| `YIELDMAT` | Đúng | 9 | Microsoft 5, Định nghĩa 4 |  |
| `Z.TEST` | Đã sửa | 12 | Excel 1, Microsoft 5, LibreOffice 2, Định nghĩa 4 | `=Z.TEST(A1:A7,{4,6})` ra `0.20966825979188652,EMPTY`, đúng là `{0.209668259791886,0.79033174…` |
| `ZTEST` | Đã sửa | 6 | LibreOffice 2, Định nghĩa 4 | `=ZTEST(A1:A7,{4,6})` ra `0.20966825979188652,EMPTY`, đúng là `{0.209668259791886,0.79033174…` |
