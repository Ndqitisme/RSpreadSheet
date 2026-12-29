/**
 * Operations, Sales, Workforce, and Inventory workbook template blueprints
 * (`sales-report`, `time-card`, `order-inventory`).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  docBannerCells,
  kvPairCells,
  loc,
  makeColumnStyleRanges,
  makeDataTemplateSpec,
  matrixCells,
  previewHeaderRow4,
  previewMetricRow,
  rowCells,
  STYLE_GRID_CENTER,
  STYLE_GRID_INT,
  STYLE_GRID_MONEY,
  STYLE_GRID_TEXT,
  STYLE_PARAM_DATE,
  STYLE_PARAM_NUM,
  STYLE_TOTAL_INT,
  STYLE_TOTAL_LABEL,
  STYLE_TOTAL_MONEY,
  type TemplateBlueprint,
  type TemplateCellSpec,
} from './template-shared.js';

function buildSalesCells(): TemplateCellSpec[] {
  const regSouth = loc('Miền Nam', 'South', '华南');
  const regNorth = loc('Miền Bắc', 'North', '华北');
  const regCentral = loc('Miền Trung', 'Central', '华中');
  const rawSales = [
    ['SP-101', loc('Máy quét mã vạch công nghiệp', 'Industrial Barcode Scanner', '工业条码扫描器'), loc('Kho vận Minh Phát', 'Minh Phat Logistics', '明发物流'), regSouth, 13200, 14100, 15000, 16100],
    ['SP-104', loc('Cân điện tử kiểm tra kiện hàng', 'Parcel Checkweigher Scale', '包裹检重电子秤'), loc('Thực phẩm An Phú', 'An Phu Foods', '安富食品'), regSouth, 9800, 10500, 11200, 12600],
    ['SP-208', loc('Máy in tem nhãn nhiệt tốc độ cao', 'High-Speed Thermal Label Printer', '高速热敏标签打印机'), loc('Dệt may Bắc Việt', 'Bac Viet Garment', '北越纺织'), regNorth, 16400, 17200, 18200, 19400],
    ['SP-305', loc('Hệ thống kệ tải trọng nặng', 'Heavy-Duty Pallet Racking', '重型托盘货架系统'), loc('Cảng cạn Đông Hải', 'Dong Hai ICD', '东海陆港'), regNorth, 20500, 21000, 22500, 24500],
    ['SP-412', loc('Thiết bị kiểm kho cầm tay PDA', 'Handheld Inventory PDA', '手持盘点终端 PDA'), loc('Bán lẻ Trung Tâm', 'Central Retail Co.', '中区零售'), regCentral, 11800, 12400, 13100, 14900],
    ['SP-519', loc('Cổng từ kiểm soát xuất nhập kho', 'RFID Dock Door Portal', 'RFID 出入库门禁通道'), loc('Điện tử Hòa Bình', 'Hoa Binh Electronics', '和平电子'), regCentral, 15600, 16200, 17000, 18800],
  ] as const;
  const salesMatrix = rawSales.map((row, idx) => [...row, `=SUM(E${5 + idx}:H${5 + idx})`] as const);
  return [
    ...docBannerCells(
      loc('BÁO CÁO DOANH SỐ BÁN HÀNG THEO KHU VỰC & QUÝ', 'REGIONAL QUARTERLY SALES REPORT', '区域季度销售业绩报表'),
      loc('Dòng tổng cuối bảng dùng SUBTOTAL(109) tự động cập nhật theo bộ lọc cột', 'Bottom total uses SUBTOTAL(109) and updates dynamically when filtered', '底部合计行采用 SUBTOTAL(109)，随自动筛选实时更新'),
    ),
    ...rowCells(3, 0, [loc('Mã SP', 'SKU', '产品编码'), loc('Sản phẩm', 'Product', '产品名称'), loc('Khách hàng', 'Customer', '客户'), loc('Khu vực', 'Region', '区域'), 'Q1', 'Q2', 'Q3', 'Q4', loc('Tổng năm', 'Annual Total', '年度合计')]),
    ...matrixCells(4, 0, salesMatrix),
    { row: 10, col: 3, value: loc('Tổng hiển thị', 'Filtered Total', '筛选合计'), style: STYLE_TOTAL_LABEL },
    ...rowCells(10, 4, ['=SUBTOTAL(109,E5:E10)', '=SUBTOTAL(109,F5:F10)', '=SUBTOTAL(109,G5:G10)', '=SUBTOTAL(109,H5:H10)', '=SUBTOTAL(109,I5:I10)'], STYLE_TOTAL_MONEY),
  ];
}

export function buildSalesBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'sales-report',
      loc('Báo cáo doanh số', 'Sales Report', '销售业绩报表'),
      loc('Doanh số Quý 1–Quý 4 kèm Lọc tự động và dòng tổng SUBTOTAL', 'Quarterly revenue with AutoFilter and dynamic SUBTOTAL', '季度销售额统计，内置自动筛选与 SUBTOTAL 动态汇总'),
      loc('Báo cáo doanh số.xlsx', 'Sales Report.xlsx', '销售业绩报表.xlsx'),
      loc('Doanh số', 'Sales', '销售报表'),
      '#8A3B12',
      [
        [{ text: loc('Sản phẩm', 'Product', '产品'), tone: 'header' }, { text: loc('Khách hàng', 'Customer', '客户'), tone: 'header' }, { text: 'Q1–Q3', align: 'right', tone: 'header' }, { text: loc('Cả năm', 'Annual', '全年'), align: 'right', tone: 'header' }],
        [{ text: loc('Máy quét mã', 'Scanner', '扫描器') }, { text: loc('Minh Phát', 'Minh Phat', '明发') }, { text: '42,300', align: 'right' }, { text: '58,400', align: 'right' }],
        [{ text: loc('Cân điện tử', 'Scale', '电子秤') }, { text: loc('An Phú', 'An Phu', '安富') }, { text: '31,500', align: 'right' }, { text: '44,100', align: 'right' }],
        [{ text: loc('Máy in nhãn', 'Printer', '打印机') }, { text: loc('Bắc Việt', 'Bac Viet', '北越') }, { text: '51,800', align: 'right' }, { text: '71,200', align: 'right' }],
        [{ text: loc('Hệ thống kệ', 'Racking', '重型货架') }, { text: loc('Đông Hải', 'Dong Hai', '东海') }, { text: '64,000', align: 'right' }, { text: '88,500', align: 'right' }],
        [{ text: loc('Tổng hiển thị', 'Filtered Total', '筛选合计'), tone: 'total', span: 3 }, { text: '382,000', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [96, 248, 168, 108, 108, 108, 108, 108, 136],
    rowHeights: { 0: 36, 3: 30 },
    frozenRows: 4,
    merges: [[0, 0, 0, 8], [1, 0, 1, 8]],
    autoFilter: [3, 0, 9, 8],
    rangeStyles: makeColumnStyleRanges(3, 9, '#8A3B12', [STYLE_GRID_CENTER, STYLE_GRID_TEXT, STYLE_GRID_TEXT, STYLE_GRID_CENTER, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY]),
    cells: buildSalesCells(),
    initialSelection: [4, 4],
  };
}

function buildTimeCardCells(): TemplateCellSpec[] {
  const days = [
    [loc('Thứ Hai', 'Monday', '星期一'), '2026-12-21', 8, 17.5, 1],
    [loc('Thứ Ba', 'Tuesday', '星期二'), '2026-12-22', 8, 18.5, 1],
    [loc('Thứ Tư', 'Wednesday', '星期三'), '2026-12-23', 8, 17, 1],
    [loc('Thứ Năm', 'Thursday', '星期四'), '2026-12-24', 8, 19, 1],
    [loc('Thứ Sáu', 'Friday', '星期五'), '2026-12-25', 8, 17.5, 1],
    [loc('Thứ Bảy', 'Saturday', '星期六'), '2026-12-26', 8, 12, 0],
    [loc('Chủ Nhật', 'Sunday', '星期日'), '2026-12-27', 0, 0, 0],
  ] as const;
  const dayMatrix = days.map(([dayLabel, isoDate, startHr, endHr, breakHr], idx) => {
    const er = 7 + idx;
    return [
      dayLabel,
      isoDate,
      startHr,
      endHr,
      breakHr,
      `=MAX(0,D${er}-C${er}-E${er})`,
      `=MIN(8,F${er})`,
      `=MAX(0,F${er}-8)`,
      `=G${er}*$B$4+H${er}*$B$4*$E$4`,
    ] as const;
  });
  return [
    ...docBannerCells(
      loc('PHIẾU CHẤM CÔNG & TÍNH LƯƠNG THEO GIỜ', 'WEEKLY EMPLOYEE TIME CARD', '员工周考勤与工时结算卡'),
      loc('Nhập giờ theo dạng thập phân (ví dụ 17,5 = 17:30); trên 8 giờ/ngày tự động tính tăng ca', 'Enter hours in decimal format (e.g. 17.5 = 17:30); hours above 8/day count as overtime', '按十进制小时录入（如 17.5 代表 17:30），超过 8 小时自动计入加班'),
    ),
    ...kvPairCells(3, 0, loc('Đơn giá giờ chuẩn', 'Regular Rate', '标准时薪'), 25, STYLE_PARAM_NUM),
    ...kvPairCells(3, 3, loc('Hệ số tăng ca', 'Overtime Mult.', '加班倍率'), 1.5, STYLE_PARAM_NUM),
    ...kvPairCells(3, 6, loc('Nhân sự', 'Employee', '员工姓名'), loc('Trần Minh Quân', 'Jordan Tran', '陈明军'), STYLE_GRID_TEXT),
    ...rowCells(5, 0, [loc('Thứ', 'Day', '星期'), loc('Ngày', 'Date', '日期'), loc('Giờ vào', 'In (hr)', '上班'), loc('Giờ ra', 'Out (hr)', '下班'), loc('Nghỉ (giờ)', 'Break', '休息'), loc('Tổng giờ', 'Total Hrs', '总工时'), loc('Giờ chuẩn', 'Regular', '标准工时'), loc('Tăng ca', 'Overtime', '加班工时'), loc('Thành tiền', 'Gross Pay', '应发薪酬')]),
    ...matrixCells(6, 0, dayMatrix),
    { row: 13, col: 4, value: loc('Tổng tuần', 'Weekly Total', '本周合计'), style: STYLE_TOTAL_LABEL },
    ...rowCells(13, 5, ['=SUM(F7:F13)', '=SUM(G7:G13)', '=SUM(H7:H13)', '=SUM(I7:I13)'], STYLE_TOTAL_MONEY),
  ];
}

export function buildTimeCardBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'time-card',
      loc('Bảng chấm công', 'Time Card', '考勤工时卡'),
      loc('Tách tự động giờ chuẩn, giờ tăng ca hệ số 1,5 và thù lao tuần', 'Weekly regular vs 1.5x overtime hours and pay calculation', '自动拆分标准工时、1.5倍加班工时与周薪结算'),
      loc('Bảng chấm công tuần.xlsx', 'Weekly Time Card.xlsx', '周考勤工时卡.xlsx'),
      loc('Chấm công', 'Time Card', '工时卡'),
      '#374151',
      [
        [{ text: loc('BẢNG CHẤM CÔNG TUẦN', 'WEEKLY TIME CARD', '员工周工时卡'), tone: 'title', span: 4 }],
        previewHeaderRow4(loc('Thứ', 'Day', '星期'), loc('Giờ chuẩn', 'Reg', '标准'), loc('Tăng ca', 'OT', '加班'), loc('Thành tiền', 'Pay', '薪酬')),
        previewMetricRow(loc('Thứ Hai', 'Mon', '周一'), '8.0', '0.5', '218.75'),
        previewMetricRow(loc('Thứ Ba', 'Tue', '周二'), '8.0', '1.5', '256.25'),
        previewMetricRow(loc('Thứ Tư', 'Wed', '周三'), '8.0', '0.0', '200.00'),
        [{ text: loc('Tổng tuần', 'Weekly Total', '本周合计'), tone: 'total', span: 3 }, { text: '1,268.75', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [112, 112, 92, 92, 96, 100, 100, 100, 132],
    rowHeights: { 0: 36, 5: 30 },
    merges: [[0, 0, 0, 8], [1, 0, 1, 8]],
    rangeStyles: makeColumnStyleRanges(5, 12, '#374151', [STYLE_GRID_TEXT, STYLE_PARAM_DATE, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY]),
    cells: buildTimeCardCells(),
    initialSelection: [6, 3],
  };
}

const INV_STATUS = {
  reorder: loc('Cần nhập thêm', 'Reorder', '需补货'),
  ok: loc('Đủ tồn', 'In Stock', '库存充足'),
} as const;

function buildInventoryCells(): TemplateCellSpec[] {
  const rawSkus = [
    ['SKU-1001', loc('Thùng carton 5 lớp đóng hàng xuất', '5-Ply Export Shipping Carton', '五层外贸包装纸箱'), loc('Thùng', 'Box', '只'), 500, 400, 280, 200],
    ['SKU-1002', loc('Cuộn màng bọc pallet PE 50cm', 'PE Pallet Stretch Film 50cm', 'PE 托盘缠绕膜 50cm'), loc('Cuộn', 'Roll', '卷'), 95, 30, 80, 60],
    ['SKU-1003', loc('Cuộn tem nhãn nhiệt 100×150mm', 'Thermal Shipping Label 100×150', '热敏物流标签纸 100×150'), loc('Cuộn', 'Roll', '卷'), 240, 200, 130, 120],
    ['SKU-1004', loc('Băng keo niêm phong hàng giá trị cao', 'Tamper-Evident Security Tape', '防拆封安全胶带'), loc('Cuộn', 'Roll', '卷'), 110, 40, 80, 80],
    ['SKU-1005', loc('Túi khí chèn lót chống sốc kiện hàng', 'Inflatable Air Cushion Pack', '缓冲充气袋'), loc('Thùng', 'Case', '箱'), 180, 120, 90, 100],
    ['SKU-1006', loc('Dây đai nhựa PP đóng kiện pallet', 'PP Pallet Strapping Band', 'PP 托盘打包带'), loc('Cuộn', 'Coil', '卷'), 210, 100, 80, 90],
  ] as const;
  const skuMatrix = rawSkus.map(([sku, name, unit, opening, inbound, outbound, safety], idx) => {
    const er = 5 + idx;
    const statusFormula = loc(
      `=IF(G${er}<=H${er},"${INV_STATUS.reorder.vi}","${INV_STATUS.ok.vi}")`,
      `=IF(G${er}<=H${er},"${INV_STATUS.reorder.en}","${INV_STATUS.ok.en}")`,
      `=IF(G${er}<=H${er},"${INV_STATUS.reorder.zh}","${INV_STATUS.ok.zh}")`,
    );
    return [sku, name, unit, opening, inbound, outbound, `=D${er}+E${er}-F${er}`, safety, statusFormula] as const;
  });
  const countReorder = loc(`=COUNTIF(I5:I10,"${INV_STATUS.reorder.vi}")`, `=COUNTIF(I5:I10,"${INV_STATUS.reorder.en}")`, `=COUNTIF(I5:I10,"${INV_STATUS.reorder.zh}")`);
  return [
    ...docBannerCells(
      loc('BẢNG THEO DÕI NHẬP XUẤT TỒN KHO VẬT TƯ & ĐƠN HÀNG', 'ORDER & INVENTORY STOCK TRACKER', '订单与仓储进销存跟踪表'),
      loc('Tồn cuối = Tồn đầu + Nhập − Xuất; tự động cảnh báo khi Tồn cuối <= Định mức an toàn', 'Closing Stock = Opening + Inbound − Outbound; flags SKUs at or below safety stock', '期末库存 = 期初 + 入库 − 出库；低于或等于安全库存自动提示补货'),
    ),
    ...rowCells(3, 0, [loc('Mã SKU', 'SKU', '物料编码'), loc('Tên vật tư / hàng hóa', 'Item Name', '物料名称'), loc('ĐVT', 'Unit', '单位'), loc('Tồn đầu', 'Opening', '期初库存'), loc('Nhập kỳ', 'Inbound', '本期入库'), loc('Xuất kỳ', 'Outbound', '本期出库'), loc('Tồn cuối', 'On Hand', '期末库存'), loc('Định mức an toàn', 'Safety Stock', '安全库存'), loc('Trạng thái', 'Status', '库存状态')]),
    ...matrixCells(4, 0, skuMatrix),
    { row: 10, col: 2, value: loc('Tổng cộng', 'Total', '合计'), style: STYLE_TOTAL_LABEL },
    ...rowCells(10, 3, ['=SUBTOTAL(109,D5:D10)', '=SUBTOTAL(109,E5:E10)', '=SUBTOTAL(109,F5:F10)', '=SUBTOTAL(109,G5:G10)', '=SUBTOTAL(109,H5:H10)', countReorder], STYLE_TOTAL_INT),
  ];
}

export function buildInventoryBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'order-inventory',
      loc('Theo dõi đơn hàng & Tồn kho', 'Order & Inventory Tracker', '订单与库存跟踪表'),
      loc('Nhập xuất tồn theo SKU, định mức an toàn và cảnh báo đặt hàng', 'SKU stock movement, safety threshold, and reorder alerts', 'SKU 进销存台账、安全库存线与补货提醒'),
      loc('Theo dõi tồn kho.xlsx', 'Inventory Tracker.xlsx', '库存跟踪表.xlsx'),
      loc('Tồn kho', 'Inventory', '库存台账'),
      '#0F4C5C',
      [
        [{ text: loc('Mã SKU', 'SKU', '编码'), tone: 'header' }, { text: loc('Tên hàng', 'Item', '物料'), tone: 'header' }, { text: loc('Tồn cuối', 'Stock', '库存'), align: 'right', tone: 'header' }, { text: loc('Trạng thái', 'Status', '状态'), align: 'center', tone: 'header' }],
        [{ text: 'SKU-01' }, { text: loc('Thùng carton', 'Carton Box', '外贸纸箱') }, { text: '620', align: 'right' }, { text: INV_STATUS.ok, align: 'center', tone: 'accent' }],
        [{ text: 'SKU-02' }, { text: loc('Màng bọc PE', 'PE Film', '缠绕膜') }, { text: '45', align: 'right' }, { text: INV_STATUS.reorder, align: 'center', tone: 'warn' }],
        [{ text: 'SKU-03' }, { text: loc('Tem nhiệt', 'Label Roll', '热敏标签') }, { text: '310', align: 'right' }, { text: INV_STATUS.ok, align: 'center', tone: 'accent' }],
        [{ text: 'SKU-04' }, { text: loc('Băng keo', 'Seal Tape', '安全胶带') }, { text: '70', align: 'right' }, { text: INV_STATUS.reorder, align: 'center', tone: 'warn' }],
        [{ text: loc('Tổng tồn kho', 'Total Stock', '库存合计'), tone: 'total', span: 2 }, { text: '1,485', align: 'right', tone: 'total' }, { text: '2', align: 'center', tone: 'warn' }],
      ],
    ),
    colWidths: [104, 256, 84, 104, 104, 104, 108, 128, 136],
    rowHeights: { 0: 36, 3: 30 },
    frozenRows: 4,
    merges: [[0, 0, 0, 8], [1, 0, 1, 8]],
    autoFilter: [3, 0, 9, 8],
    rangeStyles: makeColumnStyleRanges(3, 9, '#0F4C5C', [STYLE_GRID_CENTER, STYLE_GRID_TEXT, STYLE_GRID_CENTER, STYLE_GRID_INT, STYLE_GRID_INT, STYLE_GRID_INT, STYLE_GRID_INT, STYLE_GRID_INT, STYLE_GRID_CENTER]),
    cells: buildInventoryCells(),
    conditionalFormats: [
      {
        range: [4, 8, 9, 8],
        rule: {
          stopIfTrue: false,
          kind: 'formula',
          formula1: '=G5<=H5',
          style: { bold: true, fgColor: '#8C5E08', bgColor: '#F9F0DB' },
        },
      },
    ],
    initialSelection: [4, 4],
  };
}
