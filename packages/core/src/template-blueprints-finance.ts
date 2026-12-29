/**
 * Blank and Financial workbook template blueprints (`blank`, `billing-statement`,
 * `expense-report`, `loan-amortization`, `monthly-budget`).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  docBannerCells,
  kvPairCells,
  loc,
  makeColumnStyleRanges,
  makeDataTemplateSpec,
  makeTableHeaderStyle,
  matrixCells,
  previewMetricRow,
  rowCells,
  STYLE_GRID_CENTER,
  STYLE_GRID_INT,
  STYLE_GRID_MONEY,
  STYLE_GRID_PCT,
  STYLE_GRID_TEXT,
  STYLE_PARAM_DATE,
  STYLE_PARAM_INT,
  STYLE_PARAM_NUM,
  STYLE_PARAM_PCT,
  STYLE_TOTAL_LABEL,
  STYLE_TOTAL_MONEY,
  type CellScalarInput,
  type TemplateBlueprint,
  type TemplateCellSpec,
} from './template-shared.js';

export function buildBlankBlueprint(): TemplateBlueprint {
  const blankRow = [{ text: '' }, { text: '' }, { text: '' }] as const;
  return {
    spec: {
      id: 'blank',
      name: loc('Bảng tính trống', 'Blank workbook', '空白工作簿'),
      subtitle: loc(
        'Lưới chuẩn 1.000 × 26 sẵn sàng nhập liệu',
        'Clean 1,000 × 26 grid ready for input',
        '标准 1,000 × 26 空白网格',
      ),
      suggestedFileName: loc('Bảng tính 1.xlsx', 'Workbook 1.xlsx', '工作簿 1.xlsx'),
      sheetName: loc('Trang tính 1', 'Sheet1', '工作表1'),
      preview: {
        columns: ['A', 'B', 'C'],
        featuredBlankFrame: true,
        activeCell: [0, 0],
        rows: [blankRow, blankRow, blankRow, blankRow, blankRow, blankRow],
      },
    },
    colWidths: [],
    cells: [],
    initialSelection: [0, 0],
  };
}

export function buildBillingBlueprint(): TemplateBlueprint {
  const lineItems: readonly (readonly CellScalarInput[])[] = [
    [1, loc('Thuê bao nền tảng quản trị kho vận', 'Warehouse ERP platform subscription', '仓储管理平台订阅服务'), loc('Tháng', 'Month', '月'), 12, 1250, '=D8*E8'],
    [2, loc('Tích hợp chuẩn hóa dữ liệu chứng từ', 'Document data integration service', '单据数据标准化集成'), loc('Giờ', 'Hour', '工时'), 40, 180, '=D9*E9'],
    [3, loc('Đào tạo vận hành cho bộ phận kế toán', 'Accounting team operational training', '财务团队实操培训'), loc('Buổi', 'Session', '场'), 4, 450, '=D10*E10'],
    [4, loc('Bảo trì máy chủ đồng bộ mạng nội bộ', 'On-premise sync server maintenance', '局域网同步服务器维保'), loc('Gói', 'Package', '项'), 1, 1500, '=D11*E11'],
  ];
  return {
    spec: makeDataTemplateSpec(
      'billing-statement',
      loc('Bảng kê thanh toán', 'Billing Statement', '账单结算表'),
      loc('Chi tiết mặt hàng, thuế GTGT 10% và tổng công nợ', 'Itemized charges, 10% tax, and balance due', '明细项目、10% 税额与应付总额'),
      loc('Bảng kê thanh toán.xlsx', 'Billing Statement.xlsx', '账单结算表.xlsx'),
      loc('Bảng kê', 'Statement', '结算单'),
      '#1E3A5F',
      [
        [{ text: loc('BẢNG KÊ THANH TOÁN', 'BILLING STATEMENT', '账单结算表'), tone: 'title', span: 4 }],
        [{ text: 'INV-2026-0108', tone: 'muted', span: 2 }, { text: '2026-12-01', align: 'right', tone: 'muted', span: 2 }],
        [{ text: loc('Hạng mục', 'Item', '项目'), tone: 'header' }, { text: loc('SL', 'Qty', '数量'), align: 'right', tone: 'header' }, { text: loc('Đơn giá', 'Price', '单价'), align: 'right', tone: 'header' }, { text: loc('Thành tiền', 'Amount', '金额'), align: 'right', tone: 'header' }],
        [{ text: loc('Thuê bao ERP', 'ERP License', '平台订阅') }, { text: '12', align: 'right' }, { text: '1,250', align: 'right' }, { text: '15,000', align: 'right' }],
        [{ text: loc('Tích hợp kho', 'Integration', '数据集成') }, { text: '40', align: 'right' }, { text: '180', align: 'right' }, { text: '7,200', align: 'right' }],
        [{ text: loc('Tổng thanh toán', 'Total Due', '应付总额'), tone: 'total', span: 3 }, { text: '28,050', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [56, 264, 84, 96, 128, 144],
    rowHeights: { 0: 36, 6: 30 },
    merges: [[0, 0, 0, 5], [1, 0, 1, 5]],
    rangeStyles: makeColumnStyleRanges(6, 10, '#1E3A5F', [STYLE_GRID_CENTER, STYLE_GRID_TEXT, STYLE_GRID_CENTER, STYLE_GRID_INT, STYLE_GRID_MONEY, STYLE_GRID_MONEY]),
    cells: [
      ...docBannerCells(
        loc('BẢNG KÊ THANH TOÁN DỊCH VỤ', 'BILLING STATEMENT', '账单结算表'),
        loc('Công ty Giải pháp Số Đại Việt · Mã số chứng từ: INV-2026-0108', 'Dai Viet Digital Solutions · Statement No: INV-2026-0108', '大越数字方案有限公司 · 账单编号：INV-2026-0108'),
      ),
      ...kvPairCells(3, 0, loc('Khách hàng', 'Customer', '客户名称'), loc('Công ty Cổ phần Kho vận Minh Phát', 'Minh Phat Logistics Corp.', '明发物流股份有限公司'), STYLE_GRID_TEXT),
      ...kvPairCells(3, 4, loc('Ngày phát hành', 'Issue date', '开票日期'), '2026-12-01', STYLE_PARAM_DATE),
      ...kvPairCells(4, 0, loc('Điều khoản', 'Terms', '付款期限'), loc('Thanh toán trong 30 ngày', 'Net 30 days', '30 天内结算'), STYLE_GRID_TEXT),
      ...kvPairCells(4, 4, loc('Hạn thanh toán', 'Due date', '到期日'), '=EDATE(F4,1)', STYLE_PARAM_DATE),
      ...rowCells(6, 0, [loc('STT', 'No.', '序号'), loc('Nội dung hàng hóa / dịch vụ', 'Description', '项目明细'), loc('ĐVT', 'Unit', '单位'), loc('Số lượng', 'Qty', '数量'), loc('Đơn giá', 'Unit Price', '单价'), loc('Thành tiền', 'Amount', '金额')]),
      ...matrixCells(7, 0, lineItems),
      ...kvPairCells(11, 4, loc('Tạm tính', 'Subtotal', '小计'), '=SUM(F8:F11)', STYLE_PARAM_NUM),
      ...kvPairCells(12, 4, loc('Thuế GTGT (10%)', 'Tax (10%)', '增值税 (10%)'), '=F12*0.1', STYLE_PARAM_NUM),
      { row: 13, col: 4, value: loc('Tổng thanh toán', 'Total Due', '应付总额'), style: STYLE_TOTAL_LABEL },
      { row: 13, col: 5, value: '=F12+F13', formula: true, style: STYLE_TOTAL_MONEY },
    ],
    initialSelection: [7, 3],
  };
}

const EXPENSE_CATS = {
  travel: loc('Đi lại', 'Travel', '交通差旅'),
  lodging: loc('Lưu trú', 'Lodging', '住宿费'),
  client: loc('Tiếp khách', 'Meals & Client', '业务招待'),
  supplies: loc('Vật tư', 'Supplies', '办公物料'),
} as const;

function buildExpenseCells(): TemplateCellSpec[] {
  const entries: readonly (readonly CellScalarInput[])[] = [
    ['2026-12-02', EXPENSE_CATS.travel, loc('Vé máy bay khứ hồi công tác chi nhánh', 'Round-trip airfare for branch audit', '往返分公司差旅机票'), 'HD-261201', 1450],
    ['2026-12-03', EXPENSE_CATS.lodging, loc('Khách sạn lưu trú 2 đêm tại Đà Nẵng', 'Hotel stay (2 nights)', '出差住宿费（2晚）'), 'HD-261204', 2800],
    ['2026-12-04', EXPENSE_CATS.client, loc('Họp rà soát hợp đồng nhà phân phối', 'Distributor contract review meeting', '经销商合同评审餐费'), 'HD-261207', 920],
    ['2026-12-05', EXPENSE_CATS.travel, loc('Cước di chuyển sân bay và khu công nghiệp', 'Airport & industrial park ground transit', '机场及园区交通费'), 'HD-261210', 380],
    ['2026-12-06', EXPENSE_CATS.supplies, loc('In ấn hồ sơ nghiệm thu và tài liệu mẫu', 'Acceptance dossier printing & binders', '验收资料打印与装订'), 'HD-261215', 640],
  ];
  const categorySummary: readonly (readonly CellScalarInput[])[] = [
    [EXPENSE_CATS.travel, '=SUMIF($B$7:$B$11,G7,$E$7:$E$11)'],
    [EXPENSE_CATS.lodging, '=SUMIF($B$7:$B$11,G8,$E$7:$E$11)'],
    [EXPENSE_CATS.client, '=SUMIF($B$7:$B$11,G9,$E$7:$E$11)'],
    [EXPENSE_CATS.supplies, '=SUMIF($B$7:$B$11,G10,$E$7:$E$11)'],
  ];
  return [
    ...docBannerCells(
      loc('BÁO CÁO THANH TOÁN CHI PHÍ CÔNG TÁC', 'EXPENSE REIMBURSEMENT REPORT', '差旅与日常费用报销单'),
      loc('Bộ phận: Kinh doanh Miền Nam · Kỳ thanh toán: Tháng 12/2026', 'Department: Regional Sales · Period: Dec 2026', '部门：华南业务部 · 报销期间：2026年12月'),
    ),
    ...kvPairCells(3, 0, loc('Người đề nghị', 'Employee', '报销人'), loc('Nguyễn Hoàng Nam', 'Alex Nguyen', '阮黄南'), STYLE_GRID_TEXT),
    ...kvPairCells(3, 3, loc('Tạm ứng', 'Cash Advance', '预支金额'), 2000, STYLE_PARAM_NUM),
    ...rowCells(5, 0, [loc('Ngày', 'Date', '日期'), loc('Hạng mục', 'Category', '费用类别'), loc('Diễn giải nghiệp vụ', 'Description', '事由说明'), loc('Số chứng từ', 'Receipt #', '票据号'), loc('Số tiền', 'Amount', '金额')]),
    ...rowCells(5, 6, [loc('Tổng hợp nhóm', 'By Category', '类别汇总'), loc('Tổng nhóm', 'Subtotal', '小计')]),
    ...matrixCells(6, 0, entries),
    ...matrixCells(6, 6, categorySummary),
    ...kvPairCells(11, 3, loc('Tổng chi phí', 'Total Expenses', '费用合计'), '=SUM(E7:E11)', STYLE_PARAM_NUM),
    { row: 12, col: 3, value: loc('Thực thanh toán', 'Net Reimbursement', '应补报销额'), style: STYLE_TOTAL_LABEL },
    { row: 12, col: 4, value: '=E12-E4', formula: true, style: STYLE_TOTAL_MONEY },
  ];
}

export function buildExpenseBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'expense-report',
      loc('Báo cáo chi phí', 'Expense Report', '费用报销单'),
      loc('Nhật ký chứng từ và tổng hợp tự động theo hạng mục SUMIF', 'Expense log with automatic SUMIF category totals', '费用明细与按类别 SUMIF 自动汇总'),
      loc('Báo cáo chi phí.xlsx', 'Expense Report.xlsx', '费用报销单.xlsx'),
      loc('Chi phí', 'Expenses', '费用报销'),
      '#2B547E',
      [
        [{ text: loc('BÁO CÁO CHI PHÍ', 'EXPENSE REPORT', '费用报销单'), tone: 'title', span: 4 }],
        [{ text: loc('Ngày', 'Date', '日期'), tone: 'header' }, { text: loc('Hạng mục', 'Category', '类别'), tone: 'header' }, { text: loc('Chứng từ', 'Receipt', '票据'), tone: 'header' }, { text: loc('Số tiền', 'Amount', '金额'), align: 'right', tone: 'header' }],
        [{ text: '12/02' }, { text: EXPENSE_CATS.travel }, { text: 'HD-101' }, { text: '1,450', align: 'right' }],
        [{ text: '12/03' }, { text: EXPENSE_CATS.lodging }, { text: 'HD-104' }, { text: '2,800', align: 'right' }],
        [{ text: '12/06' }, { text: EXPENSE_CATS.supplies }, { text: 'HD-115' }, { text: '640', align: 'right' }],
        [{ text: loc('Thực thanh toán', 'Net Due', '应补报销'), tone: 'total', span: 3 }, { text: '4,190', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [108, 132, 256, 112, 132, 28, 144, 132],
    rowHeights: { 0: 36, 5: 30 },
    merges: [[0, 0, 0, 7], [1, 0, 1, 7]],
    rangeStyles: [
      ...makeColumnStyleRanges(5, 10, '#2B547E', [STYLE_PARAM_DATE, STYLE_GRID_TEXT, STYLE_GRID_TEXT, STYLE_GRID_TEXT, STYLE_GRID_MONEY]),
      { range: [5, 6, 5, 7], style: makeTableHeaderStyle('#334E68') },
      { range: [6, 6, 9, 6], style: STYLE_GRID_TEXT },
      { range: [6, 7, 9, 7], style: STYLE_GRID_MONEY },
    ],
    cells: buildExpenseCells(),
    initialSelection: [6, 4],
  };
}

const LOAN_MAX_PERIODS = 360;
const LOAN_FIRST_DATA_ROW_1 = 10;
const LOAN_LAST_DATA_ROW_1 = LOAN_FIRST_DATA_ROW_1 + LOAN_MAX_PERIODS - 1;
const LOAN_TOTAL_ROW_0 = 9 + LOAN_MAX_PERIODS;

function buildLoanCells(): TemplateCellSpec[] {
  const scheduleMatrix = Array.from({ length: LOAN_MAX_PERIODS }, (_, idx) => {
    const period = idx + 1;
    const er = LOAN_FIRST_DATA_ROW_1 + idx;
    const guard = `${period}<=$B$5`;
    return [
      `=IF(${guard},${period},"")`,
      `=IF(${guard},EDATE($B$6,${period}),"")`,
      period === 1 ? `=IF(${guard},$B$3,"")` : `=IF(${guard},G${er - 1},"")`,
      `=IF(${guard},PMT($B$4/12,$B$5,-$B$3),"")`,
      `=IF(${guard},PPMT($B$4/12,${period},$B$5,-$B$3),"")`,
      `=IF(${guard},IPMT($B$4/12,${period},$B$5,-$B$3),"")`,
      `=IF(${guard},MAX(0,ROUND(C${er}-E${er},6)),"")`,
    ] as const;
  });
  const dSpan = `D${LOAN_FIRST_DATA_ROW_1}:D${LOAN_LAST_DATA_ROW_1}`;
  const eSpan = `E${LOAN_FIRST_DATA_ROW_1}:E${LOAN_LAST_DATA_ROW_1}`;
  const fSpan = `F${LOAN_FIRST_DATA_ROW_1}:F${LOAN_LAST_DATA_ROW_1}`;
  const totalPrincipalRef = `E${LOAN_TOTAL_ROW_0 + 1}`;
  return [
    ...docBannerCells(
      loc('LỊCH TRẢ NỢ VAY ĐỊNH KỲ (DƯ NỢ GIẢM DẦN)', 'LOAN AMORTIZATION SCHEDULE', '等额本息贷款摊销进度表'),
      loc('Thay đổi tham số tại B3:B6 để cập nhật tự động toàn bộ dòng tiền', 'Edit loan parameters in B3:B6 to recalculate the full schedule', '修改 B3:B6 贷款参数即可自动重算全部期数'),
    ),
    ...kvPairCells(2, 0, loc('Khoản vay gốc', 'Loan Amount', '贷款本金'), 120000, STYLE_PARAM_NUM),
    ...kvPairCells(3, 0, loc('Lãi suất năm', 'Annual Rate', '年利率'), 0.09, STYLE_PARAM_PCT),
    ...kvPairCells(4, 0, loc('Kỳ hạn (tháng)', 'Term (months)', '期限（月）'), 12, STYLE_PARAM_INT),
    ...kvPairCells(5, 0, loc('Ngày giải ngân', 'Start Date', '起息日期'), '2026-01-15', STYLE_PARAM_DATE),
    ...kvPairCells(2, 4, loc('Trả hằng tháng', 'Monthly Payment', '每期还款额'), '=IF(B5>0,PMT(B4/12,B5,-B3),0)', STYLE_PARAM_NUM),
    ...kvPairCells(3, 4, loc('Tổng tiền lãi', 'Total Interest', '累计利息'), `=SUM(${fSpan})`, STYLE_PARAM_NUM),
    ...kvPairCells(4, 4, loc('Tổng gốc & lãi', 'Total Cost', '本息合计'), `=SUM(${dSpan})`, STYLE_PARAM_NUM),
    ...kvPairCells(5, 4, loc('Tổng tiền gốc', 'Total Principal', '累计本金'), `=SUM(${eSpan})`, STYLE_PARAM_NUM),
    { row: 6, col: 4, value: loc('Dư nợ cuối', 'Ending Balance', '期末结余'), style: STYLE_TOTAL_LABEL },
    { row: 6, col: 5, value: '=MAX(0,ROUND(B3-F6,6))', formula: true, style: STYLE_TOTAL_MONEY },
    ...rowCells(8, 0, [loc('Kỳ', 'Period', '期数'), loc('Ngày đến hạn', 'Payment Date', '还款日期'), loc('Dư nợ đầu kỳ', 'Beginning Bal.', '期初余额'), loc('Khoản trả kỳ', 'Payment', '本期还款'), loc('Tiền gốc', 'Principal', '偿还本金'), loc('Tiền lãi', 'Interest', '本期利息'), loc('Dư nợ cuối kỳ', 'Ending Bal.', '期末余额')]),
    ...matrixCells(9, 0, scheduleMatrix),
    { row: LOAN_TOTAL_ROW_0, col: 2, value: loc('Tổng cộng', 'Total', '合计'), style: STYLE_TOTAL_LABEL },
    ...rowCells(LOAN_TOTAL_ROW_0, 3, [`=SUM(${dSpan})`, `=SUM(${eSpan})`, `=SUM(${fSpan})`, `=MAX(0,ROUND($B$3-${totalPrincipalRef},6))`], STYLE_TOTAL_MONEY),
  ];
}

export function buildLoanBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'loan-amortization',
      loc('Lịch trả nợ vay', 'Loan Amortization', '贷款摊销进度表'),
      loc('Tính gốc, lãi và dư nợ từng kỳ bằng hàm PMT, PPMT, IPMT', 'Monthly principal, interest, and balance via PMT/PPMT/IPMT', '使用 PMT、PPMT、IPMT 计算每期本息与余额'),
      loc('Lịch trả nợ vay.xlsx', 'Loan Amortization.xlsx', '贷款摊销进度表.xlsx'),
      loc('Lịch trả nợ', 'Amortization', '摊销计划'),
      '#7C2D12',
      [
        [{ text: loc('LỊCH TRẢ NỢ VAY', 'LOAN AMORTIZATION', '贷款摊销进度'), tone: 'title', span: 4 }],
        [{ text: loc('Khoản vay', 'Principal', '贷款本金'), tone: 'muted', span: 2 }, { text: '120,000.00', align: 'right', span: 2 }],
        [{ text: loc('Kỳ', 'Per', '期'), tone: 'header' }, { text: loc('Trả kỳ', 'Pmt', '还款'), align: 'right', tone: 'header' }, { text: loc('Tiền lãi', 'Int', '利息'), align: 'right', tone: 'header' }, { text: loc('Dư nợ', 'Balance', '余额'), align: 'right', tone: 'header' }],
        [{ text: '1', align: 'center' }, { text: '10,494', align: 'right' }, { text: '900', align: 'right' }, { text: '110,406', align: 'right' }],
        [{ text: '2', align: 'center' }, { text: '10,494', align: 'right' }, { text: '828', align: 'right' }, { text: '100,740', align: 'right' }],
        [{ text: '12', align: 'center', tone: 'total' }, { text: '10,494', align: 'right', tone: 'total' }, { text: '78', align: 'right', tone: 'total' }, { text: '0.00', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [144, 120, 136, 136, 136, 128, 140],
    rowHeights: { 0: 36, 8: 30 },
    frozenRows: 9,
    merges: [[0, 0, 0, 6], [1, 0, 1, 6]],
    rangeStyles: makeColumnStyleRanges(8, LOAN_TOTAL_ROW_0 - 1, '#7C2D12', [STYLE_GRID_CENTER, STYLE_PARAM_DATE, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY]),
    cells: buildLoanCells(),
    initialSelection: [2, 1],
  };
}

function buildBudgetCells(): TemplateCellSpec[] {
  const grpIncome = loc('Thu nhập', 'Income', '收入');
  const grpExpense = loc('Chi phí', 'Expense', '支出');
  const baseRows = [
    [loc('Doanh thu bán hàng chính', 'Core product revenue', '主营业务收入'), grpIncome, 48000, 51200],
    [loc('Thu dịch vụ bảo trì & tư vấn', 'Maintenance & advisory income', '维保与咨询服务收入'), grpIncome, 7500, 7900],
    [loc('Mặt bằng, điện nước & hạ tầng', 'Rent, utilities & infrastructure', '场地租金与水电基础设施'), grpExpense, 14000, 14000],
    [loc('Chi phí nhân sự vận hành', 'Operations payroll', '运营人力成本'), grpExpense, 11500, 11200],
    [loc('Tiếp thị & phát triển khách hàng', 'Marketing & lead acquisition', '市场推广与获客'), grpExpense, 6500, 7450],
    [loc('Vận chuyển & giao nhận đơn hàng', 'Freight & order fulfillment', '物流配送费'), grpExpense, 2400, 2600],
    [loc('Phần mềm & văn phòng phẩm', 'Software licenses & supplies', '软件授权与办公耗材'), grpExpense, 1200, 1150],
  ] as const;
  const budgetMatrix = baseRows.map(([item, grp, planned, actual], idx) => {
    const er = 8 + idx;
    return [item, grp, planned, actual, `=D${er}-C${er}`, `=IF(C${er}=0,0,D${er}/C${er})`] as const;
  });
  return [
    ...docBannerCells(
      loc('KẾ HOẠCH NGÂN SÁCH THU CHI THÁNG', 'MONTHLY OPERATING BUDGET', '月度收支预算执行表'),
      loc('Khoản chi vượt dự kiến tự động tô cảnh báo ở cột Chênh lệch', 'Expense overruns highlight automatically in the Variance column', '超支项目将在“差异”列自动高亮预警'),
    ),
    ...kvPairCells(3, 0, loc('Tổng thu thực tế', 'Actual Income', '实际总收入'), '=SUMIF(B8:B14,B8,D8:D14)', STYLE_PARAM_NUM),
    ...kvPairCells(3, 2, loc('Tổng chi thực tế', 'Actual Expenses', '实际总支出'), '=SUMIF(B8:B14,B10,D8:D14)', STYLE_PARAM_NUM),
    ...kvPairCells(3, 4, loc('Tỷ lệ tiết kiệm', 'Savings Rate', '节余率'), '=IF(B4=0,0,(B4-D4)/B4)', STYLE_PARAM_PCT),
    { row: 4, col: 4, value: loc('Thặng dư ròng', 'Net Surplus', '净结余'), style: STYLE_TOTAL_LABEL },
    { row: 4, col: 5, value: '=B4-D4', formula: true, style: STYLE_TOTAL_MONEY },
    ...rowCells(6, 0, [loc('Khoản mục', 'Line Item', '预算科目'), loc('Phân nhóm', 'Type', '类别'), loc('Dự kiến', 'Planned', '预算额'), loc('Thực tế', 'Actual', '实际额'), loc('Chênh lệch', 'Variance', '差异'), loc('Tỷ lệ thực hiện', 'Utilization', '执行率')]),
    ...matrixCells(7, 0, budgetMatrix),
  ];
}

export function buildBudgetBlueprint(): TemplateBlueprint {
  return {
    spec: makeDataTemplateSpec(
      'monthly-budget',
      loc('Ngân sách thu chi tháng', 'Monthly Budget', '月度收支预算表'),
      loc('Đối chiếu dự kiến vs thực tế kèm cảnh báo vượt định mức', 'Planned vs actual cashflow with over-budget alerts', '预算与实际对比及超支条件格式预警'),
      loc('Ngân sách thu chi tháng.xlsx', 'Monthly Budget.xlsx', '月度收支预算表.xlsx'),
      loc('Ngân sách', 'Budget', '月度预算'),
      '#1F5E4B',
      [
        [{ text: loc('NGÂN SÁCH THÁNG', 'MONTHLY BUDGET', '月度收支预算'), tone: 'title', span: 4 }],
        [{ text: loc('Khoản mục', 'Item', '科目'), tone: 'header' }, { text: loc('Dự kiến', 'Plan', '预算'), align: 'right', tone: 'header' }, { text: loc('Thực tế', 'Actual', '实际'), align: 'right', tone: 'header' }, { text: loc('Lệch', 'Var', '差异'), align: 'right', tone: 'header' }],
        previewMetricRow(loc('Doanh thu chính', 'Core revenue', '主营收入'), '48,000', '51,200', '+3,200', 'accent'),
        previewMetricRow(loc('Vận hành & thuê', 'Rent & ops', '场地水电'), '14,000', '14,000', '0'),
        previewMetricRow(loc('Tiếp thị số', 'Marketing', '市场推广'), '6,500', '7,450', '+950', 'warn'),
        [{ text: loc('Thặng dư ròng', 'Net Surplus', '净结余'), tone: 'total', span: 3 }, { text: '22,700', align: 'right', tone: 'total' }],
      ],
    ),
    colWidths: [244, 112, 132, 132, 132, 120],
    rowHeights: { 0: 36, 6: 30 },
    merges: [[0, 0, 0, 5], [1, 0, 1, 5]],
    rangeStyles: makeColumnStyleRanges(6, 13, '#1F5E4B', [STYLE_GRID_TEXT, STYLE_GRID_CENTER, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_MONEY, STYLE_GRID_PCT]),
    cells: buildBudgetCells(),
    conditionalFormats: [
      {
        range: [9, 4, 13, 4],
        rule: {
          stopIfTrue: false,
          kind: 'cellValue',
          operator: 'greaterThan',
          formula1: '0',
          style: { bold: true, fgColor: '#BE3B3B', bgColor: '#FAE8E8' },
        },
      },
    ],
    initialSelection: [11, 3],
  };
}
