/**
 * @rspreadsheet/core — Complete 506 Excel 365 & Google Sheets Formula Catalog & Parameter Hint Parser
 *
 * Covers every built-in function implemented in `rspreadsheet-calc` (506 Excel 365 & Google Sheets
 * functions across Math, Matrix, Bitwise, Database, Engineering, Statistical, Regression, Logical,
 * Information, Lookup, Dynamic Array, Lambda, Text/Regex, Date & Time, and Financial/Bond domains)
 * with category, parameter syntax, and concise industrial trilingual copy (vi/en/zh).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { FunctionAutocompleteEntry, PluginRegistry } from '@rspreadsheet/plugin-sdk';
import type { SupportedLocaleId } from './clipboard.js';
import { getLoadedLocalePack } from './locales/loader.js';

export interface BuiltinFormulaDoc {
  readonly name: string;
  readonly category: string;
  readonly syntax: string;
  readonly summaryVi: string;
  readonly summaryEn: string;
  readonly summaryZh: string;
}

const CATEGORY_ZH: Readonly<Record<string, string>> = {
  Math: '数学与三角',
  Bitwise: '按位运算',
  Database: '数据库',
  Engineering: '工程',
  Statistical: '统计',
  Logical: '逻辑',
  Information: '信息',
  Lookup: '查找与引用',
  'Dynamic Array': '动态数组',
  Lambda: 'Lambda 与函数式',
  Text: '文本',
  'Date & Time': '日期与时间',
  Financial: '财务',
};

const CATEGORY_VI: Readonly<Record<string, string>> = {
  Math: 'Toán học',
  Bitwise: 'Phép toán bit',
  Database: 'Cơ sở dữ liệu',
  Engineering: 'Kỹ thuật',
  Statistical: 'Thống kê',
  Logical: 'Logic',
  Information: 'Thông tin',
  Lookup: 'Tra cứu',
  'Dynamic Array': 'Mảng động',
  Lambda: 'Lambda',
  Text: 'Văn bản',
  'Date & Time': 'Ngày giờ',
  Financial: 'Tài chính',
};

function selectFormulaSummary(fn: BuiltinFormulaDoc, localeId: SupportedLocaleId): string {
  const translated = getLoadedLocalePack(localeId)?.functions?.summaries[fn.name];
  if (translated) return translated;
  const lower = localeId.toLowerCase();
  if (lower.startsWith('zh')) return fn.summaryZh;
  if (lower.startsWith('vi')) return fn.summaryVi;
  return fn.summaryEn;
}

function selectFormulaCategory(category: string, localeId: SupportedLocaleId): string {
  const lower = localeId.toLowerCase();
  const names = lower.startsWith('zh') ? CATEGORY_ZH : lower.startsWith('vi') ? CATEGORY_VI : {};
  return getLoadedLocalePack(localeId)?.functions?.categories[category] ?? names[category] ?? category;
}

type CompactFnTuple = readonly [
  name: string,
  category: string,
  args: string,
  summaryVi: string,
  summaryEn: string,
  summaryZh: string,
];

const RAW_FUNCTIONS: readonly CompactFnTuple[] = [
  // --- Math & Trigonometry ---
  ['ABS', 'Math', 'number', 'Trả về giá trị tuyệt đối của số', 'Returns the absolute value of a number', '返回数字的绝对值'],
  ['ACOS', 'Math', 'number', 'Trả về arccosine của số theo radian', 'Returns the arccosine of a number in radians', '返回数字的反余弦值（弧度）'],
  ['ACOSH', 'Math', 'number', 'Trả về arccosine hypebol của số', 'Returns the inverse hyperbolic cosine of a number', '返回数字的反双曲余弦值'],
  ['ACOT', 'Math', 'number', 'Trả về arccotangent của số theo radian', 'Returns the arccotangent of a number in radians', '返回数字的反余切值（弧度）'],
  ['ACOTH', 'Math', 'number', 'Trả về arccotangent hypebol của số', 'Returns the hyperbolic arccotangent of a number', '返回数字的反双曲余切值'],
  ['AGGREGATE', 'Math', 'function_num, options, ref1, [ref2], ...', 'Tổng hợp dữ liệu có tùy chọn bỏ qua lỗi và dòng ẩn', 'Returns an aggregate in a list or database, optionally ignoring errors or hidden rows', '按选项汇总列表或数据库，可忽略错误值与隐藏行'],
  ['ARABIC', 'Math', 'text', 'Chuyển chữ số La Mã sang số Ả Rập', 'Converts a Roman numeral to an Arabic number', '将罗马数字转换为阿拉伯数字'],
  ['ASIN', 'Math', 'number', 'Trả về arcsine của số theo radian', 'Returns the arcsine of a number in radians', '返回数字的反正弦值（弧度）'],
  ['ASINH', 'Math', 'number', 'Trả về arcsine hypebol của số', 'Returns the inverse hyperbolic sine of a number', '返回数字的反双曲正弦值'],
  ['ATAN', 'Math', 'number', 'Trả về arctangent của số theo radian', 'Returns the arctangent of a number in radians', '返回数字的反正切值（弧度）'],
  ['ATAN2', 'Math', 'x_num, y_num', 'Trả về arctangent từ tọa độ x và y', 'Returns the arctangent from x- and y-coordinates', '根据 x、y 坐标返回反正切值'],
  ['ATANH', 'Math', 'number', 'Trả về arctangent hypebol của số', 'Returns the inverse hyperbolic tangent of a number', '返回数字的反双曲正切值'],
  ['BASE', 'Math', 'number, radix, [min_length]', 'Chuyển số sang chuỗi ở hệ cơ số chỉ định', 'Converts a number into a text representation with the given radix', '将数字转换为指定进制的文本表示'],
  ['BITAND', 'Bitwise', 'number1, number2', 'Phép toán AND theo từng bit của hai số', 'Returns a bitwise AND of two numbers', '返回两个数字的按位与（AND）'],
  ['BITLSHIFT', 'Bitwise', 'number, shift_amount', 'Dịch trái bit của số theo số vị trí chỉ định', 'Returns a number shifted left by shift_amount bits', '将数字按位左移指定位数'],
  ['BITOR', 'Bitwise', 'number1, number2', 'Phép toán OR theo từng bit của hai số', 'Returns a bitwise OR of two numbers', '返回两个数字的按位或（OR）'],
  ['BITRSHIFT', 'Bitwise', 'number, shift_amount', 'Dịch phải bit của số theo số vị trí chỉ định', 'Returns a number shifted right by shift_amount bits', '将数字按位右移指定位数'],
  ['BITXOR', 'Bitwise', 'number1, number2', 'Phép toán XOR theo từng bit của hai số', 'Returns a bitwise Exclusive OR of two numbers', '返回两个数字的按位异或（XOR）'],
  ['CEILING', 'Math', 'number, significance', 'Làm tròn lên tới bội số gần nhất của significance', 'Rounds a number up to the nearest multiple of significance', '将数字向上舍入为指定基数的最接近倍数'],
  ['CEILING.MATH', 'Math', 'number, [significance], [mode]', 'Làm tròn lên tới số nguyên hoặc bội số gần nhất', 'Rounds a number up to the nearest integer or multiple of significance', '将数字向上舍入为最接近的整数或指定基数的倍数'],
  ['CEILING.PRECISE', 'Math', 'number, [significance]', 'Làm tròn lên tới bội số gần nhất không phụ thuộc dấu', 'Rounds a number up to the nearest multiple regardless of sign', '不考虑符号，将数字向上舍入为指定基数的最接近倍数'],
  ['COMBIN', 'Math', 'number, number_chosen', 'Tính số tổ hợp cho số phần tử cho trước', 'Returns the number of combinations for a given number of items', '返回给定数量对象的组合数'],
  ['COMBINA', 'Math', 'number, number_chosen', 'Tính số tổ hợp có lặp cho số phần tử cho trước', 'Returns the number of combinations with repetitions', '返回包含重复项的组合数'],
  ['COS', 'Math', 'number', 'Trả về cosine của góc tính bằng radian', 'Returns the cosine of an angle in radians', '返回给定角度（弧度）的余弦值'],
  ['COSH', 'Math', 'number', 'Trả về cosine hypebol của số', 'Returns the hyperbolic cosine of a number', '返回数字的双曲余弦值'],
  ['COT', 'Math', 'number', 'Trả về cotangent của góc tính bằng radian', 'Returns the cotangent of an angle in radians', '返回给定角度（弧度）的余切值'],
  ['COTH', 'Math', 'number', 'Trả về cotangent hypebol của số', 'Returns the hyperbolic cotangent of a number', '返回数字的双曲余切值'],
  ['CSC', 'Math', 'number', 'Trả về cosecant của góc tính bằng radian', 'Returns the cosecant of an angle in radians', '返回给定角度（弧度）的余割值'],
  ['CSCH', 'Math', 'number', 'Trả về cosecant hypebol của số', 'Returns the hyperbolic cosecant of a number', '返回数字的双曲余割值'],
  ['DECIMAL', 'Math', 'text, radix', 'Chuyển biểu diễn số ở hệ cơ số bất kỳ sang hệ thập phân', 'Converts a text representation of a number in a given base into decimal', '将指定进制的文本数字转换为十进制数'],
  ['DEGREES', 'Math', 'angle', 'Đổi góc từ radian sang độ', 'Converts radians into degrees', '将弧度转换为角度'],
  ['EVEN', 'Math', 'number', 'Làm tròn số ra xa 0 tới số nguyên chẵn gần nhất', 'Rounds a number away from zero to the nearest even integer', '沿远离零的方向舍入为最接近的偶数'],
  ['EXP', 'Math', 'number', 'Tính e lũy thừa của số cho trước', 'Returns e raised to the power of a given number', '返回自然常数 e 的指定次幂'],
  ['FACT', 'Math', 'number', 'Tính giai thừa của số nguyên không âm', 'Returns the factorial of a number', '返回非负整数的阶乘'],
  ['FACTDOUBLE', 'Math', 'number', 'Tính giai thừa kép của số', 'Returns the double factorial of a number', '返回数字的双倍阶乘'],
  ['FLOOR', 'Math', 'number, significance', 'Làm tròn xuống về 0 tới bội số của significance', 'Rounds a number down toward zero to the nearest multiple', '沿趋近零的方向向下舍入为指定基数的倍数'],
  ['FLOOR.MATH', 'Math', 'number, [significance], [mode]', 'Làm tròn xuống tới số nguyên hoặc bội số gần nhất', 'Rounds a number down to the nearest integer or multiple of significance', '将数字向下舍入为最接近的整数或指定基数的倍数'],
  ['FLOOR.PRECISE', 'Math', 'number, [significance]', 'Làm tròn xuống tới bội số gần nhất không phụ thuộc dấu', 'Rounds a number down to the nearest multiple regardless of sign', '不考虑符号，将数字向下舍入为指定基数的最接近倍数'],
  ['GCD', 'Math', 'number1, [number2], ...', 'Tìm ước chung lớn nhất của các số nguyên', 'Returns the greatest common divisor', '返回多个整数的最大公约数'],
  ['INT', 'Math', 'number', 'Làm tròn số xuống số nguyên gần nhất', 'Rounds a number down to the nearest integer', '将数字向下舍入为最接近的整数'],
  ['LCM', 'Math', 'number1, [number2], ...', 'Tìm bội chung nhỏ nhất của các số nguyên', 'Returns the least common multiple', '返回多个整数的最小公倍数'],
  ['LN', 'Math', 'number', 'Tính logarit tự nhiên của số', 'Returns the natural logarithm of a number', '返回数字的自然对数'],
  ['LOG', 'Math', 'number, [base]', 'Tính logarit của số theo cơ số chỉ định', 'Returns the logarithm of a number to a specified base', '返回指定底数的对数'],
  ['LOG10', 'Math', 'number', 'Tính logarit cơ số 10 của số', 'Returns the base-10 logarithm of a number', '返回以 10 为底的对数'],
  ['MMULT', 'Math', 'array1, array2', 'Tính tích hai ma trận số', 'Returns the matrix product of two arrays', '返回两个数组的矩阵乘积'],
  ['MOD', 'Math', 'number, divisor', 'Trả về số dư của phép chia', 'Returns the remainder from division', '返回两数相除的余数'],
  ['MROUND', 'Math', 'number, multiple', 'Làm tròn số tới bội số gần nhất', 'Returns a number rounded to the desired multiple', '将数字舍入到指定基数的最接近倍数'],
  ['MULTINOMIAL', 'Math', 'number1, [number2], ...', 'Tính hệ số đa thức của tập số', 'Returns the multinomial of a set of numbers', '返回一组数字的多项式系数'],
  ['MUNIT', 'Math', 'dimension', 'Tạo ma trận đơn vị kích thước chỉ định', 'Returns the unit matrix for the specified dimension', '返回指定维度的单位矩阵'],
  ['ODD', 'Math', 'number', 'Làm tròn số ra xa 0 tới số nguyên lẻ gần nhất', 'Rounds a number away from zero to the nearest odd integer', '沿远离零的方向舍入为最接近的奇数'],
  ['PERCENTOF', 'Math', 'data_subset, data_all', 'Tính tỉ lệ phần trăm của tập con trên tổng thể', 'Calculates the percentage that a subset makes up of a total', '计算子集占总体的百分比'],
  ['PI', 'Math', '', 'Trả về hằng số toán học Pi (3,14159265358979)', 'Returns the mathematical constant Pi', '返回数学常数圆周率 π'],
  ['POWER', 'Math', 'number, power', 'Tính lũy thừa của một số', 'Returns the result of a number raised to a power', '返回数字的乘幂'],
  ['PRODUCT', 'Math', 'number1, [number2], ...', 'Tính tích các đối số', 'Multiplies its arguments', '计算所有参数的乘积'],
  ['QUOTIENT', 'Math', 'numerator, denominator', 'Trả về phần nguyên của phép chia', 'Returns the integer portion of a division', '返回两数相除的整数部分'],
  ['RADIANS', 'Math', 'angle', 'Đổi góc từ độ sang radian', 'Converts degrees to radians', '将角度转换为弧度'],
  ['RAND', 'Math', '', 'Trả về số ngẫu nhiên từ 0 đến dưới 1', 'Returns a random number between 0 and 1', '返回大于等于 0 且小于 1 的均匀分布随机数'],
  ['RANDARRAY', 'Dynamic Array', '[rows], [columns], [min], [max], [whole_number]', 'Sinh mảng số ngẫu nhiên hai chiều', 'Returns an array of random numbers', '生成指定行列数的随机数数组'],
  ['RANDBETWEEN', 'Math', 'bottom, top', 'Trả về số nguyên ngẫu nhiên trong khoảng [bottom, top]', 'Returns a random integer between the numbers you specify', '返回指定上下界之间的随机整数'],
  ['ROUND', 'Math', 'number, num_digits', 'Làm tròn số tới số chữ số thập phân chỉ định', 'Rounds a number to a specified number of digits', '按指定小数位数对数字进行四舍五入'],
  ['ROUNDDOWN', 'Math', 'number, num_digits', 'Làm tròn số xuống về phía 0', 'Rounds a number down, toward zero', '沿趋近零的方向向下舍入数字'],
  ['ROUNDUP', 'Math', 'number, num_digits', 'Làm tròn số lên ra xa phía 0', 'Rounds a number up, away from zero', '沿远离零的方向向上舍入数字'],
  ['SEC', 'Math', 'number', 'Trả về secant của góc tính bằng radian', 'Returns the secant of an angle in radians', '返回给定角度（弧度）的正割值'],
  ['SECH', 'Math', 'number', 'Trả về secant hypebol của góc', 'Returns the hyperbolic secant of an angle', '返回角度的双曲正割值'],
  ['SEQUENCE', 'Dynamic Array', 'rows, [columns], [start], [step]', 'Sinh mảng số tuần tự hai chiều', 'Generates a list of sequential numbers in an array', '在数组中生成等差数字序列'],
  ['SIGN', 'Math', 'number', 'Trả về dấu của số (1, 0 hoặc -1)', 'Returns the sign of a number', '返回数字的符号（1、0 或 -1）'],
  ['SIN', 'Math', 'number', 'Trả về sine của góc tính bằng radian', 'Returns the sine of the given angle in radians', '返回给定角度（弧度）的正弦值'],
  ['SINH', 'Math', 'number', 'Trả về sine hypebol của số', 'Returns the hyperbolic sine of a number', '返回数字的双曲正弦值'],
  ['SQRT', 'Math', 'number', 'Tính căn bậc hai số học của số không âm', 'Returns a positive square root', '返回非负数的算术平方根'],
  ['SQRTPI', 'Math', 'number', 'Tính căn bậc hai của (number × Pi)', 'Returns the square root of (number * Pi)', '返回 (number × π) 的平方根'],
  ['SUBTOTAL', 'Math', 'function_num, ref1, [ref2], ...', 'Tính tổng phụ theo mã hàm, bỏ qua các dòng tổng phụ khác', 'Returns a subtotal in a list or database', '按函数编号返回分类汇总，自动跳过嵌套分类汇总'],
  ['SUM', 'Math', 'number1, [number2], ...', 'Tính tổng các giá trị số trong vùng chọn', 'Adds all numbers in a range of cells', '计算单元格区域中所有数值的总和'],
  ['SUMIF', 'Math', 'range, criteria, [sum_range]', 'Tính tổng các ô thỏa mãn một điều kiện', 'Adds the cells specified by a given criteria', '对满足单个条件的单元格求和'],
  ['SUMIFS', 'Math', 'sum_range, criteria_range1, criteria1, ...', 'Tính tổng các ô thỏa mãn nhiều điều kiện', 'Adds cells specified by a given set of conditions', '对满足多个条件的单元格求和'],
  ['SUMPRODUCT', 'Math', 'array1, [array2], ...', 'Tính tổng các tích tương ứng giữa các mảng', 'Returns the sum of the products of corresponding array components', '返回多个数组对应元素乘积的总和'],
  ['SUMSQ', 'Math', 'number1, [number2], ...', 'Tính tổng bình phương các đối số', 'Returns the sum of the squares of the arguments', '返回所有参数的平方和'],
  ['TAN', 'Math', 'number', 'Trả về tangent của góc tính bằng radian', 'Returns the tangent of an angle in radians', '返回给定角度（弧度）的正切值'],
  ['TANH', 'Math', 'number', 'Trả về tangent hypebol của số', 'Returns the hyperbolic tangent of a number', '返回数字的双曲正切值'],
  ['TRUNC', 'Math', 'number, [num_digits]', 'Cắt phần thập phân của số tới chữ số chỉ định', 'Truncates a number to an integer or specified precision', '将数字截尾取整或截断至指定小数位'],

  // --- Statistical ---
  ['AVEDEV', 'Statistical', 'number1, [number2], ...', 'Tính trung bình độ lệch tuyệt đối so với trung bình', 'Returns the average of the absolute deviations of data points from their mean', '返回数据点与其平均值绝对偏差的平均值'],
  ['AVERAGE', 'Statistical', 'number1, [number2], ...', 'Tính trung bình cộng các giá trị số', 'Returns the arithmetic mean of numeric arguments', '返回数值参数的算术平均值'],
  ['AVERAGEA', 'Statistical', 'value1, [value2], ...', 'Tính trung bình bao gồm số, văn bản và giá trị logic', 'Returns the average of arguments including numbers, text, and logical values', '返回包含数值、文本与逻辑值的平均值'],
  ['AVERAGEIF', 'Statistical', 'range, criteria, [average_range]', 'Tính trung bình các ô thỏa mãn một điều kiện', 'Returns the average of all cells in a range that meet a given criteria', '返回区域中满足单个条件的单元格平均值'],
  ['AVERAGEIFS', 'Statistical', 'avg_range, criteria_range1, criteria1, ...', 'Tính trung bình các ô thỏa mãn nhiều điều kiện', 'Returns the average of cells meeting multiple criteria', '返回满足多个条件的单元格平均值'],
  ['CORREL', 'Statistical', 'array1, array2', 'Tính hệ số tương quan giữa hai tập dữ liệu', 'Returns the correlation coefficient between two data sets', '返回两个数据集之间的相关系数'],
  ['COUNT', 'Statistical', 'value1, [value2], ...', 'Đếm số ô chứa giá trị số', 'Counts the number of cells that contain numbers', '统计包含数值的单元格数量'],
  ['COUNTA', 'Statistical', 'value1, [value2], ...', 'Đếm số ô không trống', 'Counts the number of non-empty cells', '统计非空单元格数量'],
  ['COUNTBLANK', 'Statistical', 'range', 'Đếm số ô trống trong vùng chọn', 'Counts the number of blank cells within a range', '统计区域中的空白单元格数量'],
  ['COUNTIF', 'Statistical', 'range, criteria', 'Đếm số ô thỏa mãn một điều kiện', 'Counts the number of cells within a range that meet a criterion', '统计区域中满足单个条件的单元格数量'],
  ['COUNTIFS', 'Statistical', 'criteria_range1, criteria1, ...', 'Đếm số ô thỏa mãn nhiều điều kiện', 'Counts cells meeting multiple criteria', '统计满足多个条件的单元格数量'],
  ['COUNTUNIQUE', 'Statistical', 'value1, [value2], ...', 'Đếm số giá trị duy nhất trong các vùng dữ liệu', 'Counts the number of unique values in a list of values and ranges', '统计值与区域中唯一值的数量'],
  ['COUNTUNIQUEIFS', 'Statistical', 'count_range, criteria_range1, criteria1, ...', 'Đếm số giá trị duy nhất thỏa mãn nhiều điều kiện', 'Counts the number of unique values meeting multiple criteria', '统计满足多个条件的唯一值数量'],
  ['COVARIANCE.P', 'Statistical', 'array1, array2', 'Tính hiệp phương sai tổng thể của hai tập dữ liệu', 'Returns population covariance', '返回两个数据集的总体协方差'],
  ['COVARIANCE.S', 'Statistical', 'array1, array2', 'Tính hiệp phương sai mẫu của hai tập dữ liệu', 'Returns sample covariance', '返回两个数据集的样本协方差'],
  ['DEVSQ', 'Statistical', 'number1, [number2], ...', 'Tính tổng bình phương độ lệch so với trung bình', 'Returns the sum of squares of deviations', '返回各数据点与均值之差的平方和'],
  ['FORECAST', 'Statistical', 'x, known_y_s, known_x_s', 'Dự báo giá trị dọc theo xu hướng tuyến tính', 'Returns a value along a linear trend', '沿线性趋势预测值'],
  ['FORECAST.LINEAR', 'Statistical', 'x, known_y_s, known_x_s', 'Dự báo giá trị tương lai bằng hồi quy tuyến tính', 'Returns a future value based on existing values using linear regression', '使用线性回归根据现有值预测未来值'],
  ['FREQUENCY', 'Statistical', 'data_array, bins_array', 'Tính bảng phân bố tần suất dưới dạng mảng dọc', 'Calculates how often values occur within a range of values and returns a vertical array', '按区间统计频次分布并返回垂直数组'],
  ['GEOMEAN', 'Statistical', 'number1, [number2], ...', 'Tính trung bình nhân của các số dương', 'Returns the geometric mean', '返回正数集合的几何平均值'],
  ['HARMEAN', 'Statistical', 'number1, [number2], ...', 'Tính trung bình điều hòa của các số dương', 'Returns the harmonic mean', '返回正数集合的调和平均值'],
  ['INTERCEPT', 'Statistical', 'known_y_s, known_x_s', 'Tính tung độ gốc của đường hồi quy tuyến tính', 'Returns the intercept of the linear regression line', '返回线性回归直线的截距'],
  ['LARGE', 'Statistical', 'array, k', 'Trả về giá trị lớn thứ k trong tập dữ liệu', 'Returns the k-th largest value in a data set', '返回数据集中第 k 个最大值'],
  ['MAX', 'Statistical', 'number1, [number2], ...', 'Trả về giá trị lớn nhất', 'Returns the largest number in a set of values', '返回数值集合中的最大值'],
  ['MAXA', 'Statistical', 'value1, [value2], ...', 'Trả về giá trị lớn nhất bao gồm cả logic và văn bản', 'Returns the maximum value including numbers, text, and logical values', '返回包含数值、文本与逻辑值的最大值'],
  ['MAXIFS', 'Statistical', 'max_range, criteria_range1, criteria1, ...', 'Trả về giá trị lớn nhất thỏa mãn nhiều điều kiện', 'Returns the maximum value among cells specified by conditions', '返回满足多个条件的单元格最大值'],
  ['MEDIAN', 'Statistical', 'number1, [number2], ...', 'Trả về số trung vị của tập số', 'Returns the median of the given numbers', '返回给定数值集合的中位数'],
  ['MIN', 'Statistical', 'number1, [number2], ...', 'Trả về giá trị nhỏ nhất', 'Returns the smallest number in a set of values', '返回数值集合中的最小值'],
  ['MINA', 'Statistical', 'value1, [value2], ...', 'Trả về giá trị nhỏ nhất bao gồm cả logic và văn bản', 'Returns the smallest value including numbers, text, and logical values', '返回包含数值、文本与逻辑值的最小值'],
  ['MINIFS', 'Statistical', 'min_range, criteria_range1, criteria1, ...', 'Trả về giá trị nhỏ nhất thỏa mãn nhiều điều kiện', 'Returns the minimum value among cells specified by conditions', '返回满足多个条件的单元格最小值'],
  ['MODE', 'Statistical', 'number1, [number2], ...', 'Trả về giá trị xuất hiện nhiều nhất', 'Returns the most common value in a data set', '返回数据集中出现频率最高的众数'],
  ['MODE.MULT', 'Statistical', 'number1, [number2], ...', 'Trả về mảng dọc các giá trị xuất hiện nhiều nhất', 'Returns a vertical array of the most frequently occurring values', '返回出现频率最高的所有众数垂直数组'],
  ['MODE.SNGL', 'Statistical', 'number1, [number2], ...', 'Trả về một giá trị xuất hiện nhiều nhất trong tập dữ liệu', 'Returns the most frequently occurring value in an array or range', '返回数组或区域中出现频率最高的单个众数'],
  ['NORM.DIST', 'Statistical', 'x, mean, standard_dev, cumulative', 'Tính hàm phân phối chuẩn', 'Returns the normal cumulative distribution', '返回正态分布密度或累积分布函数值'],
  ['NORM.INV', 'Statistical', 'probability, mean, standard_dev', 'Tính nghịch đảo hàm phân phối chuẩn tích lũy', 'Returns the inverse of the normal cumulative distribution', '返回正态累积分布函数的反函数值'],
  ['NORM.S.DIST', 'Statistical', 'z, cumulative', 'Tính phân phối chuẩn hóa chuẩn tắc', 'Returns the standard normal distribution', '返回标准正态分布值'],
  ['NORM.S.INV', 'Statistical', 'probability', 'Tính nghịch đảo phân phối chuẩn tắc', 'Returns the inverse of the standard normal cumulative distribution', '返回标准正态累积分布函数的反函数值'],
  ['PERCENTILE', 'Statistical', 'array, k', 'Trả về phân vị thứ k của tập giá trị', 'Returns the k-th percentile of values in a range', '返回区域中数值的第 k 个百分位数'],
  ['PERCENTILE.EXC', 'Statistical', 'array, k', 'Trả về phân vị thứ k loại trừ 0 và 1', 'Returns the k-th percentile of values excluding 0 and 1', '返回区域中不包含 0 和 1 的第 k 个百分位数'],
  ['PERCENTILE.INC', 'Statistical', 'array, k', 'Trả về phân vị thứ k bao gồm 0 và 1', 'Returns the k-th percentile of values including 0 and 1', '返回区域中包含 0 和 1 的第 k 个百分位数'],
  ['PERMUT', 'Statistical', 'number, number_chosen', 'Tính số chỉnh hợp cho số phần tử chỉ định', 'Returns the number of permutations for a given number of objects', '返回给定数量对象的排列数'],
  ['PERMUTATIONA', 'Statistical', 'number, number_chosen', 'Tính số chỉnh hợp có lặp', 'Returns the number of permutations with repetitions', '返回包含重复项的排列数'],
  ['QUARTILE', 'Statistical', 'array, quart', 'Trả về tứ phân vị của tập dữ liệu', 'Returns the quartile of a data set', '返回数据集的四分位数'],
  ['QUARTILE.EXC', 'Statistical', 'array, quart', 'Trả về tứ phân vị dựa trên phân vị loại trừ', 'Returns the quartile of a data set based on exclusive percentiles', '返回基于排他百分位的四分位数'],
  ['QUARTILE.INC', 'Statistical', 'array, quart', 'Trả về tứ phân vị dựa trên phân vị bao gồm', 'Returns the quartile of a data set based on inclusive percentiles', '返回基于包含百分位的四分位数'],
  ['RANK', 'Statistical', 'number, ref, [order]', 'Trả về thứ hạng của số trong danh sách', 'Returns the rank of a number in a list of numbers', '返回数字在数值列表中的排位'],
  ['RANK.AVG', 'Statistical', 'number, ref, [order]', 'Trả về thứ hạng trung bình khi đồng hạng', 'Returns the rank of a number, averaging ties', '返回数字排位，并列时取平均排位'],
  ['RANK.EQ', 'Statistical', 'number, ref, [order]', 'Trả về thứ hạng cao nhất khi đồng hạng', 'Returns the rank of a number, giving top rank to ties', '返回数字排位，并列时取最高排位'],
  ['RSQ', 'Statistical', 'known_y_s, known_x_s', 'Tính bình phương hệ số tương quan Pearson (R²)', 'Returns the square of the Pearson product moment correlation coefficient', '返回皮尔逊积矩相关系数的平方（R²）'],
  ['SLOPE', 'Statistical', 'known_y_s, known_x_s', 'Tính hệ số góc của đường hồi quy tuyến tính', 'Returns the slope of the linear regression line', '返回线性回归直线的斜率'],
  ['SMALL', 'Statistical', 'array, k', 'Trả về giá trị nhỏ thứ k trong tập dữ liệu', 'Returns the k-th smallest value in a data set', '返回数据集中第 k 个最小值'],
  ['STDEV', 'Statistical', 'number1, [number2], ...', 'Ước lượng độ lệch chuẩn dựa trên mẫu', 'Estimates standard deviation based on a sample', '基于样本估算标准偏差'],
  ['STDEV.P', 'Statistical', 'number1, [number2], ...', 'Tính độ lệch chuẩn trên toàn bộ tổng thể', 'Calculates standard deviation based on the entire population', '基于整个总体计算标准偏差'],
  ['STDEV.S', 'Statistical', 'number1, [number2], ...', 'Ước lượng độ lệch chuẩn dựa trên mẫu', 'Estimates standard deviation based on a sample', '基于样本估算标准偏差'],
  ['STDEVP', 'Statistical', 'number1, [number2], ...', 'Tính độ lệch chuẩn tổng thể (tương thích cũ)', 'Calculates standard deviation based on the entire population', '基于整个总体计算标准偏差（兼容旧版）'],
  ['STEYX', 'Statistical', 'known_y_s, known_x_s', 'Tính sai số chuẩn của giá trị y dự báo', 'Returns the standard error of the predicted y-value for each x', '返回线性回归中预测 y 值的标准误差'],
  ['TRIMMEAN', 'Statistical', 'array, percent', 'Tính trung bình sau khi cắt bỏ tỷ lệ giá trị biên', 'Returns the mean of the interior of a data set', '剔除首尾指定比例极值后返回内部平均值'],
  ['VAR', 'Statistical', 'number1, [number2], ...', 'Ước lượng phương sai dựa trên mẫu', 'Estimates variance based on a sample', '基于样本估算方差'],
  ['VAR.P', 'Statistical', 'number1, [number2], ...', 'Tính phương sai dựa trên toàn bộ tổng thể', 'Calculates variance based on the entire population', '基于整个总体计算方差'],
  ['VAR.S', 'Statistical', 'number1, [number2], ...', 'Ước lượng phương sai dựa trên mẫu', 'Estimates variance based on a sample', '基于样本估算方差'],
  ['VARP', 'Statistical', 'number1, [number2], ...', 'Tính phương sai tổng thể (tương thích cũ)', 'Calculates variance based on the entire population', '基于整个总体计算方差（兼容旧版）'],

  // --- Logical & Information ---
  ['AND', 'Logical', 'logical1, [logical2], ...', 'Trả về TRUE khi tất cả đối số đều đúng', 'Returns TRUE if all of its arguments are TRUE', '所有参数均为真时返回 TRUE'],
  ['ERROR.TYPE', 'Information', 'error_val', 'Trả về mã số tương ứng với loại lỗi ô', 'Returns a number corresponding to an error type', '返回对应错误类型的数字代码'],
  ['FALSE', 'Logical', '', 'Trả về giá trị logic FALSE', 'Returns the logical value FALSE', '返回逻辑值 FALSE'],
  ['IF', 'Logical', 'logical_test, value_if_true, [value_if_false]', 'Kiểm tra điều kiện và trả về giá trị tương ứng', 'Checks a condition and returns one value if TRUE and another if FALSE', '判断条件并根据真假返回对应结果'],
  ['IFERROR', 'Logical', 'value, value_if_error', 'Trả về giá trị dự phòng khi biểu thức báo lỗi', 'Returns fallback value if expression evaluates to an error', '表达式出错时返回备用值，否则返回原结果'],
  ['IFNA', 'Logical', 'value, value_if_na', 'Trả về giá trị dự phòng khi biểu thức trả về #N/A', 'Returns fallback value if expression evaluates to #N/A', '表达式返回 #N/A 时返回备用值'],
  ['IFS', 'Logical', 'test1, value1, [test2, value2], ...', 'Kiểm tra tuần tự nhiều điều kiện và trả kết quả khớp đầu tiên', 'Checks multiple conditions and returns the first matching value', '按顺序判断多个条件并返回首个匹配结果'],
  ['ISBLANK', 'Information', 'value', 'Trả về TRUE nếu ô tham chiếu đang trống', 'Returns TRUE if the value is blank', '引用单元格为空白时返回 TRUE'],
  ['ISERR', 'Information', 'value', 'Trả về TRUE nếu là bất kỳ lỗi nào trừ #N/A', 'Returns TRUE if the value is any error value except #N/A', '值为除 #N/A 外的任意错误值时返回 TRUE'],
  ['ISERROR', 'Information', 'value', 'Trả về TRUE nếu giá trị là bất kỳ lỗi nào', 'Returns TRUE if the value is any error value', '值为任意错误值时返回 TRUE'],
  ['ISEVEN', 'Information', 'number', 'Trả về TRUE nếu số là số chẵn', 'Returns TRUE if the number is even', '数字为偶数时返回 TRUE'],
  ['ISFORMULA', 'Information', 'reference', 'Trả về TRUE nếu ô tham chiếu chứa công thức', 'Returns TRUE if there is a reference to a cell that contains a formula', '引用单元格包含公式时返回 TRUE'],
  ['ISLOGICAL', 'Information', 'value', 'Trả về TRUE nếu giá trị là kiểu logic TRUE/FALSE', 'Returns TRUE if the value is a logical value', '值为逻辑值 TRUE/FALSE 时返回 TRUE'],
  ['ISNA', 'Information', 'value', 'Trả về TRUE nếu giá trị là lỗi #N/A', 'Returns TRUE if the value is the #N/A error value', '值为错误 #N/A 时返回 TRUE'],
  ['ISNONTEXT', 'Information', 'value', 'Trả về TRUE nếu giá trị không phải văn bản', 'Returns TRUE if the value is not text', '值不是文本时返回 TRUE'],
  ['ISNUMBER', 'Information', 'value', 'Trả về TRUE nếu giá trị là số', 'Returns TRUE if the value is a number', '值为数字时返回 TRUE'],
  ['ISODD', 'Information', 'number', 'Trả về TRUE nếu số là số lẻ', 'Returns TRUE if the number is odd', '数字为奇数时返回 TRUE'],
  ['ISOMITTED', 'Information', 'argument', 'Kiểm tra tham số tùy chọn trong LAMBDA có bị bỏ trống không', 'Checks whether the value in a LAMBDA is missing', '检查 LAMBDA 中的可选参数是否缺失'],
  ['ISREF', 'Information', 'value', 'Trả về TRUE nếu đối số là tham chiếu ô hợp lệ', 'Returns TRUE if the value is a reference', '参数为有效单元格引用时返回 TRUE'],
  ['ISTEXT', 'Information', 'value', 'Trả về TRUE nếu giá trị là văn bản', 'Returns TRUE if the value is text', '值为文本时返回 TRUE'],
  ['N', 'Information', 'value', 'Chuyển đổi giá trị sang số', 'Returns a value converted to a number', '将值转换为数字'],
  ['NA', 'Information', '', 'Trả về giá trị lỗi #N/A', 'Returns the error value #N/A', '返回错误值 #N/A'],
  ['NOT', 'Logical', 'logical', 'Đảo ngược giá trị logic của đối số', 'Reverses the logic of its argument', '对参数的逻辑值取反'],
  ['OR', 'Logical', 'logical1, [logical2], ...', 'Trả về TRUE nếu có ít nhất một đối số đúng', 'Returns TRUE if any argument is TRUE', '任一参数为真时返回 TRUE'],
  ['SWITCH', 'Logical', 'expression, value1, result1, [default_or_value2, ...]', 'Đối chiếu biểu thức với danh sách giá trị và trả kết quả khớp', 'Evaluates an expression against a list of values and returns matching result', '将表达式与值列表依次匹配并返回对应结果'],
  ['TRUE', 'Logical', '', 'Trả về giá trị logic TRUE', 'Returns the logical value TRUE', '返回逻辑值 TRUE'],
  ['TYPE', 'Information', 'value', 'Trả về mã số biểu thị kiểu dữ liệu của giá trị', 'Returns a number indicating the data type of a value', '返回表示值数据类型的数字代码'],
  ['XOR', 'Logical', 'logical1, [logical2], ...', 'Trả về phép loại trừ logic Exclusive OR', 'Returns a logical Exclusive OR of all arguments', '返回所有参数的逻辑异或值'],

  // --- Lookup & Reference ---
  ['ADDRESS', 'Lookup', 'row_num, column_num, [abs_num], [a1], [sheet_text]', 'Tạo chuỗi địa chỉ ô từ số dòng và số cột', 'Returns a reference as text to a single cell in a worksheet', '根据行号和列号返回单元格地址文本'],
  ['ANCHORARRAY', 'Lookup', 'reference', 'Trả về toàn bộ vùng mảng tràn từ ô neo', 'Returns the entire dynamic spill array from an anchor cell', '从锚点单元格返回整个动态溢出数组区域'],
  ['AREAS', 'Lookup', 'reference', 'Trả về số vùng trong một tham chiếu', 'Returns the number of areas in a reference', '返回引用中包含的区域个数'],
  ['CHOOSE', 'Lookup', 'index_num, value1, [value2], ...', 'Chọn một giá trị từ danh sách theo chỉ số', 'Chooses a value from a list of values', '根据索引号从值列表中选择一项'],
  ['COLUMN', 'Lookup', '[reference]', 'Trả về số thứ tự cột của tham chiếu', 'Returns the column number of a reference', '返回引用的列号'],
  ['COLUMNS', 'Lookup', 'array', 'Trả về số cột trong mảng hoặc tham chiếu', 'Returns the number of columns in a reference', '返回数组或引用中的列数'],
  ['FORMULATEXT', 'Lookup', 'reference', 'Trả về chuỗi công thức của ô tham chiếu', 'Returns the formula at the given reference as text', '以文本形式返回引用单元格的公式'],
  ['HLOOKUP', 'Lookup', 'lookup_value, table_array, row_index_num, [range_lookup]', 'Dò tìm theo dòng đầu tiên của bảng', 'Looks in the top row of an array and returns the value of the indicated cell', '在表格首行查找并返回指定行对应单元格的值'],
  ['HYPERLINK', 'Lookup', 'link_location, [friendly_name]', 'Tạo siêu liên kết tới đường dẫn hoặc vị trí trong bảng tính', 'Creates a shortcut or jump that opens a link or workbook location', '创建指向网址或工作簿位置的超链接'],
  ['INDEX', 'Lookup', 'array, row_num, [column_num]', 'Lấy giá trị tại giao điểm dòng và cột', 'Returns a value at the intersection of row and column', '返回数组或区域中指定行、列交叉处的值'],
  ['INDIRECT', 'Lookup', 'ref_text, [a1]', 'Trả về tham chiếu xác định bởi chuỗi văn bản', 'Returns a reference indicated by a text value', '返回由文本字符串指定的单元格引用'],
  ['LOOKUP', 'Lookup', 'lookup_value, lookup_vector, [result_vector]', 'Tra cứu giá trị trong một dòng hoặc một cột', 'Looks up values in a vector or array', '在单行、单列或数组中查找值'],
  ['MATCH', 'Lookup', 'lookup_value, lookup_array, [match_type]', 'Tìm vị trí tương đối của giá trị trong dải ô', 'Returns the relative position of an item in a range', '返回指定值在区域中的相对位置'],
  ['OFFSET', 'Lookup', 'reference, rows, cols, [height], [width]', 'Trả về tham chiếu dịch chuyển từ một tham chiếu gốc', 'Returns a reference offset from a given reference', '以给定引用为基准返回按行列偏移后的引用'],
  ['ROW', 'Lookup', '[reference]', 'Trả về số thứ tự dòng của tham chiếu', 'Returns the row number of a reference', '返回引用的行号'],
  ['ROWS', 'Lookup', 'array', 'Trả về số dòng trong mảng hoặc tham chiếu', 'Returns the number of rows in a reference', '返回数组或引用中的行数'],
  ['SHEET', 'Information', '[value]', 'Trả về số thứ tự của trang tính được tham chiếu', 'Returns the sheet number of the referenced sheet', '返回所引用工作表的序号'],
  ['SHEETS', 'Information', '[reference]', 'Trả về tổng số trang tính trong tham chiếu hoặc bảng tính', 'Returns the number of sheets in a reference', '返回引用或工作簿中的工作表总数'],
  ['SINGLE', 'Lookup', 'value', 'Ép phép giao ngầm định lấy đúng một giá trị đơn', 'Performs implicit intersection to return a single value', '执行隐式交集以返回单个值'],
  ['TRANSPOSE', 'Lookup', 'array', 'Hoán vị dòng thành cột và cột thành dòng', 'Returns the transpose of an array', '将数组或区域进行行列转置'],
  ['VLOOKUP', 'Lookup', 'lookup_value, table_array, col_index_num, [range_lookup]', 'Dò tìm theo cột đầu tiên của bảng', 'Looks for a value in the leftmost column of a table', '在表格首列查找并返回同行指定列的值'],
  ['XLOOKUP', 'Lookup', 'lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]', 'Tra cứu hiện đại theo dòng/cột (hỗ trợ match_mode=3 regex)', 'Searches a range or array and returns corresponding item (supports match_mode=3 regex)', '按行或按列现代查找并返回对应项（支持 match_mode=3 正则匹配）'],
  ['XMATCH', 'Lookup', 'lookup_value, lookup_array, [match_mode], [search_mode]', 'Trả về vị trí tương đối trong mảng (hỗ trợ match_mode=3 regex)', 'Returns the relative position of an item in an array (supports match_mode=3 regex)', '返回项在数组中的相对位置（支持 match_mode=3 正则匹配）'],

  // --- Dynamic Array & Google Sheets Array Extensions ---
  ['ARRAYFORMULA', 'Dynamic Array', 'array_formula', 'Cho phép hiển thị kết quả mảng từ công thức thông thường', 'Enables display of values returned from an array formula into multiple rows and columns', '将数组公式的计算结果展开输出到多行多列'],
  ['CHOOSECOLS', 'Dynamic Array', 'array, col_num1, [col_num2], ...', 'Trích các cột chỉ định từ một mảng', 'Returns the specified columns from an array', '从数组中提取指定的列'],
  ['CHOOSEROWS', 'Dynamic Array', 'array, row_num1, [row_num2], ...', 'Trích các dòng chỉ định từ một mảng', 'Returns the specified rows from an array', '从数组中提取指定的行'],
  ['DROP', 'Dynamic Array', 'array, rows, [columns]', 'Loại bỏ số dòng hoặc cột ở đầu hoặc cuối mảng', 'Excludes a specified number of rows or columns from the start or end of an array', '从数组开头或末尾删除指定数量的行或列'],
  ['EXPAND', 'Dynamic Array', 'array, rows, [columns], [pad_with]', 'Mở rộng mảng tới kích thước dòng và cột chỉ định', 'Expands or pads an array to specified row and column dimensions', '将数组扩展或填充至指定的行数和列数'],
  ['FILTER', 'Dynamic Array', 'array, include, [if_empty]', 'Lọc mảng động theo điều kiện logic', 'Filters a range of data based on criteria you define', '根据自定义逻辑条件动态筛选数据区域'],
  ['FLATTEN', 'Dynamic Array', 'range1, [range2], ...', 'Trải phẳng toàn bộ giá trị từ một hoặc nhiều vùng thành một cột', 'Flattens all values from one or more ranges into a single column', '将一个或多个区域的所有值展平为单列'],
  ['GROUPBY', 'Dynamic Array', 'row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array]', 'Nhóm và tổng hợp dữ liệu theo dòng bằng một công thức', 'Groups and aggregates rows using a summary function', '使用汇总函数按行字段分组并聚合数据'],
  ['HSTACK', 'Dynamic Array', 'array1, [array2], ...', 'Ghép nối nhiều mảng theo chiều ngang', 'Appends arrays horizontally and in sequence to return a larger array', '按顺序横向拼接多个数组'],
  ['PIVOTBY', 'Dynamic Array', 'row_fields, col_fields, values, function, [field_headers], ...', 'Tổng hợp chéo hai chiều theo dòng và cột', 'Groups and aggregates data across row and column axes', '按行轴与列轴双向分组并透视汇总数据'],
  ['SORT', 'Dynamic Array', 'array, [sort_index], [sort_order], [by_col]', 'Sắp xếp nội dung vùng hoặc mảng động', 'Sorts the contents of a range or array', '对区域或动态数组的内容进行排序'],
  ['SORTBY', 'Dynamic Array', 'array, by_array1, [sort_order1], ...', 'Sắp xếp mảng dựa theo giá trị của một hoặc nhiều mảng khác', 'Sorts the contents of a range or array based on corresponding arrays', '根据一个或多个对应数组的值对区域进行排序'],
  ['SORTN', 'Dynamic Array', 'range, [n], [display_ties_mode], [sort_column1], [is_ascending1], ...', 'Trả về n mục đầu tiên của tập dữ liệu sau khi sắp xếp', 'Returns the first n items in a data set after performing a sort', '排序后返回数据集中的前 n 项'],
  ['TAKE', 'Dynamic Array', 'array, rows, [columns]', 'Lấy số dòng hoặc cột liên tiếp từ đầu hoặc cuối mảng', 'Returns a specified number of contiguous rows or columns from an array', '从数组开头或末尾提取指定数量的连续行或列'],
  ['TOCOL', 'Dynamic Array', 'array, [ignore], [scan_by_column]', 'Chuyển mảng nhiều chiều thành một cột duy nhất', 'Returns the array in a single column', '将二维数组转换为单列'],
  ['TOROW', 'Dynamic Array', 'array, [ignore], [scan_by_column]', 'Chuyển mảng nhiều chiều thành một dòng duy nhất', 'Returns the array in a single row', '将二维数组转换为单行'],
  ['TRIMRANGE', 'Dynamic Array', 'range, [trim_rows], [trim_cols]', 'Loại bỏ các dòng và cột trống ở mép ngoài của vùng dữ liệu', 'Excludes empty rows and columns from the outer edges of a range', '移除区域外缘的空白行与空白列'],
  ['UNIQUE', 'Dynamic Array', 'array, [by_col], [exactly_once]', 'Trích danh sách các giá trị duy nhất', 'Returns a list of unique values in a list or range', '提取列表或区域中的唯一值'],
  ['VSTACK', 'Dynamic Array', 'array1, [array2], ...', 'Ghép nối nhiều mảng theo chiều dọc', 'Appends arrays vertically and in sequence to return a larger array', '按顺序纵向拼接多个数组'],
  ['WRAPCOLS', 'Dynamic Array', 'vector, wrap_count, [pad_with]', 'Ngắt một dòng hoặc cột thành nhiều cột theo số phần tử chỉ định', 'Wraps the provided row or column of values by columns after a specified number of elements', '按指定元素个数将单行或单列折行拆分为多列'],
  ['WRAPROWS', 'Dynamic Array', 'vector, wrap_count, [pad_with]', 'Ngắt một dòng hoặc cột thành nhiều dòng theo số phần tử chỉ định', 'Wraps the provided row or column of values by rows after a specified number of elements', '按指定元素个数将单行或单列折行拆分为多行'],

  // --- Lambda & Functional ---
  ['BYCOL', 'Lambda', 'array, lambda', 'Áp dụng hàm LAMBDA cho từng cột và trả về mảng kết quả', 'Applies a LAMBDA to each column and returns an array of the results', '对每一列应用 LAMBDA 函数并返回结果数组'],
  ['BYROW', 'Lambda', 'array, lambda', 'Áp dụng hàm LAMBDA cho từng dòng và trả về mảng kết quả', 'Applies a LAMBDA to each row and returns an array of the results', '对每一行应用 LAMBDA 函数并返回结果数组'],
  ['LAMBDA', 'Lambda', '[parameter1, ...], calculation', 'Tạo hàm tùy chỉnh tái sử dụng trong công thức', 'Creates a custom, reusable function value', '创建可在公式中复用的自定义函数'],
  ['LET', 'Lambda', 'name1, name_value1, calculation_or_name2, ...', 'Đặt tên biến trung gian để tái sử dụng trong công thức', 'Assigns names to calculation results inside a formula', '为公式中的中间计算结果命名并复用'],
  ['MAKEARRAY', 'Lambda', 'rows, cols, lambda', 'Tạo mảng kích thước rows × cols bằng cách gọi LAMBDA', 'Returns a calculated array of a specified row and column size by applying a LAMBDA', '调用 LAMBDA 生成指定行列大小的数组'],
  ['MAP', 'Lambda', 'array1, [array2, ...], lambda', 'Biến đổi từng phần tử trong mảng qua hàm LAMBDA', 'Returns an array formed by mapping each value in the array(s) via a LAMBDA', '通过 LAMBDA 映射转换数组中的每个元素'],
  ['REDUCE', 'Lambda', '[initial_value], array, lambda', 'Thu gọn mảng về một giá trị tích lũy qua hàm LAMBDA', 'Reduces an array to an accumulated value by applying a LAMBDA', '使用 LAMBDA 将数组归约为单个累计值'],
  ['SCAN', 'Lambda', '[initial_value], array, lambda', 'Quét mảng và trả về chuỗi giá trị tích lũy trung gian', 'Scans an array by applying a LAMBDA and returns each intermediate value', '使用 LAMBDA 扫描数组并返回每步累计中间值'],

  // --- Text & Regex ---
  ['ARRAYTOTEXT', 'Text', 'array, [format]', 'Chuyển mảng giá trị thành chuỗi văn bản', 'Returns an array of text values from any specified range', '将区域或数组的值转换为文本字符串'],
  ['CHAR', 'Text', 'number', 'Trả về ký tự tương ứng với mã số', 'Returns the character specified by the code number', '返回指定字符代码对应的字符'],
  ['CLEAN', 'Text', 'text', 'Loại bỏ các ký tự điều khiển không in được khỏi văn bản', 'Removes all nonprintable characters from text', '删除文本中所有不可打印字符'],
  ['CODE', 'Text', 'text', 'Trả về mã số của ký tự đầu tiên trong chuỗi', 'Returns a numeric code for the first character in a text string', '返回文本字符串首字符的数字代码'],
  ['CONCAT', 'Text', 'text1, [text2], ...', 'Ghép nối các chuỗi văn bản từ nhiều vùng hoặc chuỗi', 'Combines the text from multiple ranges or strings', '合并多个区域或字符串中的文本'],
  ['CONCATENATE', 'Text', 'text1, [text2], ...', 'Ghép nối nhiều chuỗi văn bản thành một chuỗi', 'Joins several text items into one text item', '将多个文本项连接为一个字符串'],
  ['DOLLAR', 'Text', 'number, [decimals]', 'Định dạng số thành chuỗi tiền tệ', 'Converts a number to text using currency format', '按货币格式将数字转换为文本'],
  ['EXACT', 'Text', 'text1, text2', 'So sánh chính xác hai chuỗi có phân biệt chữ hoa/thường', 'Checks to see if two text values are identical', '严格比较两个文本值是否完全相同（区分大小写）'],
  ['FIND', 'Text', 'find_text, within_text, [start_num]', 'Tìm vị trí chuỗi con (phân biệt chữ hoa/thường)', 'Finds one text value within another (case-sensitive)', '查找子串在文本中的起始位置（区分大小写）'],
  ['FIXED', 'Text', 'number, [decimals], [no_commas]', 'Định dạng số thành chuỗi với số chữ số thập phân cố định', 'Formats a number as text with a fixed number of decimals', '按固定小数位数将数字格式化为文本'],
  ['JOIN', 'Text', 'delimiter, value_or_array1, [value_or_array2], ...', 'Nối các phần tử của mảng bằng ký tự phân cách', 'Concatenates the elements of one or more arrays using a specified delimiter', '使用指定分隔符连接一个或多个数组元素'],
  ['LEFT', 'Text', 'text, [num_chars]', 'Trích các ký tự đầu tiên tính từ bên trái chuỗi', 'Returns the leftmost characters from a text value', '从文本左侧提取指定数量的字符'],
  ['LEFTB', 'Text', 'text, [num_bytes]', 'Trích các ký tự đầu tiên theo số byte tính từ bên trái', 'Returns the leftmost characters based on byte count', '按字节数从文本左侧提取字符'],
  ['LEN', 'Text', 'text', 'Trả về số ký tự trong chuỗi văn bản', 'Returns the number of characters in a text string', '返回文本字符串的字符数'],
  ['LENB', 'Text', 'text', 'Trả về số byte dùng để biểu diễn chuỗi văn bản', 'Returns the number of bytes used to represent the characters in a text string', '返回文本字符串占用的字节数'],
  ['LOWER', 'Text', 'text', 'Chuyển văn bản sang chữ thường', 'Converts text to lowercase', '将文本转换为小写字母'],
  ['MID', 'Text', 'text, start_num, num_chars', 'Trích chuỗi con từ vị trí chỉ định trong văn bản', 'Returns a specific number of characters from a text string starting at start_num', '从文本指定位置起提取指定长度的子串'],
  ['MIDB', 'Text', 'text, start_num, num_bytes', 'Trích chuỗi con theo vị trí và số byte', 'Returns characters from a text string based on byte position and count', '按字节位置和字节数从文本中提取子串'],
  ['NUMBERVALUE', 'Text', 'text, [decimal_separator], [group_separator]', 'Chuyển văn bản thành số không phụ thuộc vùng ngôn ngữ', 'Converts text to number in a locale-independent manner', '按指定分隔符将文本转换为数字（与区域无关）'],
  ['PROPER', 'Text', 'text', 'Viết hoa chữ cái đầu mỗi từ trong văn bản', 'Capitalizes the first letter in each word of a text value', '将文本中每个单词的首字母转为大写'],
  ['REGEXEXTRACT', 'Text', 'text, pattern, [return_mode], [case_sensitivity]', 'Trích xuất chuỗi khớp biểu thức chính quy', 'Extracts strings within text that match a regex pattern', '提取文本中匹配正则表达式的子串'],
  ['REGEXMATCH', 'Text', 'text, regular_expression', 'Kiểm tra văn bản có khớp biểu thức chính quy không', 'Whether a piece of text matches a regular expression', '判断文本是否匹配指定正则表达式'],
  ['REGEXREPLACE', 'Text', 'text, pattern, replacement, [occurrence], [case_sensitivity]', 'Thay thế chuỗi khớp biểu thức chính quy', 'Replaces strings within text that match a regex pattern', '替换文本中匹配正则表达式的子串'],
  ['REGEXTEST', 'Text', 'text, pattern, [case_sensitivity]', 'Kiểm tra chuỗi khớp biểu thức chính quy', 'Tests whether any part of text matches a regex pattern', '测试文本的任意部分是否匹配正则表达式'],
  ['REPLACE', 'Text', 'old_text, start_num, num_chars, new_text', 'Thay thế một phần văn bản theo vị trí và độ dài', 'Replaces characters within text', '按起始位置和长度替换文本中的字符'],
  ['REPT', 'Text', 'text, number_times', 'Lặp lại chuỗi văn bản theo số lần chỉ định', 'Repeats text a given number of times', '按指定次数重复文本字符串'],
  ['RIGHT', 'Text', 'text, [num_chars]', 'Trích các ký tự cuối cùng tính từ bên phải chuỗi', 'Returns the rightmost characters from a text value', '从文本右侧提取指定数量的字符'],
  ['RIGHTB', 'Text', 'text, [num_bytes]', 'Trích các ký tự cuối cùng theo số byte tính từ bên phải', 'Returns the rightmost characters based on byte count', '按字节数从文本右侧提取字符'],
  ['SEARCH', 'Text', 'find_text, within_text, [start_num]', 'Tìm vị trí chuỗi con (không phân biệt hoa/thường, hỗ trợ ký tự đại diện)', 'Finds one text value within another (case-insensitive, supports wildcards)', '查找子串位置（不区分大小写，支持通配符）'],
  ['SPLIT', 'Text', 'text, delimiter, [split_by_each], [remove_empty_text]', 'Tách văn bản quanh ký tự hoặc chuỗi phân cách thành nhiều cột', 'Divides text around a specified character or string into separate cells', '按指定分隔符将文本拆分为多个单元格'],
  ['SUBSTITUTE', 'Text', 'text, old_text, new_text, [instance_num]', 'Thay thế văn bản cũ bằng văn bản mới trong chuỗi', 'Substitutes new text for old text in a text string', '将文本字符串中的旧文本替换为新文本'],
  ['T', 'Text', 'value', 'Trả về chuỗi nếu đối số là văn bản, ngược lại trả về rỗng', 'Converts its arguments to text', '参数为文本时返回文本本身，否则返回空文本'],
  ['TEXT', 'Text', 'value, format_text', 'Định dạng giá trị số/ngày thành văn bản theo mã định dạng', 'Formats a number and converts it to text', '按指定格式代码将数值或日期格式化为文本'],
  ['TEXTAFTER', 'Text', 'text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]', 'Trích phần văn bản đứng sau dấu phân cách', 'Returns text that occurs after a given character or string', '提取指定分隔符之后的文本'],
  ['TEXTBEFORE', 'Text', 'text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]', 'Trích phần văn bản đứng trước dấu phân cách', 'Returns text that occurs before a given character or string', '提取指定分隔符之前的文本'],
  ['TEXTJOIN', 'Text', 'delimiter, ignore_empty, text1, [text2], ...', 'Nối nhiều vùng văn bản kèm dấu phân cách và tùy chọn bỏ ô trống', 'Combines the text from multiple ranges with a delimiter', '用指定分隔符连接多个文本区域，可选忽略空单元格'],
  ['TEXTSPLIT', 'Text', 'text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with]', 'Tách chuỗi thành mảng ô theo dấu phân cách cột và dòng', 'Splits text strings by using column and row delimiters', '按列和行分隔符将文本拆分为单元格数组'],
  ['TRIM', 'Text', 'text', 'Loại bỏ khoảng trắng thừa đầu/cuối và thu gọn khoảng trắng giữa các từ', 'Removes extra spaces from text', '清除文本首尾空格并合并单词间多余空格'],
  ['UNICHAR', 'Text', 'number', 'Trả về ký tự Unicode tương ứng với mã điểm', 'Returns the Unicode character referenced by the given numeric value', '返回指定数值对应的 Unicode 字符'],
  ['UNICODE', 'Text', 'text', 'Trả về mã điểm Unicode của ký tự đầu tiên trong chuỗi', 'Returns the Unicode code point corresponding to the first character', '返回文本首字符的 Unicode 码点'],
  ['UPPER', 'Text', 'text', 'Chuyển văn bản sang CHỮ HOA', 'Converts text to uppercase', '将文本转换为大写字母'],
  ['VALUE', 'Text', 'text', 'Chuyển chuỗi văn bản biểu diễn số thành giá trị số', 'Converts a text argument to a number', '将表示数字的文本转换为数值'],
  ['VALUETOTEXT', 'Text', 'value, [format]', 'Chuyển bất kỳ giá trị nào thành chuỗi văn bản', 'Returns text from any specified value', '将任意指定值转换为文本字符串'],

  // --- Date & Time ---
  ['DATE', 'Date & Time', 'year, month, day', 'Tạo số serial ngày hợp lệ từ năm, tháng, ngày', 'Returns the serial number of a particular date', '根据年、月、日返回对应日期的序列号'],
  ['DATEDIF', 'Date & Time', 'start_date, end_date, unit', 'Tính khoảng cách giữa hai ngày theo năm, tháng hoặc ngày', 'Calculates the number of days, months, or years between two dates', '计算两个日期之间相隔的年数、月数或天数'],
  ['DATEVALUE', 'Date & Time', 'date_text', 'Chuyển chuỗi ngày văn bản thành số serial ngày', 'Converts a date in the form of text to a serial number', '将文本格式的日期转换为日期序列号'],
  ['DAY', 'Date & Time', 'serial_number', 'Trả về ngày trong tháng (1–31)', 'Converts a serial number to a day of the month', '返回日期序列号对应的月中日期（1–31）'],
  ['DAYS', 'Date & Time', 'end_date, start_date', 'Tính số ngày giữa hai mốc ngày', 'Returns the number of days between two dates', '返回两个日期之间的天数差'],
  ['DAYS360', 'Date & Time', 'start_date, end_date, [method]', 'Tính số ngày giữa hai mốc dựa trên năm kế toán 360 ngày', 'Calculates the number of days between two dates based on a 360-day year', '按一年 360 天会计基准计算两日期间天数'],
  ['EDATE', 'Date & Time', 'start_date, months', 'Trả về ngày dịch chuyển theo số tháng chỉ định', 'Returns the serial number of the date indicated number of months before or after', '返回起始日期前后偏移指定月数的日期序列号'],
  ['EOMONTH', 'Date & Time', 'start_date, months', 'Trả về ngày cuối cùng của tháng sau số tháng chỉ định', 'Returns the serial number of the last day of the month before or after specified months', '返回偏移指定月数后该月最后一天的日期序列号'],
  ['HOUR', 'Date & Time', 'serial_number', 'Trả về giờ (0–23) từ giá trị thời gian', 'Converts a serial number to an hour', '返回时间序列号对应的小时（0–23）'],
  ['ISOWEEKNUM', 'Date & Time', 'date', 'Trả về số tuần theo chuẩn ISO của năm', 'Returns the ISO week number of the year for a given date', '返回指定日期在全年中的 ISO 周数'],
  ['MINUTE', 'Date & Time', 'serial_number', 'Trả về phút (0–59) từ giá trị thời gian', 'Converts a serial number to a minute', '返回时间序列号对应的分钟（0–59）'],
  ['MONTH', 'Date & Time', 'serial_number', 'Trả về tháng (1–12) từ số serial ngày', 'Converts a serial number to a month', '返回日期序列号对应的月份（1–12）'],
  ['NETWORKDAYS', 'Date & Time', 'start_date, end_date, [holidays]', 'Tính số ngày làm việc giữa hai mốc ngày', 'Returns the number of whole workdays between two dates', '返回两个日期之间的完整工作日数'],
  ['NETWORKDAYS.INTL', 'Date & Time', 'start_date, end_date, [weekend], [holidays]', 'Tính số ngày làm việc với ngày cuối tuần tùy chỉnh', 'Returns the number of whole workdays between two dates with custom weekend parameters', '按自定义周末规则返回两个日期间的工作日数'],
  ['NOW', 'Date & Time', '', 'Trả về ngày và giờ hiện tại của hệ thống', 'Returns the serial number of the current date and time', '返回系统当前的日期和时间序列号'],
  ['SECOND', 'Date & Time', 'serial_number', 'Trả về giây (0–59) từ giá trị thời gian', 'Converts a serial number to a second', '返回时间序列号对应的秒数（0–59）'],
  ['TIME', 'Date & Time', 'hour, minute, second', 'Tạo số serial thời gian từ giờ, phút, giây', 'Returns the serial number of a particular time', '根据时、分、秒返回时间序列号'],
  ['TIMEVALUE', 'Date & Time', 'time_text', 'Chuyển chuỗi giờ văn bản thành số serial thời gian', 'Converts a time in the form of text to a serial number', '将文本格式的时间转换为时间序列号'],
  ['TODAY', 'Date & Time', '', 'Trả về số serial của ngày hôm nay', 'Returns the serial number of today’s date', '返回当天日期的序列号'],
  ['WEEKDAY', 'Date & Time', 'serial_number, [return_type]', 'Trả về thứ trong tuần của ngày', 'Converts a serial number to a day of the week', '返回日期对应的星期几编号'],
  ['WEEKNUM', 'Date & Time', 'serial_number, [return_type]', 'Trả về số thứ tự tuần trong năm', 'Converts a serial number to a number representing where the week falls numerically', '返回日期在一年中的第几周'],
  ['WORKDAY', 'Date & Time', 'start_date, days, [holidays]', 'Trả về ngày sau hoặc trước số ngày làm việc chỉ định', 'Returns the serial number of the date before or after a specified number of workdays', '返回指定工作日数之前或之后的日期序列号'],
  ['WORKDAY.INTL', 'Date & Time', 'start_date, days, [weekend], [holidays]', 'Trả về ngày làm việc đích với lịch cuối tuần tùy chỉnh', 'Returns the date before or after workdays with custom weekend parameters', '按自定义周末规则返回偏移指定工作日后的日期'],
  ['YEAR', 'Date & Time', 'serial_number', 'Trả về năm từ số serial ngày', 'Converts a serial number to a year', '返回日期序列号对应的年份'],
  ['YEARFRAC', 'Date & Time', 'start_date, end_date, [basis]', 'Tính tỷ lệ phần năm giữa hai mốc ngày', 'Returns the year fraction representing the number of whole days between two dates', '返回两个日期之间天数占全年的比例'],

  // --- Financial ---
  ['CUMIPMT', 'Financial', 'rate, nper, pv, start_period, end_period, type', 'Tính tổng tiền lãi tích lũy phải trả giữa hai kỳ', 'Returns the cumulative interest paid between two periods', '返回两个付款期之间累计支付的利息'],
  ['CUMPRINC', 'Financial', 'rate, nper, pv, start_period, end_period, type', 'Tính tổng tiền gốc tích lũy đã trả giữa hai kỳ', 'Returns the cumulative principal paid on a loan between two periods', '返回贷款在两个付款期之间累计偿还的本金'],
  ['DB', 'Financial', 'cost, salvage, life, period, [month]', 'Tính khấu hao tài sản theo phương pháp số dư giảm dần cố định', 'Returns the depreciation of an asset using the fixed-declining balance method', '使用固定余额递减法计算资产折旧额'],
  ['DDB', 'Financial', 'cost, salvage, life, period, [factor]', 'Tính khấu hao theo phương pháp số dư giảm dần kép', 'Returns the depreciation of an asset using the double-declining balance method', '使用双倍余额递减法计算资产折旧额'],
  ['DOLLARDE', 'Financial', 'fractional_dollar, fraction', 'Chuyển giá dạng phân số sang giá thập phân', 'Converts a dollar price expressed as a fraction into a decimal number', '将以分数表示的价格转换为小数价格'],
  ['DOLLARFR', 'Financial', 'decimal_dollar, fraction', 'Chuyển giá thập phân sang giá dạng phân số', 'Converts a dollar price expressed as a decimal number into a fraction', '将以小数表示的价格转换为分数价格'],
  ['EFFECT', 'Financial', 'nominal_rate, npery', 'Tính lãi suất thực tế hằng năm', 'Returns the effective annual interest rate', '返回实际年利率'],
  ['FV', 'Financial', 'rate, nper, pmt, [pv], [type]', 'Tính giá trị tương lai của khoản đầu tư', 'Returns the future value of an investment', '返回投资的未来值（终值）'],
  ['FVSCHEDULE', 'Financial', 'principal, schedule', 'Tính giá trị tương lai theo lịch lãi suất kép thay đổi', 'Returns the future value of an initial principal after applying compound interest rates', '按变动复利率表计算初始本金的未来值'],
  ['IPMT', 'Financial', 'rate, per, nper, pv, [fv], [type]', 'Tính tiền lãi phải trả trong một kỳ cụ thể', 'Returns the interest payment for an investment for a given period', '返回投资或贷款在指定期间的利息支付额'],
  ['IRR', 'Financial', 'values, [guess]', 'Tính tỷ suất hoàn vốn nội bộ cho chuỗi dòng tiền đều kỳ', 'Returns the internal rate of return for a series of cash flows', '返回定期现金流的内部收益率'],
  ['MIRR', 'Financial', 'values, finance_rate, reinvest_rate', 'Tính tỷ suất hoàn vốn nội bộ điều chỉnh', 'Returns the modified internal rate of return', '返回修正内部收益率'],
  ['NOMINAL', 'Financial', 'effect_rate, npery', 'Tính lãi suất danh nghĩa hằng năm', 'Returns the annual nominal interest rate', '返回名义年利率'],
  ['NPER', 'Financial', 'rate, pmt, pv, [fv], [type]', 'Tính tổng số kỳ thanh toán của khoản đầu tư hoặc vay', 'Returns the number of periods for an investment', '返回投资或贷款的总付款期数'],
  ['NPV', 'Financial', 'rate, value1, [value2], ...', 'Tính giá trị hiện tại ròng của dòng tiền định kỳ', 'Returns the net present value of an investment based on periodic cash flows', '按定期现金流返回投资的净现值'],
  ['PDURATION', 'Financial', 'rate, pv, fv', 'Tính số kỳ để khoản đầu tư đạt giá trị mục tiêu', 'Returns the number of periods required by an investment to reach a specified value', '返回投资达到目标值所需的期数'],
  ['PMT', 'Financial', 'rate, nper, pv, [fv], [type]', 'Tính khoản thanh toán định kỳ cho khoản vay', 'Returns the periodic payment for an annuity', '返回年金或贷款的每期等额付款额'],
  ['PPMT', 'Financial', 'rate, per, nper, pv, [fv], [type]', 'Tính phần tiền gốc phải trả trong một kỳ cụ thể', 'Returns the payment on the principal for an investment for a given period', '返回投资或贷款在指定期间的本金偿还额'],
  ['PV', 'Financial', 'rate, nper, pmt, [fv], [type]', 'Tính giá trị hiện tại của khoản đầu tư', 'Returns the present value of an investment', '返回投资的现值'],
  ['RATE', 'Financial', 'nper, pmt, pv, [fv], [type], [guess]', 'Tính lãi suất mỗi kỳ của niên kim', 'Returns the interest rate per period of an annuity', '返回年金每期利率'],
  ['RRI', 'Financial', 'nper, pv, fv', 'Tính lãi suất tăng trưởng tương đương của khoản đầu tư', 'Returns an equivalent interest rate for the growth of an investment', '返回投资增长的等效利率'],
  ['SLN', 'Financial', 'cost, salvage, life', 'Tính khấu hao đường thẳng cho một kỳ', 'Returns the straight-line depreciation of an asset for one period', '按直线法返回资产单期折旧额'],
  ['SYD', 'Financial', 'cost, salvage, life, per', 'Tính khấu hao theo tổng số năm sử dụng', 'Returns the sum-of-years’ digits depreciation of an asset', '按年数总和法返回资产指定期折旧额'],
  ['XIRR', 'Financial', 'values, dates, [guess]', 'Tính tỷ suất hoàn vốn nội bộ cho dòng tiền có ngày không đều', 'Returns the internal rate of return for a schedule of non-periodic cash flows', '返回不定期现金流的内部收益率'],
  ['XNPV', 'Financial', 'rate, values, dates', 'Tính giá trị hiện tại ròng cho dòng tiền có ngày không đều', 'Returns the net present value for a schedule of non-periodic cash flows', '返回不定期现金流的净现值'],

  // --- Database (12) ---
  ['DAVERAGE', 'Database', 'database, field, criteria', 'Tính trung bình các mục trong cơ sở dữ liệu thỏa điều kiện', 'Returns the average of selected database entries matching criteria', '返回符合条件的数据库条目的平均值'],
  ['DCOUNT', 'Database', 'database, [field], criteria', 'Đếm số ô chứa số trong cơ sở dữ liệu thỏa điều kiện', 'Counts the cells that contain numbers in a database matching criteria', '计算数据库中符合条件的数值单元格个数'],
  ['DCOUNTA', 'Database', 'database, [field], criteria', 'Đếm số ô không trống trong cơ sở dữ liệu thỏa điều kiện', 'Counts nonblank cells in a database matching criteria', '计算数据库中符合条件的非空单元格个数'],
  ['DGET', 'Database', 'database, field, criteria', 'Trích xuất một bản ghi duy nhất từ cơ sở dữ liệu thỏa điều kiện', 'Extracts a single record from a database matching criteria', '从数据库中提取符合条件的单个记录'],
  ['DMAX', 'Database', 'database, field, criteria', 'Trả về giá trị lớn nhất trong các mục cơ sở dữ liệu thỏa điều kiện', 'Returns the maximum value from selected database entries', '返回符合条件的数据库条目中的最大值'],
  ['DMIN', 'Database', 'database, field, criteria', 'Trả về giá trị nhỏ nhất trong các mục cơ sở dữ liệu thỏa điều kiện', 'Returns the minimum value from selected database entries', '返回符合条件的数据库条目中的最小值'],
  ['DPRODUCT', 'Database', 'database, field, criteria', 'Nhân các giá trị trong trường cơ sở dữ liệu thỏa điều kiện', 'Multiplies the values in a particular field of records matching criteria', '计算数据库中符合条件的字段值乘积'],
  ['DSTDEV', 'Database', 'database, field, criteria', 'Ước lượng độ lệch chuẩn mẫu dựa trên các mục cơ sở dữ liệu chọn lọc', 'Estimates standard deviation based on a sample of selected database entries', '根据符合条件的数据库样本估算标准偏差'],
  ['DSTDEVP', 'Database', 'database, field, criteria', 'Tính độ lệch chuẩn tổng thể dựa trên các mục cơ sở dữ liệu chọn lọc', 'Calculates standard deviation based on the entire population of selected database entries', '根据符合条件的数据库总体计算标准偏差'],
  ['DSUM', 'Database', 'database, field, criteria', 'Tính tổng các số trong cột trường của cơ sở dữ liệu thỏa điều kiện', 'Adds the numbers in the field column of records in the database matching criteria', '对数据库中符合条件的字段列数值求和'],
  ['DVAR', 'Database', 'database, field, criteria', 'Ước lượng phương sai mẫu dựa trên các mục cơ sở dữ liệu chọn lọc', 'Estimates variance based on a sample from selected database entries', '根据符合条件的数据库样本估算方差'],
  ['DVARP', 'Database', 'database, field, criteria', 'Tính phương sai tổng thể dựa trên các mục cơ sở dữ liệu chọn lọc', 'Calculates variance based on the entire population of selected database entries', '根据符合条件的数据库总体计算方差'],

  // --- Math & Matrix Extensions (9) ---
  ['ECMA.CEILING', 'Math', 'number, significance', 'Làm tròn lên tới bội số gần nhất của significance theo chuẩn ECMA', 'Rounds a number up to the nearest integer or multiple of significance', '按 ECMA 标准向上舍入为指定基数的最接近倍数'],
  ['ISO.CEILING', 'Math', 'number, [significance]', 'Làm tròn lên tới số nguyên hoặc bội số gần nhất không phụ thuộc dấu', 'Returns a number rounded up to the nearest integer or multiple of significance', '不考虑符号，向上舍入为最接近的整数或指定基数的倍数'],
  ['MDETERM', 'Math', 'array', 'Tính định thức của ma trận vuông', 'Returns the matrix determinant of an array', '返回方阵的矩阵行列式值'],
  ['MINVERSE', 'Dynamic Array', 'array', 'Tính ma trận nghịch đảo của ma trận vuông', 'Returns the inverse matrix for the matrix stored in an array', '返回数组所表示方阵的逆矩阵'],
  ['ROMAN', 'Math', 'number, [form]', 'Chuyển số Ả Rập sang chữ số La Mã dạng văn bản', 'Converts an Arabic numeral to Roman as text', '将阿拉伯数字转换为文本形式的罗马数字'],
  ['SERIESSUM', 'Math', 'x, n, m, coefficients', 'Tính tổng chuỗi lũy thừa theo công thức đa thức', 'Returns the sum of a power series based on the formula', '根据公式返回幂级数之和'],
  ['SUMX2MY2', 'Math', 'array_x, array_y', 'Tính tổng hiệu bình phương các giá trị tương ứng trong hai mảng', 'Returns the sum of the difference of squares of corresponding values in two arrays', '返回两个数组中对应数值的平方差之和'],
  ['SUMX2PY2', 'Math', 'array_x, array_y', 'Tính tổng của tổng bình phương các giá trị tương ứng trong hai mảng', 'Returns the sum of the sum of squares of corresponding values in two arrays', '返回两个数组中对应数值的平方和之和'],
  ['SUMXMY2', 'Math', 'array_x, array_y', 'Tính tổng bình phương hiệu của các giá trị tương ứng trong hai mảng', 'Returns the sum of squares of differences of corresponding values in two arrays', '返回两个数组中对应数值之差的平方和'],

  // --- Text & Byte-Mode Extensions (5) ---
  ['ASC', 'Text', 'text', 'Chuyển ký tự toàn chiều rộng sang nửa chiều rộng', 'Changes full-width characters within a character string to half-width characters', '将字符串中的全角字符转换为半角字符'],
  ['ENCODEURL', 'Text', 'text', 'Mã hóa chuỗi theo chuẩn phần trăm URL RFC 3986', 'Returns a URL-encoded string', '返回经过 URL 百分号编码的字符串'],
  ['FINDB', 'Text', 'find_text, within_text, [start_num]', 'Tìm vị trí chuỗi con phân biệt hoa thường theo số byte', 'Finds one text value within another (case-sensitive) using byte positions', '按字节位置查找区分大小写的子字符串'],
  ['REPLACEB', 'Text', 'old_text, start_num, num_bytes, new_text', 'Thay thế đoạn văn bản tại vị trí và độ dài tính theo byte', 'Replaces characters within text based on byte count', '按字节位置和字节数替换文本中的字符'],
  ['SEARCHB', 'Text', 'find_text, within_text, [start_num]', 'Tìm chuỗi con hỗ trợ ký tự đại diện theo số byte', 'Finds one text value within another (not case-sensitive) using byte positions', '按字节位置查找不区分大小写且支持通配符的子字符串'],

  // --- Information Extensions (2) ---
  ['CELL', 'Information', 'info_type, [reference]', 'Trả về thông tin định dạng, vị trí hoặc nội dung của ô', 'Returns information about the formatting, location, or contents of a cell', '返回单元格的格式、位置或内容信息'],
  ['INFO', 'Information', 'type_text', 'Trả về thông tin về môi trường vận hành hiện tại', 'Returns information about the current operating environment', '返回当前操作环境的相关信息'],

  // --- Financial: Bonds, Coupons, T-Bills & Depreciation (30) ---
  ['ACCRINT', 'Financial', 'issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method]', 'Tính lãi cộng dồn của chứng khoán trả lãi định kỳ', 'Returns the accrued interest for a security that pays periodic interest', '返回定期付息有价证券的应计利息'],
  ['ACCRINTM', 'Financial', 'issue, settlement, rate, par, [basis]', 'Tính lãi cộng dồn của chứng khoán trả lãi khi đáo hạn', 'Returns the accrued interest for a security that pays interest at maturity', '返回到期一次性付息有价证券的应计利息'],
  ['AMORDEGRC', 'Financial', 'cost, date_purchased, first_period, salvage, period, rate, [basis]', 'Tính khấu hao theo từng kỳ kế toán dùng hệ số khấu hao', 'Returns the depreciation for each accounting period using a depreciation coefficient', '使用折旧系数返回每个会计期间的折旧值'],
  ['AMORLINC', 'Financial', 'cost, date_purchased, first_period, salvage, period, rate, [basis]', 'Tính khấu hao tuyến tính cho từng kỳ kế toán theo chuẩn Pháp', 'Returns the depreciation for each accounting period using linear depreciation', '按线性折旧法返回每个会计期间的折旧值'],
  ['COUPDAYBS', 'Financial', 'settlement, maturity, frequency, [basis]', 'Tính số ngày từ đầu kỳ trả lãi đến ngày thanh toán', 'Returns the number of days from the beginning of the coupon period to the settlement date', '返回从付息期开始到结算日的天数'],
  ['COUPDAYS', 'Financial', 'settlement, maturity, frequency, [basis]', 'Tính tổng số ngày trong kỳ trả lãi chứa ngày thanh toán', 'Returns the number of days in the coupon period that contains the settlement date', '返回包含结算日的付息期总天数'],
  ['COUPDAYSNC', 'Financial', 'settlement, maturity, frequency, [basis]', 'Tính số ngày từ ngày thanh toán đến kỳ trả lãi tiếp theo', 'Returns the number of days from the settlement date to the next coupon date', '返回从结算日到下一个付息日的天数'],
  ['COUPNCD', 'Financial', 'settlement, maturity, frequency, [basis]', 'Trả về ngày trả lãi kế tiếp sau ngày thanh toán', 'Returns the next coupon date after the settlement date', '返回结算日之后的下一个付息日'],
  ['COUPNUM', 'Financial', 'settlement, maturity, frequency, [basis]', 'Tính số kỳ trả lãi còn lại giữa ngày thanh toán và ngày đáo hạn', 'Returns the number of coupons payable between the settlement date and maturity date', '返回结算日与到期日之间的应付息票次数'],
  ['COUPPCD', 'Financial', 'settlement, maturity, frequency, [basis]', 'Trả về ngày trả lãi liền trước ngày thanh toán', 'Returns the previous coupon date before the settlement date', '返回结算日之前的上一个付息日'],
  ['DISC', 'Financial', 'settlement, maturity, pr, redemption, [basis]', 'Tính tỷ lệ chiết khấu của chứng khoán', 'Returns the discount rate for a security', '返回有价证券的贴现率'],
  ['DURATION', 'Financial', 'settlement, maturity, coupon, yld, frequency, [basis]', 'Tính thời lượng Macaulay hằng năm của trái phiếu trả lãi định kỳ', 'Returns the annual Macaulay duration of a security with periodic interest payments', '返回定期付息有价证券的麦考利久期'],
  ['INTRATE', 'Financial', 'settlement, maturity, investment, redemption, [basis]', 'Tính lãi suất của chứng khoán đầu tư toàn phần', 'Returns the interest rate for a fully invested security', '返回全额投资有价证券的利率'],
  ['ISPMT', 'Financial', 'rate, per, nper, pv', 'Tính tiền lãi phải trả trong kỳ đầu tư cụ thể với gốc giảm đều', 'Calculates the interest paid during a specific period of an investment', '计算特定投资期间的利息支付额'],
  ['MDURATION', 'Financial', 'settlement, maturity, coupon, yld, frequency, [basis]', 'Tính thời lượng Macaulay điều chỉnh cho trái phiếu mệnh giá 100', 'Returns the modified Macaulay duration for a security with an assumed par value of 100', '返回假设面值为 100 的有价证券修正久期'],
  ['ODDFPRICE', 'Financial', 'settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]', 'Tính giá trên mệnh giá 100 của trái phiếu có kỳ đầu lẻ', 'Returns the price per $100 face value of a security with an odd first period', '返回首期付息期不规则的每百元面值债券价格'],
  ['ODDFYIELD', 'Financial', 'settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]', 'Tính lợi suất của trái phiếu có kỳ đầu lẻ', 'Returns the yield of a security with an odd first period', '返回首期付息期不规则的有价证券收益率'],
  ['ODDLPRICE', 'Financial', 'settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]', 'Tính giá trên mệnh giá 100 của trái phiếu có kỳ cuối lẻ', 'Returns the price per $100 face value of a security with an odd last period', '返回末期付息期不规则的每百元面值债券价格'],
  ['ODDLYIELD', 'Financial', 'settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]', 'Tính lợi suất của trái phiếu có kỳ cuối lẻ', 'Returns the yield of a security with an odd last period', '返回末期付息期不规则的有价证券收益率'],
  ['PRICE', 'Financial', 'settlement, maturity, rate, yld, redemption, frequency, [basis]', 'Tính giá trên mệnh giá 100 của trái phiếu trả lãi định kỳ', 'Returns the price per $100 face value of a security that pays periodic interest', '返回定期付息的每百元面值债券价格'],
  ['PRICEDISC', 'Financial', 'settlement, maturity, discount, redemption, [basis]', 'Tính giá trên mệnh giá 100 của chứng khoán chiết khấu', 'Returns the price per $100 face value of a discounted security', '返回每百元面值的折价有价证券价格'],
  ['PRICEMAT', 'Financial', 'settlement, maturity, issue, rate, yld, [basis]', 'Tính giá trên mệnh giá 100 của chứng khoán trả lãi khi đáo hạn', 'Returns the price per $100 face value of a security that pays interest at maturity', '返回到期付息的每百元面值债券价格'],
  ['RECEIVED', 'Financial', 'settlement, maturity, investment, discount, [basis]', 'Tính số tiền nhận được khi đáo hạn của chứng khoán đầu tư toàn phần', 'Returns the amount received at maturity for a fully invested security', '返回全额投资有价证券到期收回的金额'],
  ['TBILLEQ', 'Financial', 'settlement, maturity, discount', 'Tính lợi suất tương đương trái phiếu cho tín phiếu kho bạc', 'Returns the bond-equivalent yield for a Treasury bill', '返回国库券的等效债券收益率'],
  ['TBILLPRICE', 'Financial', 'settlement, maturity, discount', 'Tính giá trên mệnh giá 100 cho tín phiếu kho bạc', 'Returns the price per $100 face value for a Treasury bill', '返回每百元面值的国库券价格'],
  ['TBILLYIELD', 'Financial', 'settlement, maturity, pr', 'Tính lợi suất cho tín phiếu kho bạc', 'Returns the yield for a Treasury bill', '返回国库券的收益率'],
  ['VDB', 'Financial', 'cost, salvage, life, start_period, end_period, [factor], [no_switch]', 'Tính khấu hao theo số dư giảm dần biến đổi trong khoảng kỳ chỉ định', 'Returns the depreciation of an asset for a specified or partial period using variable declining balance', '使用余额递减法返回指定期间或部分期间的资产折旧'],
  ['YIELD', 'Financial', 'settlement, maturity, rate, pr, redemption, frequency, [basis]', 'Tính lợi suất của trái phiếu trả lãi định kỳ', 'Returns the yield on a security that pays periodic interest', '返回定期付息有价证券的收益率'],
  ['YIELDDISC', 'Financial', 'settlement, maturity, pr, redemption, [basis]', 'Tính lợi suất hằng năm cho chứng khoán chiết khấu', 'Returns the annual yield for a discounted security', '返回折价有价证券的年收益率'],
  ['YIELDMAT', 'Financial', 'settlement, maturity, issue, rate, pr, [basis]', 'Tính lợi suất hằng năm cho chứng khoán trả lãi khi đáo hạn', 'Returns the annual yield of a security that pays interest at maturity', '返回到期付息有价证券的年收益率'],

  // --- Engineering: Bessel, Radix, Complex, Convert, Error & Step (49) ---
  ['BESSELI', 'Engineering', 'x, n', 'Trả về hàm Bessel biến đổi In(x)', 'Returns the modified Bessel function In(x)', '返回修正贝塞尔函数 In(x)'],
  ['BESSELJ', 'Engineering', 'x, n', 'Trả về hàm Bessel Jn(x)', 'Returns the Bessel function Jn(x)', '返回贝塞尔函数 Jn(x)'],
  ['BESSELK', 'Engineering', 'x, n', 'Trả về hàm Bessel biến đổi Kn(x)', 'Returns the modified Bessel function Kn(x)', '返回修正贝塞尔函数 Kn(x)'],
  ['BESSELY', 'Engineering', 'x, n', 'Trả về hàm Bessel Yn(x)', 'Returns the Bessel function Yn(x)', '返回贝塞尔函数 Yn(x)'],
  ['BIN2DEC', 'Engineering', 'number', 'Chuyển số nhị phân sang hệ thập phân', 'Converts a binary number to decimal', '将二进制数转换为十进制数'],
  ['BIN2HEX', 'Engineering', 'number, [places]', 'Chuyển số nhị phân sang hệ thập lục phân', 'Converts a binary number to hexadecimal', '将二进制数转换为十六进制数'],
  ['BIN2OCT', 'Engineering', 'number, [places]', 'Chuyển số nhị phân sang hệ bát phân', 'Converts a binary number to octal', '将二进制数转换为八进制数'],
  ['COMPLEX', 'Engineering', 'real_num, i_num, [suffix]', 'Chuyển phần thực và phần ảo thành chuỗi số phức', 'Converts real and imaginary coefficients into a complex number', '将实部和虚部系数转换为复数文本'],
  ['CONVERT', 'Engineering', 'number, from_unit, to_unit', 'Chuyển đổi giá trị từ một đơn vị đo lường sang đơn vị khác', 'Converts a number from one measurement system to another', '将数字从一种度量单位转换为另一种度量单位'],
  ['DEC2BIN', 'Engineering', 'number, [places]', 'Chuyển số thập phân sang hệ nhị phân', 'Converts a decimal number to binary', '将十进制数转换为二进制数'],
  ['DEC2HEX', 'Engineering', 'number, [places]', 'Chuyển số thập phân sang hệ thập lục phân', 'Converts a decimal number to hexadecimal', '将十进制数转换为十六进制数'],
  ['DEC2OCT', 'Engineering', 'number, [places]', 'Chuyển số thập phân sang hệ bát phân', 'Converts a decimal number to octal', '将十进制数转换为八进制数'],
  ['DELTA', 'Engineering', 'number1, [number2]', 'Kiểm tra hai giá trị có bằng nhau hay không (trả về 1 hoặc 0)', 'Tests whether two values are equal', '检验两个数值是否相等（相等返回 1，否则返回 0）'],
  ['ERF', 'Engineering', 'lower_limit, [upper_limit]', 'Trả về hàm sai số tích phân giữa hai cận', 'Returns the error function integrated between lower and upper limits', '返回上下限之间的误差函数积分'],
  ['ERF.PRECISE', 'Engineering', 'x', 'Trả về hàm sai số chuẩn hóa tích phân từ 0 đến x', 'Returns the error function integrated between 0 and x', '返回从 0 到 x 的精确误差函数'],
  ['ERFC', 'Engineering', 'x', 'Trả về hàm sai số bù tích phân từ x đến vô cực', 'Returns the complementary error function integrated from x to infinity', '返回从 x 到无穷大的互补误差函数'],
  ['ERFC.PRECISE', 'Engineering', 'x', 'Trả về hàm sai số bù chuẩn hóa từ x đến vô cực', 'Returns the complementary ERF function integrated between x and infinity', '返回从 x 到无穷大的精确互补误差函数'],
  ['GESTEP', 'Engineering', 'number, [step]', 'Kiểm tra số có lớn hơn hoặc bằng ngưỡng step không (1 hoặc 0)', 'Tests whether a number is greater than a threshold value', '检验数值是否大于等于阈值（是返回 1，否则返回 0）'],
  ['HEX2BIN', 'Engineering', 'number, [places]', 'Chuyển số thập lục phân sang hệ nhị phân', 'Converts a hexadecimal number to binary', '将十六进制数转换为二进制数'],
  ['HEX2DEC', 'Engineering', 'number', 'Chuyển số thập lục phân sang hệ thập phân', 'Converts a hexadecimal number to decimal', '将十六进制数转换为十进制数'],
  ['HEX2OCT', 'Engineering', 'number, [places]', 'Chuyển số thập lục phân sang hệ bát phân', 'Converts a hexadecimal number to octal', '将十六进制数转换为八进制数'],
  ['IMABS', 'Engineering', 'inumber', 'Trả về mô-đun (giá trị tuyệt đối) của số phức', 'Returns the absolute value (modulus) of a complex number', '返回复数的绝对值（模）'],
  ['IMAGINARY', 'Engineering', 'inumber', 'Trả về hệ số phần ảo của số phức', 'Returns the imaginary coefficient of a complex number', '返回复数的虚系数'],
  ['IMARGUMENT', 'Engineering', 'inumber', 'Trả về góc pha theta tính bằng radian của số phức', 'Returns the argument theta, an angle expressed in radians', '返回复数的辐角（以弧度表示）'],
  ['IMCONJUGATE', 'Engineering', 'inumber', 'Trả về số phức liên hợp của số phức', 'Returns the complex conjugate of a complex number', '返回复数的共轭复数'],
  ['IMCOS', 'Engineering', 'inumber', 'Trả về cosine của số phức', 'Returns the cosine of a complex number', '返回复数的余弦值'],
  ['IMCOSH', 'Engineering', 'inumber', 'Trả về cosine hypebol của số phức', 'Returns the hyperbolic cosine of a complex number', '返回复数的双曲余弦值'],
  ['IMCOT', 'Engineering', 'inumber', 'Trả về cotangent của số phức', 'Returns the cotangent of a complex number', '返回复数的余切值'],
  ['IMCSC', 'Engineering', 'inumber', 'Trả về cosecant của số phức', 'Returns the cosecant of a complex number', '返回复数的余割值'],
  ['IMCSCH', 'Engineering', 'inumber', 'Trả về cosecant hypebol của số phức', 'Returns the hyperbolic cosecant of a complex number', '返回复数的双曲余割值'],
  ['IMDIV', 'Engineering', 'inumber1, inumber2', 'Tính thương của hai số phức', 'Returns the quotient of two complex numbers', '返回两个复数的商'],
  ['IMEXP', 'Engineering', 'inumber', 'Trả về hàm mũ tự nhiên của số phức', 'Returns the exponential of a complex number', '返回复数的指数'],
  ['IMLN', 'Engineering', 'inumber', 'Trả về logarit tự nhiên của số phức', 'Returns the natural logarithm of a complex number', '返回复数的自然对数'],
  ['IMLOG10', 'Engineering', 'inumber', 'Trả về logarit cơ số 10 của số phức', 'Returns the base-10 logarithm of a complex number', '返回复数以 10 为底的对数'],
  ['IMLOG2', 'Engineering', 'inumber', 'Trả về logarit cơ số 2 của số phức', 'Returns the base-2 logarithm of a complex number', '返回复数以 2 为底的对数'],
  ['IMPOWER', 'Engineering', 'inumber, number', 'Tính lũy thừa số thực của một số phức', 'Returns a complex number raised to a real power', '返回复数的指定次幂'],
  ['IMPRODUCT', 'Engineering', 'inumber1, [inumber2], ...', 'Tính tích của nhiều số phức', 'Returns the product of complex numbers', '返回多个复数的乘积'],
  ['IMREAL', 'Engineering', 'inumber', 'Trả về hệ số phần thực của số phức', 'Returns the real coefficient of a complex number', '返回复数的实系数'],
  ['IMSEC', 'Engineering', 'inumber', 'Trả về secant của số phức', 'Returns the secant of a complex number', '返回复数的正割值'],
  ['IMSECH', 'Engineering', 'inumber', 'Trả về secant hypebol của số phức', 'Returns the hyperbolic secant of a complex number', '返回复数的双曲正割值'],
  ['IMSIN', 'Engineering', 'inumber', 'Trả về sine của số phức', 'Returns the sine of a complex number', '返回复数的正弦值'],
  ['IMSINH', 'Engineering', 'inumber', 'Trả về sine hypebol của số phức', 'Returns the hyperbolic sine of a complex number', '返回复数的双曲正弦值'],
  ['IMSQRT', 'Engineering', 'inumber', 'Trả về căn bậc hai của số phức', 'Returns the square root of a complex number', '返回复数的平方根'],
  ['IMSUB', 'Engineering', 'inumber1, inumber2', 'Tính hiệu của hai số phức', 'Returns the difference between two complex numbers', '返回两个复数的差'],
  ['IMSUM', 'Engineering', 'inumber1, [inumber2], ...', 'Tính tổng của nhiều số phức', 'Returns the sum of complex numbers', '返回多个复数的和'],
  ['IMTAN', 'Engineering', 'inumber', 'Trả về tangent của số phức', 'Returns the tangent of a complex number', '返回复数的正切值'],
  ['OCT2BIN', 'Engineering', 'number, [places]', 'Chuyển số bát phân sang hệ nhị phân', 'Converts an octal number to binary', '将八进制数转换为二进制数'],
  ['OCT2DEC', 'Engineering', 'number', 'Chuyển số bát phân sang hệ thập phân', 'Converts an octal number to decimal', '将八进制数转换为十进制数'],
  ['OCT2HEX', 'Engineering', 'number, [places]', 'Chuyển số bát phân sang hệ thập lục phân', 'Converts an octal number to hexadecimal', '将八进制数转换为十六进制数'],

  // --- Statistical, Distributions, Regression & Compatibility (86) ---
  ['BETA.DIST', 'Statistical', 'x, alpha, beta, cumulative, [A], [B]', 'Trả về hàm phân phối xác suất tích lũy hoặc mật độ Beta', 'Returns the beta cumulative distribution or probability density function', '返回 Beta 分布的累积分布函数或概率密度函数'],
  ['BETA.INV', 'Statistical', 'probability, alpha, beta, [A], [B]', 'Trả về hàm nghịch đảo của phân phối tích lũy Beta', 'Returns the inverse of the cumulative distribution function for a specified beta distribution', '返回指定 Beta 分布的累积分布函数反函数'],
  ['BETADIST', 'Statistical', 'x, alpha, beta, [A], [B]', 'Trả về hàm phân phối xác suất tích lũy Beta (tương thích)', 'Returns the beta cumulative distribution function (compatibility)', '返回 Beta 累积分布函数（兼容函数）'],
  ['BETAINV', 'Statistical', 'probability, alpha, beta, [A], [B]', 'Trả về hàm nghịch đảo phân phối tích lũy Beta (tương thích)', 'Returns the inverse of the beta cumulative distribution function (compatibility)', '返回 Beta 累积分布函数的反函数（兼容函数）'],
  ['BINOM.DIST', 'Statistical', 'number_s, trials, probability_s, cumulative', 'Trả về xác suất phân phối nhị thức theo số lần thành công', 'Returns the individual term binomial distribution probability', '返回二项分布的概率值'],
  ['BINOM.DIST.RANGE', 'Statistical', 'trials, probability_s, number_s, [number_s2]', 'Trả về xác suất kết quả thử nghiệm theo phân phối nhị thức trong khoảng', 'Returns the probability of a trial result using a binomial distribution range', '返回使用二项分布计算指定区间内试验结果的概率'],
  ['BINOM.INV', 'Statistical', 'trials, probability_s, alpha', 'Trả về giá trị nhỏ nhất mà phân phối nhị thức tích lũy đạt ngưỡng alpha', 'Returns the smallest value for which the cumulative binomial distribution is greater than or equal to a criterion', '返回使累积二项分布大于等于临界值的最小数值'],
  ['BINOMDIST', 'Statistical', 'number_s, trials, probability_s, cumulative', 'Trả về xác suất phân phối nhị thức (tương thích)', 'Returns the individual term binomial distribution probability (compatibility)', '返回二项分布概率值（兼容函数）'],
  ['CHIDIST', 'Statistical', 'x, deg_freedom', 'Trả về xác suất đuôi phải của phân phối khi bình phương (tương thích)', 'Returns the right-tailed probability of the chi-squared distribution (compatibility)', '返回卡方分布的右尾概率（兼容函数）'],
  ['CHIINV', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo xác suất đuôi phải phân phối khi bình phương (tương thích)', 'Returns the inverse of the right-tailed probability of the chi-squared distribution', '返回卡方分布右尾概率的反函数（兼容函数）'],
  ['CHISQ.DIST', 'Statistical', 'x, deg_freedom, cumulative', 'Trả về xác suất đuôi trái của phân phối khi bình phương', 'Returns the left-tailed probability of the chi-squared distribution', '返回卡方分布的左尾概率'],
  ['CHISQ.DIST.RT', 'Statistical', 'x, deg_freedom', 'Trả về xác suất đuôi phải của phân phối khi bình phương', 'Returns the right-tailed probability of the chi-squared distribution', '返回卡方分布的右尾概率'],
  ['CHISQ.INV', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo xác suất đuôi trái của phân phối khi bình phương', 'Returns the inverse of the left-tailed probability of the chi-squared distribution', '返回卡方分布左尾概率的反函数'],
  ['CHISQ.INV.RT', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo xác suất đuôi phải của phân phối khi bình phương', 'Returns the inverse of the right-tailed probability of the chi-squared distribution', '返回卡方分布右尾概率的反函数'],
  ['CHISQ.TEST', 'Statistical', 'actual_range, expected_range', 'Kiểm định độc lập khi bình phương giữa giá trị thực tế và kỳ vọng', 'Returns the test for independence using the chi-squared distribution', '返回使用卡方分布进行的独立性检验值'],
  ['CHITEST', 'Statistical', 'actual_range, expected_range', 'Kiểm định độc lập khi bình phương (tương thích)', 'Returns the test for independence (compatibility)', '返回独立性检验值（兼容函数）'],
  ['CONFIDENCE', 'Statistical', 'alpha, standard_dev, size', 'Trả về nửa độ rộng khoảng tin cậy theo phân phối chuẩn (tương thích)', 'Returns the confidence interval for a population mean using a normal distribution', '使用正态分布返回总体均值的置信区间（兼容函数）'],
  ['CONFIDENCE.NORM', 'Statistical', 'alpha, standard_dev, size', 'Trả về khoảng tin cậy cho trung bình tổng thể theo phân phối chuẩn', 'Returns the confidence interval for a population mean using a normal distribution', '使用正态分布返回总体均值的置信区间'],
  ['CONFIDENCE.T', 'Statistical', 'alpha, standard_dev, size', 'Trả về khoảng tin cậy cho trung bình tổng thể theo phân phối Student t', 'Returns the confidence interval for a population mean using a Student’s t distribution', '使用学生 t 分布返回总体均值的置信区间'],
  ['COVAR', 'Statistical', 'array1, array2', 'Trả về hiệp phương sai tổng thể của hai tập dữ liệu (tương thích)', 'Returns population covariance (compatibility)', '返回总体协方差（兼容函数）'],
  ['CRITBINOM', 'Statistical', 'trials, probability_s, alpha', 'Trả về giá trị tới hạn của phân phối nhị thức tích lũy (tương thích)', 'Returns the smallest value for which the cumulative binomial distribution reaches criterion', '返回累积二项分布的临界值（兼容函数）'],
  ['EXPON.DIST', 'Statistical', 'x, lambda, cumulative', 'Trả về phân phối mũ theo mật độ hoặc tích lũy', 'Returns the exponential distribution', '返回指数分布'],
  ['EXPONDIST', 'Statistical', 'x, lambda, cumulative', 'Trả về phân phối mũ (tương thích)', 'Returns the exponential distribution (compatibility)', '返回指数分布（兼容函数）'],
  ['F.DIST', 'Statistical', 'x, deg_freedom1, deg_freedom2, cumulative', 'Trả về phân phối xác suất F đuôi trái', 'Returns the left-tailed F probability distribution', '返回左尾 F 概率分布'],
  ['F.DIST.RT', 'Statistical', 'x, deg_freedom1, deg_freedom2', 'Trả về phân phối xác suất F đuôi phải', 'Returns the right-tailed F probability distribution', '返回右尾 F 概率分布'],
  ['F.INV', 'Statistical', 'probability, deg_freedom1, deg_freedom2', 'Trả về nghịch đảo phân phối xác suất F đuôi trái', 'Returns the inverse of the left-tailed F probability distribution', '返回左尾 F 概率分布的反函数'],
  ['F.INV.RT', 'Statistical', 'probability, deg_freedom1, deg_freedom2', 'Trả về nghịch đảo phân phối xác suất F đuôi phải', 'Returns the inverse of the right-tailed F probability distribution', '返回右尾 F 概率分布的反函数'],
  ['F.TEST', 'Statistical', 'array1, array2', 'Trả về xác suất hai đuôi của kiểm định F so sánh phương sai', 'Returns the result of an F-test comparing variances of two arrays', '返回比较两个数组方差的 F 检验双尾概率'],
  ['FDIST', 'Statistical', 'x, deg_freedom1, deg_freedom2', 'Trả về phân phối xác suất F đuôi phải (tương thích)', 'Returns the right-tailed F probability distribution (compatibility)', '返回右尾 F 概率分布（兼容函数）'],
  ['FINV', 'Statistical', 'probability, deg_freedom1, deg_freedom2', 'Trả về nghịch đảo phân phối F đuôi phải (tương thích)', 'Returns the inverse of the right-tailed F probability distribution (compatibility)', '返回右尾 F 概率分布的反函数（兼容函数）'],
  ['FISHER', 'Statistical', 'x', 'Trả về phép biến đổi Fisher tại x', 'Returns the Fisher transformation at x', '返回点 x 处的 Fisher 变换值'],
  ['FISHERINV', 'Statistical', 'y', 'Trả về phép biến đổi nghịch đảo Fisher', 'Returns the inverse of the Fisher transformation', '返回 Fisher 变换的反函数'],
  ['FTEST', 'Statistical', 'array1, array2', 'Trả về kết quả kiểm định F so sánh phương sai (tương thích)', 'Returns the result of an F-test (compatibility)', '返回 F 检验结果（兼容函数）'],
  ['GAMMA', 'Statistical', 'number', 'Trả về giá trị hàm Gamma tại số chỉ định', 'Returns the Gamma function value', '返回伽玛函数值'],
  ['GAMMA.DIST', 'Statistical', 'x, alpha, beta, cumulative', 'Trả về phân phối Gamma theo mật độ hoặc tích lũy', 'Returns the gamma distribution', '返回伽玛分布'],
  ['GAMMA.INV', 'Statistical', 'probability, alpha, beta', 'Trả về nghịch đảo phân phối tích lũy Gamma', 'Returns the inverse of the gamma cumulative distribution', '返回伽玛累积分布函数的反函数'],
  ['GAMMADIST', 'Statistical', 'x, alpha, beta, cumulative', 'Trả về phân phối Gamma (tương thích)', 'Returns the gamma distribution (compatibility)', '返回伽玛分布（兼容函数）'],
  ['GAMMAINV', 'Statistical', 'probability, alpha, beta', 'Trả về nghịch đảo phân phối tích lũy Gamma (tương thích)', 'Returns the inverse of the gamma cumulative distribution (compatibility)', '返回伽玛累积分布函数的反函数（兼容函数）'],
  ['GAMMALN', 'Statistical', 'x', 'Trả về logarit tự nhiên của hàm Gamma', 'Returns the natural logarithm of the gamma function', '返回伽玛函数的自然对数'],
  ['GAMMALN.PRECISE', 'Statistical', 'x', 'Trả về logarit tự nhiên chính xác của hàm Gamma', 'Returns the natural logarithm of the gamma function (precise)', '返回伽玛函数的精确自然对数'],
  ['GAUSS', 'Statistical', 'z', 'Trả về xác suất nhỏ hơn 0,5 của phân phối chuẩn chuẩn hóa tích lũy tại z', 'Returns 0.5 less than the standard normal cumulative distribution', '返回标准正态累积分布减去 0.5 的值'],
  ['GROWTH', 'Dynamic Array', 'known_y’s, [known_x’s], [new_x’s], [const]', 'Dự báo các giá trị theo xu hướng hàm mũ', 'Returns values along an exponential trend', '根据指数趋势返回预测值数组'],
  ['HYPGEOM.DIST', 'Statistical', 'sample_s, number_sample, population_s, number_pop, cumulative', 'Trả về phân phối siêu bội theo mật độ hoặc tích lũy', 'Returns the hypergeometric distribution', '返回超几何分布'],
  ['HYPGEOMDIST', 'Statistical', 'sample_s, number_sample, population_s, number_pop', 'Trả về mật độ xác suất phân phối siêu bội (tương thích)', 'Returns the hypergeometric distribution probability (compatibility)', '返回超几何分布概率（兼容函数）'],
  ['KURT', 'Statistical', 'number1, [number2], ...', 'Tính độ nhọn thống kê của tập dữ liệu', 'Returns the kurtosis of a data set', '返回数据集的峰值'],
  ['LINEST', 'Dynamic Array', 'known_y’s, [known_x’s], [const], [stats]', 'Tính các tham số và thống kê của hồi quy tuyến tính bình phương tối thiểu', 'Returns the parameters of a linear trend using least squares', '使用最小二乘法返回线性回归的参数及统计数组'],
  ['LOGEST', 'Dynamic Array', 'known_y’s, [known_x’s], [const], [stats]', 'Tính các tham số và thống kê của đường cong hồi quy hàm mũ', 'Returns the parameters of an exponential trend', '返回指数回归曲线的参数及统计数组'],
  ['LOGINV', 'Statistical', 'probability, mean, standard_dev', 'Trả về nghịch đảo phân phối log-chuẩn tích lũy (tương thích)', 'Returns the inverse of the lognormal cumulative distribution (compatibility)', '返回对数正态累积分布的反函数（兼容函数）'],
  ['LOGNORM.DIST', 'Statistical', 'x, mean, standard_dev, cumulative', 'Trả về phân phối log-chuẩn theo mật độ hoặc tích lũy', 'Returns the lognormal distribution of x', '返回对数正态分布'],
  ['LOGNORM.INV', 'Statistical', 'probability, mean, standard_dev', 'Trả về nghịch đảo phân phối log-chuẩn tích lũy', 'Returns the inverse of the lognormal cumulative distribution', '返回对数正态累积分布的反函数'],
  ['LOGNORMDIST', 'Statistical', 'x, mean, standard_dev', 'Trả về phân phối log-chuẩn tích lũy (tương thích)', 'Returns the cumulative lognormal distribution (compatibility)', '返回对数正态累积分布（兼容函数）'],
  ['NEGBINOM.DIST', 'Statistical', 'number_f, number_s, probability_s, cumulative', 'Trả về phân phối nhị thức âm theo mật độ hoặc tích lũy', 'Returns the negative binomial distribution', '返回负二项分布'],
  ['NEGBINOMDIST', 'Statistical', 'number_f, number_s, probability_s', 'Trả về mật độ phân phối nhị thức âm (tương thích)', 'Returns the negative binomial distribution (compatibility)', '返回负二项分布（兼容函数）'],
  ['NORMDIST', 'Statistical', 'x, mean, standard_dev, cumulative', 'Trả về phân phối chuẩn (tương thích)', 'Returns the normal distribution (compatibility)', '返回正态分布（兼容函数）'],
  ['NORMINV', 'Statistical', 'probability, mean, standard_dev', 'Trả về nghịch đảo phân phối chuẩn tích lũy (tương thích)', 'Returns the inverse of the normal cumulative distribution (compatibility)', '返回正态累积分布的反函数（兼容函数）'],
  ['NORMSDIST', 'Statistical', 'z', 'Trả về phân phối chuẩn chuẩn hóa tích lũy (tương thích)', 'Returns the standard normal cumulative distribution (compatibility)', '返回标准正态累积分布（兼容函数）'],
  ['NORMSINV', 'Statistical', 'probability', 'Trả về nghịch đảo phân phối chuẩn chuẩn hóa tích lũy (tương thích)', 'Returns the inverse of the standard normal cumulative distribution (compatibility)', '返回标准正态累积分布的反函数（兼容函数）'],
  ['PEARSON', 'Statistical', 'array1, array2', 'Trả về hệ số tương quan mô-men tích Pearson', 'Returns the Pearson product moment correlation coefficient', '返回皮尔逊乘积矩相关系数'],
  ['PERCENTRANK', 'Statistical', 'array, x, [significance]', 'Trả về thứ hạng phần trăm của giá trị trong tập dữ liệu (tương thích)', 'Returns the percentage rank of a value in a data set (compatibility)', '返回数值在数据集中的百分比排位（兼容函数）'],
  ['PERCENTRANK.EXC', 'Statistical', 'array, x, [significance]', 'Trả về thứ hạng phần trăm loại trừ biên (0..1) của giá trị trong tập dữ liệu', 'Returns the rank of a value in a data set as a percentage (0..1, exclusive)', '返回数值在数据集中的百分比排位（不含 0 和 1）'],
  ['PERCENTRANK.INC', 'Statistical', 'array, x, [significance]', 'Trả về thứ hạng phần trăm bao gồm biên [0..1] của giá trị trong tập dữ liệu', 'Returns the rank of a value in a data set as a percentage (0..1, inclusive)', '返回数值在数据集中的百分比排位（含 0 和 1）'],
  ['PHI', 'Statistical', 'x', 'Trả về hàm mật độ xác suất chuẩn chuẩn hóa tại x', 'Returns the value of the density function for a standard normal distribution', '返回标准正态分布的概率密度函数值'],
  ['POISSON', 'Statistical', 'x, mean, cumulative', 'Trả về phân phối Poisson (tương thích)', 'Returns the Poisson distribution (compatibility)', '返回泊松分布（兼容函数）'],
  ['POISSON.DIST', 'Statistical', 'x, mean, cumulative', 'Trả về phân phối Poisson theo mật độ hoặc tích lũy', 'Returns the Poisson distribution', '返回泊松分布'],
  ['PROB', 'Statistical', 'x_range, prob_range, lower_limit, [upper_limit]', 'Tính xác suất để giá trị nằm giữa hai cận dựa trên phân phối rời rạc', 'Returns the probability that values in a range are between two limits', '返回区域中数值落在指定上下限之间的概率'],
  ['SKEW', 'Statistical', 'number1, [number2], ...', 'Tính độ lệch (skewness) mẫu của phân phối', 'Returns the skewness of a distribution', '返回分布的偏斜度'],
  ['SKEW.P', 'Statistical', 'number1, [number2], ...', 'Tính độ lệch tổng thể của phân phối', 'Returns the skewness of a distribution based on a population', '根据总体返回分布的偏斜度'],
  ['STANDARDIZE', 'Statistical', 'x, mean, standard_dev', 'Trả về giá trị chuẩn hóa (z-score) từ trung bình và độ lệch chuẩn', 'Returns a normalized value from a distribution characterized by mean and standard deviation', '返回正态化数值（Z 分数）'],
  ['STDEVA', 'Statistical', 'value1, [value2], ...', 'Ước lượng độ lệch chuẩn mẫu bao gồm cả số, văn bản và giá trị logic', 'Estimates standard deviation based on a sample, including numbers, text, and logical values', '基于样本估算标准偏差（包含文本和逻辑值）'],
  ['STDEVPA', 'Statistical', 'value1, [value2], ...', 'Tính độ lệch chuẩn tổng thể bao gồm cả số, văn bản và giá trị logic', 'Calculates standard deviation based on the entire population, including text and logical values', '基于总体计算标准偏差（包含文本和逻辑值）'],
  ['T.DIST', 'Statistical', 'x, deg_freedom, cumulative', 'Trả về phân phối Student t đuôi trái', 'Returns the left-tailed Student’s t-distribution', '返回左尾学生 t 分布'],
  ['T.DIST.2T', 'Statistical', 'x, deg_freedom', 'Trả về xác suất hai đuôi của phân phối Student t', 'Returns the two-tailed Student’s t-distribution', '返回双尾学生 t 分布'],
  ['T.DIST.RT', 'Statistical', 'x, deg_freedom', 'Trả về xác suất đuôi phải của phân phối Student t', 'Returns the right-tailed Student’s t-distribution', '返回右尾学生 t 分布'],
  ['T.INV', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo phân phối Student t đuôi trái', 'Returns the left-tailed inverse of the Student’s t-distribution', '返回左尾学生 t 分布的反函数'],
  ['T.INV.2T', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo phân phối Student t hai đuôi', 'Returns the two-tailed inverse of the Student’s t-distribution', '返回双尾学生 t 分布的反函数'],
  ['T.TEST', 'Statistical', 'array1, array2, tails, type', 'Trả về xác suất liên kết với kiểm định Student t', 'Returns the probability associated with a Student’s t-test', '返回与学生 t 检验相关的概率'],
  ['TDIST', 'Statistical', 'x, deg_freedom, tails', 'Trả về xác suất một hoặc hai đuôi phân phối Student t (tương thích)', 'Returns the Student’s t-distribution (compatibility)', '返回学生 t 分布（兼容函数）'],
  ['TINV', 'Statistical', 'probability, deg_freedom', 'Trả về nghịch đảo hai đuôi của phân phối Student t (tương thích)', 'Returns the two-tailed inverse of the Student’s t-distribution (compatibility)', '返回双尾学生 t 分布的反函数（兼容函数）'],
  ['TREND', 'Dynamic Array', 'known_y’s, [known_x’s], [new_x’s], [const]', 'Dự báo các giá trị theo xu hướng tuyến tính', 'Returns values along a linear trend', '返回沿线性趋势的预测值数组'],
  ['TTEST', 'Statistical', 'array1, array2, tails, type', 'Trả về xác suất kiểm định Student t (tương thích)', 'Returns the probability associated with a Student’s t-test (compatibility)', '返回学生 t 检验概率（兼容函数）'],
  ['VARA', 'Statistical', 'value1, [value2], ...', 'Ước lượng phương sai mẫu bao gồm cả số, văn bản và giá trị logic', 'Estimates variance based on a sample, including numbers, text, and logical values', '基于样本估算方差（包含文本和逻辑值）'],
  ['VARPA', 'Statistical', 'value1, [value2], ...', 'Tính phương sai tổng thể bao gồm cả số, văn bản và giá trị logic', 'Calculates variance based on the entire population, including text and logical values', '基于总体计算方差（包含文本和逻辑值）'],
  ['WEIBULL', 'Statistical', 'x, alpha, beta, cumulative', 'Trả về phân phối Weibull (tương thích)', 'Returns the Weibull distribution (compatibility)', '返回韦伯分布（兼容函数）'],
  ['WEIBULL.DIST', 'Statistical', 'x, alpha, beta, cumulative', 'Trả về phân phối Weibull theo mật độ hoặc tích lũy', 'Returns the Weibull distribution', '返回韦伯分布'],
  ['Z.TEST', 'Statistical', 'array, x, [sigma]', 'Trả về xác suất một đuôi của kiểm định Z', 'Returns the one-tailed probability-value of a z-test', '返回 Z 检验的单尾概率值'],
  ['ZTEST', 'Statistical', 'array, x, [sigma]', 'Trả về xác suất một đuôi của kiểm định Z (tương thích)', 'Returns the one-tailed probability-value of a z-test (compatibility)', '返回 Z 检验单尾概率值（兼容函数）'],
];

/** Complete alphabetically sorted built-in formula catalog (506 functions, 1:1 with `rspreadsheet-calc`). */
export const BUILTIN_FORMULA_CATALOG: readonly BuiltinFormulaDoc[] = Object.freeze(
  RAW_FUNCTIONS.map(([name, category, args, summaryVi, summaryEn, summaryZh]) =>
    Object.freeze({
      name,
      category,
      syntax: `${name}(${args})`,
      summaryVi,
      summaryEn,
      summaryZh,
    }),
  ).sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0)),
);

const CATALOG_BY_NAME = new Map<string, BuiltinFormulaDoc>(
  BUILTIN_FORMULA_CATALOG.map((fn) => [fn.name, fn]),
);

/** Extracts the active function identifier prefix immediately preceding `caretPos` inside a formula. */
export function extractFormulaFunctionPrefix(
  formulaText: string,
  caretPos: number,
): { readonly prefix: string; readonly tokenStart: number } | null {
  if (!formulaText.trimStart().startsWith('=')) {
    return null;
  }
  const head = formulaText.slice(0, Math.max(0, Math.min(formulaText.length, caretPos)));
  // Ensure caret is not inside a quoted string literal
  let quoteCount = 0;
  for (let i = 0; i < head.length; i++) {
    if (head[i] === '"') quoteCount++;
  }
  if (quoteCount % 2 === 1) return null;

  const m = /(?:^|[=+\-*/&(,;\s<>^%])([A-Za-z_][A-Za-z0-9_.]*)$/.exec(head);
  if (!m) return null;
  const prefix = m[1]!;
  // Do not trigger autocomplete on single letter + digits cell refs like `A1` or `B12`
  if (/^[A-Za-z]{1,3}\d+$/.test(prefix)) {
    return null;
  }
  return {
    prefix: prefix.toUpperCase(),
    tokenStart: head.length - prefix.length,
  };
}

/**
 * Merges the complete 506 built-in Excel 365 & Google Sheets function catalog with custom
 * functions registered in `PluginRegistry` (`@rspreadsheet/plugin-sdk`).
 */
export function queryFormulaAutocomplete(
  prefix: string,
  localeId: SupportedLocaleId,
  pluginRegistry?: PluginRegistry | null,
  limit = 12,
): readonly FunctionAutocompleteEntry[] {
  const needle = prefix.trim().toUpperCase();
  const byName = new Map<string, FunctionAutocompleteEntry>();

  if (pluginRegistry) {
    for (const entry of pluginRegistry.listFunctionAutocomplete(needle, localeId)) {
      byName.set(entry.name, entry);
    }
  }

  for (const fn of BUILTIN_FORMULA_CATALOG) {
    if (needle.length > 0 && !fn.name.startsWith(needle)) continue;
    if (byName.has(fn.name)) continue;
    byName.set(fn.name, {
      pluginId: 'rspreadsheet.builtin',
      name: fn.name,
      category: selectFormulaCategory(fn.category, localeId),
      summary: selectFormulaSummary(fn, localeId),
      syntax: fn.syntax,
      examples: [],
      parameters: [],
      isAsync: false,
      volatile: false,
    });
  }

  // Secondary contains matches when prefix matches are fewer than `limit`
  if (needle.length >= 2 && byName.size < limit) {
    for (const fn of BUILTIN_FORMULA_CATALOG) {
      if (byName.has(fn.name) || !fn.name.includes(needle)) continue;
      byName.set(fn.name, {
        pluginId: 'rspreadsheet.builtin',
        name: fn.name,
        category: selectFormulaCategory(fn.category, localeId),
        summary: selectFormulaSummary(fn, localeId),
        syntax: fn.syntax,
        examples: [],
        parameters: [],
        isAsync: false,
        volatile: false,
      });
    }
  }

  return Array.from(byName.values())
    .sort((a, b) => {
      const aStarts = needle.length === 0 || a.name.startsWith(needle);
      const bStarts = needle.length === 0 || b.name.startsWith(needle);
      if (aStarts !== bStarts) return aStarts ? -1 : 1;
      return a.name < b.name ? -1 : a.name > b.name ? 1 : 0;
    })
    .slice(0, Math.max(1, limit));
}

export interface ActiveFormulaCall {
  readonly name: string;
  readonly argIndex: number;
  readonly openParenPos: number;
}

/**
 * Finds the innermost open function call `FUNC(arg0, arg1, ...` enclosing `caretPos`,
 * honoring double-quoted strings, nested parentheses, and both `,` and `;` argument separators.
 */
export function parseActiveFormulaCall(
  formulaText: string,
  caretPos: number,
  localeId: SupportedLocaleId = 'vi-VN',
): ActiveFormulaCall | null {
  if (!formulaText.trimStart().startsWith('=')) return null;
  const clamped = Math.max(0, Math.min(formulaText.length, caretPos));
  const head = formulaText.slice(0, clamped);
  const isVi = localeId.toLowerCase().startsWith('vi');

  interface Frame {
    readonly name: string | null;
    readonly openParenPos: number;
    commas: number;
    semicolons: number;
  }

  const stack: Frame[] = [];
  let inString = false;

  for (let i = 0; i < head.length; i++) {
    const ch = head[i]!;
    if (ch === '"') {
      inString = !inString;
      continue;
    }
    if (inString) continue;

    if (ch === '(') {
      const before = head.slice(0, i);
      const fnMatch = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(before);
      stack.push({
        name: fnMatch ? fnMatch[1]!.toUpperCase() : null,
        openParenPos: i,
        commas: 0,
        semicolons: 0,
      });
    } else if (ch === ')') {
      if (stack.length > 0) stack.pop();
    } else if (stack.length > 0) {
      const top = stack[stack.length - 1]!;
      if (ch === ';') {
        top.semicolons++;
      } else if (ch === ',') {
        // In vi-VN, ignore a decimal comma ONLY when surrounded by a bare numeric literal like `0,08`
        // (never when preceded by a cell reference like `A1,2` or `$A$1,2` or identifier like `LOG10,2`).
        let looksLikeViDecimal = false;
        if (
          isVi &&
          i > 0 &&
          /\d/.test(head[i - 1]!) &&
          i + 1 < head.length &&
          /\d/.test(head[i + 1]!)
        ) {
          let k = i - 1;
          while (k >= 0 && /\d/.test(head[k]!)) k--;
          const beforeDigits = k >= 0 ? head[k]! : '';
          looksLikeViDecimal = beforeDigits === '' || !/[A-Za-z0-9_$.,:]/.test(beforeDigits);
        }
        if (!looksLikeViDecimal) {
          top.commas++;
        }
      }
    }
  }

  // Return the innermost stack frame that belongs to a named function call
  for (let i = stack.length - 1; i >= 0; i--) {
    const frame = stack[i]!;
    if (frame.name) {
      const argIndex = frame.semicolons > 0 ? frame.semicolons : frame.commas;
      return {
        name: frame.name,
        argIndex,
        openParenPos: frame.openParenPos,
      };
    }
  }
  return null;
}

export interface FormulaParameterHint {
  readonly name: string;
  readonly category: string;
  readonly summary: string;
  readonly syntax: string;
  /** Argument names, optional ones in brackets. */
  readonly params: readonly string[];
  /** Index into `params` after which further arguments repeat, or `-1`. */
  readonly repeatsAfter: number;
  /** Zero-based index into `params` currently being typed, or `-1` for zero-arg functions. */
  readonly activeParamIndex: number;
  /** What to enter, by argument name. Only functions of plugins bring their own. */
  readonly descriptions?: Readonly<Record<string, string>>;
}

interface SyntaxParams {
  readonly params: readonly string[];
  readonly repeatsAfter: number;
}

function splitSyntaxParams(syntax: string): SyntaxParams {
  const open = syntax.indexOf('(');
  const close = syntax.lastIndexOf(')');
  const params: string[] = [];
  let repeatsAfter = -1;
  let optional = false;
  for (const part of open < 0 ? [] : syntax.slice(open + 1, close).split(',')) {
    optional ||= part.includes('[');
    const name = part.replace(/[[\]\s]/g, '');
    if (name === '...') repeatsAfter = params.length - 1;
    else if (name) params.push(optional ? `[${name}]` : name);
    if (part.includes(']')) optional = false;
  }
  return { params, repeatsAfter };
}

/**
 * The argument at `argIndex`. `SUMIFS(sum_range, criteria_range1, criteria1, ...)` repeats its last two, which
 * then stand in `params` as `criteria_range2` and `criteria2`.
 */
function atArgument({ params, repeatsAfter }: SyntaxParams, argIndex: number): Pick<FormulaParameterHint, 'params' | 'activeParamIndex'> {
  if (argIndex <= repeatsAfter || repeatsAfter < 0) {
    return { params, activeParamIndex: Math.min(argIndex, params.length - 1) };
  }
  const numberOf = (i: number): string | undefined => /\d+/.exec(params[i] ?? '')?.[0];
  let first = repeatsAfter;
  while (first > 0 && numberOf(first) !== undefined && numberOf(first - 1) === numberOf(first)) first--;
  const size = repeatsAfter - first + 1;
  const round = Math.floor((argIndex - first) / size);
  return {
    params: params.map((name, i) =>
      i < first || i > repeatsAfter ? name : name.replace(/\d+/, (n) => String(Number(n) + round)),
    ),
    activeParamIndex: first + ((argIndex - first) % size),
  };
}

/**
 * Resolves live parameter hint metadata highlighting the active argument index while typing
 * inside `FUNC(...)`. Supports all 506 built-ins plus custom `PluginRegistry` functions.
 */
export function getFormulaParameterHint(
  formulaText: string,
  caretPos: number,
  localeId: SupportedLocaleId,
  pluginRegistry?: PluginRegistry | null,
): FormulaParameterHint | null {
  const activeCall = parseActiveFormulaCall(formulaText, caretPos, localeId);
  if (!activeCall) return null;

  let name = activeCall.name;
  let category = '';
  let summary = '';
  let syntax = '';
  let descriptions: Record<string, string> | undefined;

  if (pluginRegistry) {
    const matches = pluginRegistry.listFunctionAutocomplete(name, localeId);
    const exact = matches.find((m) => m.name.toUpperCase() === name);
    if (exact) {
      name = exact.name;
      category = exact.category;
      summary = exact.summary;
      syntax = exact.syntax;
      descriptions = Object.fromEntries(exact.parameters.map((p) => [p.name, p.description]));
    }
  }

  if (!syntax) {
    const builtin = CATALOG_BY_NAME.get(name);
    if (!builtin) return null;
    name = builtin.name;
    category = selectFormulaCategory(builtin.category, localeId);
    summary = selectFormulaSummary(builtin, localeId);
    syntax = builtin.syntax;
  }

  const split = splitSyntaxParams(syntax);
  return {
    name,
    category,
    summary,
    syntax,
    repeatsAfter: split.repeatsAfter,
    ...atArgument(split, activeCall.argIndex),
    ...(descriptions && { descriptions }),
  };
}
