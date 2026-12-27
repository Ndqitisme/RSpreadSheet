/**
 * @rspreadsheet/core — Complete 313 Excel 365 & Google Sheets Formula Catalog & Parameter Hint Parser
 *
 * Covers every built-in function implemented in `rspreadsheet-calc` (303 base + 10 Excel 365/Sheets
 * extensions including `REGEXMATCH`, `SPLIT`, `JOIN`, `FLATTEN`, `COUNTUNIQUE`, `COUNTUNIQUEIFS`,
 * `SORTN`, `MODE.MULT`, `FREQUENCY`, `ARRAYFORMULA`, plus `XLOOKUP`/`XMATCH` regex match_mode=3)
 * with category, parameter syntax, and concise industrial trilingual copy (vi/en/zh).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { FunctionAutocompleteEntry, PluginRegistry } from '@rspreadsheet/plugin-sdk';
import type { SupportedLocaleId } from './clipboard.js';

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

function selectFormulaSummary(fn: BuiltinFormulaDoc, localeId: SupportedLocaleId): string {
  const lower = localeId.toLowerCase();
  if (lower.startsWith('zh')) return fn.summaryZh;
  if (lower.startsWith('vi')) return fn.summaryVi;
  return fn.summaryEn;
}

function selectFormulaCategory(category: string, localeId: SupportedLocaleId): string {
  if (localeId.toLowerCase().startsWith('zh')) {
    return CATEGORY_ZH[category] ?? category;
  }
  return category;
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
];

/** Complete alphabetically sorted built-in formula catalog (313 functions, 1:1 with `rspreadsheet-calc`). */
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
 * Merges the complete 313 built-in Excel 365 & Google Sheets function catalog with custom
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
  readonly params: readonly string[];
  /** Zero-based index into `params` currently being typed, or `-1` for zero-arg functions. */
  readonly activeParamIndex: number;
}

function splitSyntaxParams(syntax: string): readonly string[] {
  const open = syntax.indexOf('(');
  const close = syntax.lastIndexOf(')');
  if (open < 0 || close <= open + 1) return [];
  const inner = syntax.slice(open + 1, close).trim();
  if (!inner) return [];
  return inner
    .split(',')
    .map((p) => p.trim())
    .filter((p) => p.length > 0);
}

/**
 * Resolves live parameter hint metadata highlighting the active argument index while typing
 * inside `FUNC(...)`. Supports all 313 built-ins plus custom `PluginRegistry` functions.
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

  if (pluginRegistry) {
    const matches = pluginRegistry.listFunctionAutocomplete(name, localeId);
    const exact = matches.find((m) => m.name.toUpperCase() === name);
    if (exact) {
      name = exact.name;
      category = exact.category;
      summary = exact.summary;
      syntax = exact.syntax;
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

  const params = splitSyntaxParams(syntax);
  let activeParamIndex = -1;
  if (params.length > 0) {
    if (activeCall.argIndex < params.length) {
      activeParamIndex = activeCall.argIndex;
    } else {
      const last = params[params.length - 1]!;
      activeParamIndex = last.includes('...') ? params.length - 1 : params.length - 1;
    }
  }

  return {
    name,
    category,
    summary,
    syntax,
    params,
    activeParamIndex,
  };
}
