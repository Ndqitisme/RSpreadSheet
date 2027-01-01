# Function reference

All 506 functions of RSpreadsheet. Arguments in square brackets are optional, and `…` means that more of the same can follow. Separate arguments with a comma, or with a semicolon in languages that use the comma as the decimal separator; the hint shown while typing uses the right one.

Back to [Help](HELP.md). How each function was checked: [Function accuracy](FUNCTION_ACCURACY.md) *(Vietnamese)*.

- [Bitwise](#bitwise) (5)
- [Database](#database) (12)
- [Date & Time](#date--time) (25)
- [Dynamic Array](#dynamic-array) (28)
- [Engineering](#engineering) (49)
- [Financial](#financial) (55)
- [Information](#information) (21)
- [Lambda](#lambda) (8)
- [Logical](#logical) (11)
- [Lookup](#lookup) (21)
- [Math](#math) (80)
- [Statistical](#statistical) (143)
- [Text](#text) (48)

## Bitwise

| Function | Result |
|---|---|
| `BITAND(number1, number2)` | Returns a bitwise AND of two numbers |
| `BITLSHIFT(number, shift_amount)` | Returns a number shifted left by shift_amount bits |
| `BITOR(number1, number2)` | Returns a bitwise OR of two numbers |
| `BITRSHIFT(number, shift_amount)` | Returns a number shifted right by shift_amount bits |
| `BITXOR(number1, number2)` | Returns a bitwise Exclusive OR of two numbers |

## Database

| Function | Result |
|---|---|
| `DAVERAGE(database, field, criteria)` | Returns the average of selected database entries matching criteria |
| `DCOUNT(database, [field], criteria)` | Counts the cells that contain numbers in a database matching criteria |
| `DCOUNTA(database, [field], criteria)` | Counts nonblank cells in a database matching criteria |
| `DGET(database, field, criteria)` | Extracts a single record from a database matching criteria |
| `DMAX(database, field, criteria)` | Returns the maximum value from selected database entries |
| `DMIN(database, field, criteria)` | Returns the minimum value from selected database entries |
| `DPRODUCT(database, field, criteria)` | Multiplies the values in a particular field of records matching criteria |
| `DSTDEV(database, field, criteria)` | Estimates standard deviation based on a sample of selected database entries |
| `DSTDEVP(database, field, criteria)` | Calculates standard deviation based on the entire population of selected database entries |
| `DSUM(database, field, criteria)` | Adds the numbers in the field column of records in the database matching criteria |
| `DVAR(database, field, criteria)` | Estimates variance based on a sample from selected database entries |
| `DVARP(database, field, criteria)` | Calculates variance based on the entire population of selected database entries |

## Date & Time

| Function | Result |
|---|---|
| `DATE(year, month, day)` | Returns the serial number of a particular date |
| `DATEDIF(start_date, end_date, unit)` | Calculates the number of days, months, or years between two dates |
| `DATEVALUE(date_text)` | Converts a date in the form of text to a serial number |
| `DAY(serial_number)` | Converts a serial number to a day of the month |
| `DAYS(end_date, start_date)` | Returns the number of days between two dates |
| `DAYS360(start_date, end_date, [method])` | Calculates the number of days between two dates based on a 360-day year |
| `EDATE(start_date, months)` | Returns the serial number of the date indicated number of months before or after |
| `EOMONTH(start_date, months)` | Returns the serial number of the last day of the month before or after specified months |
| `HOUR(serial_number)` | Converts a serial number to an hour |
| `ISOWEEKNUM(date)` | Returns the ISO week number of the year for a given date |
| `MINUTE(serial_number)` | Converts a serial number to a minute |
| `MONTH(serial_number)` | Converts a serial number to a month |
| `NETWORKDAYS(start_date, end_date, [holidays])` | Returns the number of whole workdays between two dates |
| `NETWORKDAYS.INTL(start_date, end_date, [weekend], [holidays])` | Returns the number of whole workdays between two dates with custom weekend parameters |
| `NOW()` | Returns the serial number of the current date and time |
| `SECOND(serial_number)` | Converts a serial number to a second |
| `TIME(hour, minute, second)` | Returns the serial number of a particular time |
| `TIMEVALUE(time_text)` | Converts a time in the form of text to a serial number |
| `TODAY()` | Returns the serial number of today’s date |
| `WEEKDAY(serial_number, [return_type])` | Converts a serial number to a day of the week |
| `WEEKNUM(serial_number, [return_type])` | Converts a serial number to a number representing where the week falls numerically |
| `WORKDAY(start_date, days, [holidays])` | Returns the serial number of the date before or after a specified number of workdays |
| `WORKDAY.INTL(start_date, days, [weekend], [holidays])` | Returns the date before or after workdays with custom weekend parameters |
| `YEAR(serial_number)` | Converts a serial number to a year |
| `YEARFRAC(start_date, end_date, [basis])` | Returns the year fraction representing the number of whole days between two dates |

## Dynamic Array

| Function | Result |
|---|---|
| `ARRAYFORMULA(array_formula)` | Enables display of values returned from an array formula into multiple rows and columns |
| `CHOOSECOLS(array, col_num1, [col_num2], …)` | Returns the specified columns from an array |
| `CHOOSEROWS(array, row_num1, [row_num2], …)` | Returns the specified rows from an array |
| `DROP(array, rows, [columns])` | Excludes a specified number of rows or columns from the start or end of an array |
| `EXPAND(array, rows, [columns], [pad_with])` | Expands or pads an array to specified row and column dimensions |
| `FILTER(array, include, [if_empty])` | Filters a range of data based on criteria you define |
| `FLATTEN(range1, [range2], …)` | Flattens all values from one or more ranges into a single column |
| `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])` | Groups and aggregates rows using a summary function |
| `GROWTH(known_y’s, [known_x’s], [new_x’s], [const])` | Returns values along an exponential trend |
| `HSTACK(array1, [array2], …)` | Appends arrays horizontally and in sequence to return a larger array |
| `LINEST(known_y’s, [known_x’s], [const], [stats])` | Returns the parameters of a linear trend using least squares |
| `LOGEST(known_y’s, [known_x’s], [const], [stats])` | Returns the parameters of an exponential trend |
| `MINVERSE(array)` | Returns the inverse matrix for the matrix stored in an array |
| `PIVOTBY(row_fields, col_fields, values, function, [field_headers], …)` | Groups and aggregates data across row and column axes |
| `RANDARRAY([rows], [columns], [min], [max], [whole_number])` | Returns an array of random numbers |
| `SEQUENCE(rows, [columns], [start], [step])` | Generates a list of sequential numbers in an array |
| `SORT(array, [sort_index], [sort_order], [by_col])` | Sorts the contents of a range or array |
| `SORTBY(array, by_array1, [sort_order1], …)` | Sorts the contents of a range or array based on corresponding arrays |
| `SORTN(range, [n], [display_ties_mode], [sort_column1], [is_ascending1], …)` | Returns the first n items in a data set after performing a sort |
| `TAKE(array, rows, [columns])` | Returns a specified number of contiguous rows or columns from an array |
| `TOCOL(array, [ignore], [scan_by_column])` | Returns the array in a single column |
| `TOROW(array, [ignore], [scan_by_column])` | Returns the array in a single row |
| `TREND(known_y’s, [known_x’s], [new_x’s], [const])` | Returns values along a linear trend |
| `TRIMRANGE(range, [trim_rows], [trim_cols])` | Excludes empty rows and columns from the outer edges of a range |
| `UNIQUE(array, [by_col], [exactly_once])` | Returns a list of unique values in a list or range |
| `VSTACK(array1, [array2], …)` | Appends arrays vertically and in sequence to return a larger array |
| `WRAPCOLS(vector, wrap_count, [pad_with])` | Wraps the provided row or column of values by columns after a specified number of elements |
| `WRAPROWS(vector, wrap_count, [pad_with])` | Wraps the provided row or column of values by rows after a specified number of elements |

## Engineering

| Function | Result |
|---|---|
| `BESSELI(x, n)` | Returns the modified Bessel function In(x) |
| `BESSELJ(x, n)` | Returns the Bessel function Jn(x) |
| `BESSELK(x, n)` | Returns the modified Bessel function Kn(x) |
| `BESSELY(x, n)` | Returns the Bessel function Yn(x) |
| `BIN2DEC(number)` | Converts a binary number to decimal |
| `BIN2HEX(number, [places])` | Converts a binary number to hexadecimal |
| `BIN2OCT(number, [places])` | Converts a binary number to octal |
| `COMPLEX(real_num, i_num, [suffix])` | Converts real and imaginary coefficients into a complex number |
| `CONVERT(number, from_unit, to_unit)` | Converts a number from one measurement system to another |
| `DEC2BIN(number, [places])` | Converts a decimal number to binary |
| `DEC2HEX(number, [places])` | Converts a decimal number to hexadecimal |
| `DEC2OCT(number, [places])` | Converts a decimal number to octal |
| `DELTA(number1, [number2])` | Tests whether two values are equal |
| `ERF(lower_limit, [upper_limit])` | Returns the error function integrated between lower and upper limits |
| `ERF.PRECISE(x)` | Returns the error function integrated between 0 and x |
| `ERFC(x)` | Returns the complementary error function integrated from x to infinity |
| `ERFC.PRECISE(x)` | Returns the complementary ERF function integrated between x and infinity |
| `GESTEP(number, [step])` | Tests whether a number is greater than a threshold value |
| `HEX2BIN(number, [places])` | Converts a hexadecimal number to binary |
| `HEX2DEC(number)` | Converts a hexadecimal number to decimal |
| `HEX2OCT(number, [places])` | Converts a hexadecimal number to octal |
| `IMABS(inumber)` | Returns the absolute value (modulus) of a complex number |
| `IMAGINARY(inumber)` | Returns the imaginary coefficient of a complex number |
| `IMARGUMENT(inumber)` | Returns the argument theta, an angle expressed in radians |
| `IMCONJUGATE(inumber)` | Returns the complex conjugate of a complex number |
| `IMCOS(inumber)` | Returns the cosine of a complex number |
| `IMCOSH(inumber)` | Returns the hyperbolic cosine of a complex number |
| `IMCOT(inumber)` | Returns the cotangent of a complex number |
| `IMCSC(inumber)` | Returns the cosecant of a complex number |
| `IMCSCH(inumber)` | Returns the hyperbolic cosecant of a complex number |
| `IMDIV(inumber1, inumber2)` | Returns the quotient of two complex numbers |
| `IMEXP(inumber)` | Returns the exponential of a complex number |
| `IMLN(inumber)` | Returns the natural logarithm of a complex number |
| `IMLOG10(inumber)` | Returns the base-10 logarithm of a complex number |
| `IMLOG2(inumber)` | Returns the base-2 logarithm of a complex number |
| `IMPOWER(inumber, number)` | Returns a complex number raised to a real power |
| `IMPRODUCT(inumber1, [inumber2], …)` | Returns the product of complex numbers |
| `IMREAL(inumber)` | Returns the real coefficient of a complex number |
| `IMSEC(inumber)` | Returns the secant of a complex number |
| `IMSECH(inumber)` | Returns the hyperbolic secant of a complex number |
| `IMSIN(inumber)` | Returns the sine of a complex number |
| `IMSINH(inumber)` | Returns the hyperbolic sine of a complex number |
| `IMSQRT(inumber)` | Returns the square root of a complex number |
| `IMSUB(inumber1, inumber2)` | Returns the difference between two complex numbers |
| `IMSUM(inumber1, [inumber2], …)` | Returns the sum of complex numbers |
| `IMTAN(inumber)` | Returns the tangent of a complex number |
| `OCT2BIN(number, [places])` | Converts an octal number to binary |
| `OCT2DEC(number)` | Converts an octal number to decimal |
| `OCT2HEX(number, [places])` | Converts an octal number to hexadecimal |

## Financial

| Function | Result |
|---|---|
| `ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])` | Returns the accrued interest for a security that pays periodic interest |
| `ACCRINTM(issue, settlement, rate, par, [basis])` | Returns the accrued interest for a security that pays interest at maturity |
| `AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis])` | Returns the depreciation for each accounting period using a depreciation coefficient |
| `AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis])` | Returns the depreciation for each accounting period using linear depreciation |
| `COUPDAYBS(settlement, maturity, frequency, [basis])` | Returns the number of days from the beginning of the coupon period to the settlement date |
| `COUPDAYS(settlement, maturity, frequency, [basis])` | Returns the number of days in the coupon period that contains the settlement date |
| `COUPDAYSNC(settlement, maturity, frequency, [basis])` | Returns the number of days from the settlement date to the next coupon date |
| `COUPNCD(settlement, maturity, frequency, [basis])` | Returns the next coupon date after the settlement date |
| `COUPNUM(settlement, maturity, frequency, [basis])` | Returns the number of coupons payable between the settlement date and maturity date |
| `COUPPCD(settlement, maturity, frequency, [basis])` | Returns the previous coupon date before the settlement date |
| `CUMIPMT(rate, nper, pv, start_period, end_period, type)` | Returns the cumulative interest paid between two periods |
| `CUMPRINC(rate, nper, pv, start_period, end_period, type)` | Returns the cumulative principal paid on a loan between two periods |
| `DB(cost, salvage, life, period, [month])` | Returns the depreciation of an asset using the fixed-declining balance method |
| `DDB(cost, salvage, life, period, [factor])` | Returns the depreciation of an asset using the double-declining balance method |
| `DISC(settlement, maturity, pr, redemption, [basis])` | Returns the discount rate for a security |
| `DOLLARDE(fractional_dollar, fraction)` | Converts a dollar price expressed as a fraction into a decimal number |
| `DOLLARFR(decimal_dollar, fraction)` | Converts a dollar price expressed as a decimal number into a fraction |
| `DURATION(settlement, maturity, coupon, yld, frequency, [basis])` | Returns the annual Macaulay duration of a security with periodic interest payments |
| `EFFECT(nominal_rate, npery)` | Returns the effective annual interest rate |
| `FV(rate, nper, pmt, [pv], [type])` | Returns the future value of an investment |
| `FVSCHEDULE(principal, schedule)` | Returns the future value of an initial principal after applying compound interest rates |
| `INTRATE(settlement, maturity, investment, redemption, [basis])` | Returns the interest rate for a fully invested security |
| `IPMT(rate, per, nper, pv, [fv], [type])` | Returns the interest payment for an investment for a given period |
| `IRR(values, [guess])` | Returns the internal rate of return for a series of cash flows |
| `ISPMT(rate, per, nper, pv)` | Calculates the interest paid during a specific period of an investment |
| `MDURATION(settlement, maturity, coupon, yld, frequency, [basis])` | Returns the modified Macaulay duration for a security with an assumed par value of 100 |
| `MIRR(values, finance_rate, reinvest_rate)` | Returns the modified internal rate of return |
| `NOMINAL(effect_rate, npery)` | Returns the annual nominal interest rate |
| `NPER(rate, pmt, pv, [fv], [type])` | Returns the number of periods for an investment |
| `NPV(rate, value1, [value2], …)` | Returns the net present value of an investment based on periodic cash flows |
| `ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis])` | Returns the price per $100 face value of a security with an odd first period |
| `ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis])` | Returns the yield of a security with an odd first period |
| `ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis])` | Returns the price per $100 face value of a security with an odd last period |
| `ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis])` | Returns the yield of a security with an odd last period |
| `PDURATION(rate, pv, fv)` | Returns the number of periods required by an investment to reach a specified value |
| `PMT(rate, nper, pv, [fv], [type])` | Returns the periodic payment for an annuity |
| `PPMT(rate, per, nper, pv, [fv], [type])` | Returns the payment on the principal for an investment for a given period |
| `PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis])` | Returns the price per $100 face value of a security that pays periodic interest |
| `PRICEDISC(settlement, maturity, discount, redemption, [basis])` | Returns the price per $100 face value of a discounted security |
| `PRICEMAT(settlement, maturity, issue, rate, yld, [basis])` | Returns the price per $100 face value of a security that pays interest at maturity |
| `PV(rate, nper, pmt, [fv], [type])` | Returns the present value of an investment |
| `RATE(nper, pmt, pv, [fv], [type], [guess])` | Returns the interest rate per period of an annuity |
| `RECEIVED(settlement, maturity, investment, discount, [basis])` | Returns the amount received at maturity for a fully invested security |
| `RRI(nper, pv, fv)` | Returns an equivalent interest rate for the growth of an investment |
| `SLN(cost, salvage, life)` | Returns the straight-line depreciation of an asset for one period |
| `SYD(cost, salvage, life, per)` | Returns the sum-of-years’ digits depreciation of an asset |
| `TBILLEQ(settlement, maturity, discount)` | Returns the bond-equivalent yield for a Treasury bill |
| `TBILLPRICE(settlement, maturity, discount)` | Returns the price per $100 face value for a Treasury bill |
| `TBILLYIELD(settlement, maturity, pr)` | Returns the yield for a Treasury bill |
| `VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch])` | Returns the depreciation of an asset for a specified or partial period using variable declining balance |
| `XIRR(values, dates, [guess])` | Returns the internal rate of return for a schedule of non-periodic cash flows |
| `XNPV(rate, values, dates)` | Returns the net present value for a schedule of non-periodic cash flows |
| `YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis])` | Returns the yield on a security that pays periodic interest |
| `YIELDDISC(settlement, maturity, pr, redemption, [basis])` | Returns the annual yield for a discounted security |
| `YIELDMAT(settlement, maturity, issue, rate, pr, [basis])` | Returns the annual yield of a security that pays interest at maturity |

## Information

| Function | Result |
|---|---|
| `CELL(info_type, [reference])` | Returns information about the formatting, location, or contents of a cell |
| `ERROR.TYPE(error_val)` | Returns a number corresponding to an error type |
| `INFO(type_text)` | Returns information about the current operating environment |
| `ISBLANK(value)` | Returns TRUE if the value is blank |
| `ISERR(value)` | Returns TRUE if the value is any error value except #N/A |
| `ISERROR(value)` | Returns TRUE if the value is any error value |
| `ISEVEN(number)` | Returns TRUE if the number is even |
| `ISFORMULA(reference)` | Returns TRUE if there is a reference to a cell that contains a formula |
| `ISLOGICAL(value)` | Returns TRUE if the value is a logical value |
| `ISNA(value)` | Returns TRUE if the value is the #N/A error value |
| `ISNONTEXT(value)` | Returns TRUE if the value is not text |
| `ISNUMBER(value)` | Returns TRUE if the value is a number |
| `ISODD(number)` | Returns TRUE if the number is odd |
| `ISOMITTED(argument)` | Checks whether the value in a LAMBDA is missing |
| `ISREF(value)` | Returns TRUE if the value is a reference |
| `ISTEXT(value)` | Returns TRUE if the value is text |
| `N(value)` | Returns a value converted to a number |
| `NA()` | Returns the error value #N/A |
| `SHEET([value])` | Returns the sheet number of the referenced sheet |
| `SHEETS([reference])` | Returns the number of sheets in a reference |
| `TYPE(value)` | Returns a number indicating the data type of a value |

## Lambda

| Function | Result |
|---|---|
| `BYCOL(array, lambda)` | Applies a LAMBDA to each column and returns an array of the results |
| `BYROW(array, lambda)` | Applies a LAMBDA to each row and returns an array of the results |
| `LAMBDA([parameter1, …], calculation)` | Creates a custom, reusable function value |
| `LET(name1, name_value1, calculation_or_name2, …)` | Assigns names to calculation results inside a formula |
| `MAKEARRAY(rows, cols, lambda)` | Returns a calculated array of a specified row and column size by applying a LAMBDA |
| `MAP(array1, [array2, …], lambda)` | Returns an array formed by mapping each value in the array(s) via a LAMBDA |
| `REDUCE([initial_value], array, lambda)` | Reduces an array to an accumulated value by applying a LAMBDA |
| `SCAN([initial_value], array, lambda)` | Scans an array by applying a LAMBDA and returns each intermediate value |

## Logical

| Function | Result |
|---|---|
| `AND(logical1, [logical2], …)` | Returns TRUE if all of its arguments are TRUE |
| `FALSE()` | Returns the logical value FALSE |
| `IF(logical_test, value_if_true, [value_if_false])` | Checks a condition and returns one value if TRUE and another if FALSE |
| `IFERROR(value, value_if_error)` | Returns fallback value if expression evaluates to an error |
| `IFNA(value, value_if_na)` | Returns fallback value if expression evaluates to #N/A |
| `IFS(test1, value1, [test2, value2], …)` | Checks multiple conditions and returns the first matching value |
| `NOT(logical)` | Reverses the logic of its argument |
| `OR(logical1, [logical2], …)` | Returns TRUE if any argument is TRUE |
| `SWITCH(expression, value1, result1, [default_or_value2, …])` | Evaluates an expression against a list of values and returns matching result |
| `TRUE()` | Returns the logical value TRUE |
| `XOR(logical1, [logical2], …)` | Returns a logical Exclusive OR of all arguments |

## Lookup

| Function | Result |
|---|---|
| `ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])` | Returns a reference as text to a single cell in a worksheet |
| `ANCHORARRAY(reference)` | Returns the entire dynamic spill array from an anchor cell |
| `AREAS(reference)` | Returns the number of areas in a reference |
| `CHOOSE(index_num, value1, [value2], …)` | Chooses a value from a list of values |
| `COLUMN([reference])` | Returns the column number of a reference |
| `COLUMNS(array)` | Returns the number of columns in a reference |
| `FORMULATEXT(reference)` | Returns the formula at the given reference as text |
| `HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])` | Looks in the top row of an array and returns the value of the indicated cell |
| `HYPERLINK(link_location, [friendly_name])` | Creates a shortcut or jump that opens a link or workbook location |
| `INDEX(array, row_num, [column_num])` | Returns a value at the intersection of row and column |
| `INDIRECT(ref_text, [a1])` | Returns a reference indicated by a text value |
| `LOOKUP(lookup_value, lookup_vector, [result_vector])` | Looks up values in a vector or array |
| `MATCH(lookup_value, lookup_array, [match_type])` | Returns the relative position of an item in a range |
| `OFFSET(reference, rows, cols, [height], [width])` | Returns a reference offset from a given reference |
| `ROW([reference])` | Returns the row number of a reference |
| `ROWS(array)` | Returns the number of rows in a reference |
| `SINGLE(value)` | Performs implicit intersection to return a single value |
| `TRANSPOSE(array)` | Returns the transpose of an array |
| `VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])` | Looks for a value in the leftmost column of a table |
| `XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])` | Searches a range or array and returns corresponding item (supports match_mode=3 regex) |
| `XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])` | Returns the relative position of an item in an array (supports match_mode=3 regex) |

## Math

| Function | Result |
|---|---|
| `ABS(number)` | Returns the absolute value of a number |
| `ACOS(number)` | Returns the arccosine of a number in radians |
| `ACOSH(number)` | Returns the inverse hyperbolic cosine of a number |
| `ACOT(number)` | Returns the arccotangent of a number in radians |
| `ACOTH(number)` | Returns the hyperbolic arccotangent of a number |
| `AGGREGATE(function_num, options, ref1, [ref2], …)` | Returns an aggregate in a list or database, optionally ignoring errors or hidden rows |
| `ARABIC(text)` | Converts a Roman numeral to an Arabic number |
| `ASIN(number)` | Returns the arcsine of a number in radians |
| `ASINH(number)` | Returns the inverse hyperbolic sine of a number |
| `ATAN(number)` | Returns the arctangent of a number in radians |
| `ATAN2(x_num, y_num)` | Returns the arctangent from x- and y-coordinates |
| `ATANH(number)` | Returns the inverse hyperbolic tangent of a number |
| `BASE(number, radix, [min_length])` | Converts a number into a text representation with the given radix |
| `CEILING(number, significance)` | Rounds a number up to the nearest multiple of significance |
| `CEILING.MATH(number, [significance], [mode])` | Rounds a number up to the nearest integer or multiple of significance |
| `CEILING.PRECISE(number, [significance])` | Rounds a number up to the nearest multiple regardless of sign |
| `COMBIN(number, number_chosen)` | Returns the number of combinations for a given number of items |
| `COMBINA(number, number_chosen)` | Returns the number of combinations with repetitions |
| `COS(number)` | Returns the cosine of an angle in radians |
| `COSH(number)` | Returns the hyperbolic cosine of a number |
| `COT(number)` | Returns the cotangent of an angle in radians |
| `COTH(number)` | Returns the hyperbolic cotangent of a number |
| `CSC(number)` | Returns the cosecant of an angle in radians |
| `CSCH(number)` | Returns the hyperbolic cosecant of a number |
| `DECIMAL(text, radix)` | Converts a text representation of a number in a given base into decimal |
| `DEGREES(angle)` | Converts radians into degrees |
| `ECMA.CEILING(number, significance)` | Rounds a number up to the nearest integer or multiple of significance |
| `EVEN(number)` | Rounds a number away from zero to the nearest even integer |
| `EXP(number)` | Returns e raised to the power of a given number |
| `FACT(number)` | Returns the factorial of a number |
| `FACTDOUBLE(number)` | Returns the double factorial of a number |
| `FLOOR(number, significance)` | Rounds a number down toward zero to the nearest multiple |
| `FLOOR.MATH(number, [significance], [mode])` | Rounds a number down to the nearest integer or multiple of significance |
| `FLOOR.PRECISE(number, [significance])` | Rounds a number down to the nearest multiple regardless of sign |
| `GCD(number1, [number2], …)` | Returns the greatest common divisor |
| `INT(number)` | Rounds a number down to the nearest integer |
| `ISO.CEILING(number, [significance])` | Returns a number rounded up to the nearest integer or multiple of significance |
| `LCM(number1, [number2], …)` | Returns the least common multiple |
| `LN(number)` | Returns the natural logarithm of a number |
| `LOG(number, [base])` | Returns the logarithm of a number to a specified base |
| `LOG10(number)` | Returns the base-10 logarithm of a number |
| `MDETERM(array)` | Returns the matrix determinant of an array |
| `MMULT(array1, array2)` | Returns the matrix product of two arrays |
| `MOD(number, divisor)` | Returns the remainder from division |
| `MROUND(number, multiple)` | Returns a number rounded to the desired multiple |
| `MULTINOMIAL(number1, [number2], …)` | Returns the multinomial of a set of numbers |
| `MUNIT(dimension)` | Returns the unit matrix for the specified dimension |
| `ODD(number)` | Rounds a number away from zero to the nearest odd integer |
| `PERCENTOF(data_subset, data_all)` | Calculates the percentage that a subset makes up of a total |
| `PI()` | Returns the mathematical constant Pi |
| `POWER(number, power)` | Returns the result of a number raised to a power |
| `PRODUCT(number1, [number2], …)` | Multiplies its arguments |
| `QUOTIENT(numerator, denominator)` | Returns the integer portion of a division |
| `RADIANS(angle)` | Converts degrees to radians |
| `RAND()` | Returns a random number between 0 and 1 |
| `RANDBETWEEN(bottom, top)` | Returns a random integer between the numbers you specify |
| `ROMAN(number, [form])` | Converts an Arabic numeral to Roman as text |
| `ROUND(number, num_digits)` | Rounds a number to a specified number of digits |
| `ROUNDDOWN(number, num_digits)` | Rounds a number down, toward zero |
| `ROUNDUP(number, num_digits)` | Rounds a number up, away from zero |
| `SEC(number)` | Returns the secant of an angle in radians |
| `SECH(number)` | Returns the hyperbolic secant of an angle |
| `SERIESSUM(x, n, m, coefficients)` | Returns the sum of a power series based on the formula |
| `SIGN(number)` | Returns the sign of a number |
| `SIN(number)` | Returns the sine of the given angle in radians |
| `SINH(number)` | Returns the hyperbolic sine of a number |
| `SQRT(number)` | Returns a positive square root |
| `SQRTPI(number)` | Returns the square root of (number * Pi) |
| `SUBTOTAL(function_num, ref1, [ref2], …)` | Returns a subtotal in a list or database |
| `SUM(number1, [number2], …)` | Adds all numbers in a range of cells |
| `SUMIF(range, criteria, [sum_range])` | Adds the cells specified by a given criteria |
| `SUMIFS(sum_range, criteria_range1, criteria1, …)` | Adds cells specified by a given set of conditions |
| `SUMPRODUCT(array1, [array2], …)` | Returns the sum of the products of corresponding array components |
| `SUMSQ(number1, [number2], …)` | Returns the sum of the squares of the arguments |
| `SUMX2MY2(array_x, array_y)` | Returns the sum of the difference of squares of corresponding values in two arrays |
| `SUMX2PY2(array_x, array_y)` | Returns the sum of the sum of squares of corresponding values in two arrays |
| `SUMXMY2(array_x, array_y)` | Returns the sum of squares of differences of corresponding values in two arrays |
| `TAN(number)` | Returns the tangent of an angle in radians |
| `TANH(number)` | Returns the hyperbolic tangent of a number |
| `TRUNC(number, [num_digits])` | Truncates a number to an integer or specified precision |

## Statistical

| Function | Result |
|---|---|
| `AVEDEV(number1, [number2], …)` | Returns the average of the absolute deviations of data points from their mean |
| `AVERAGE(number1, [number2], …)` | Returns the arithmetic mean of numeric arguments |
| `AVERAGEA(value1, [value2], …)` | Returns the average of arguments including numbers, text, and logical values |
| `AVERAGEIF(range, criteria, [average_range])` | Returns the average of all cells in a range that meet a given criteria |
| `AVERAGEIFS(avg_range, criteria_range1, criteria1, …)` | Returns the average of cells meeting multiple criteria |
| `BETA.DIST(x, alpha, beta, cumulative, [A], [B])` | Returns the beta cumulative distribution or probability density function |
| `BETA.INV(probability, alpha, beta, [A], [B])` | Returns the inverse of the cumulative distribution function for a specified beta distribution |
| `BETADIST(x, alpha, beta, [A], [B])` | Returns the beta cumulative distribution function (compatibility) |
| `BETAINV(probability, alpha, beta, [A], [B])` | Returns the inverse of the beta cumulative distribution function (compatibility) |
| `BINOM.DIST(number_s, trials, probability_s, cumulative)` | Returns the individual term binomial distribution probability |
| `BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2])` | Returns the probability of a trial result using a binomial distribution range |
| `BINOM.INV(trials, probability_s, alpha)` | Returns the smallest value for which the cumulative binomial distribution is greater than or equal to a criterion |
| `BINOMDIST(number_s, trials, probability_s, cumulative)` | Returns the individual term binomial distribution probability (compatibility) |
| `CHIDIST(x, deg_freedom)` | Returns the right-tailed probability of the chi-squared distribution (compatibility) |
| `CHIINV(probability, deg_freedom)` | Returns the inverse of the right-tailed probability of the chi-squared distribution |
| `CHISQ.DIST(x, deg_freedom, cumulative)` | Returns the left-tailed probability of the chi-squared distribution |
| `CHISQ.DIST.RT(x, deg_freedom)` | Returns the right-tailed probability of the chi-squared distribution |
| `CHISQ.INV(probability, deg_freedom)` | Returns the inverse of the left-tailed probability of the chi-squared distribution |
| `CHISQ.INV.RT(probability, deg_freedom)` | Returns the inverse of the right-tailed probability of the chi-squared distribution |
| `CHISQ.TEST(actual_range, expected_range)` | Returns the test for independence using the chi-squared distribution |
| `CHITEST(actual_range, expected_range)` | Returns the test for independence (compatibility) |
| `CONFIDENCE(alpha, standard_dev, size)` | Returns the confidence interval for a population mean using a normal distribution |
| `CONFIDENCE.NORM(alpha, standard_dev, size)` | Returns the confidence interval for a population mean using a normal distribution |
| `CONFIDENCE.T(alpha, standard_dev, size)` | Returns the confidence interval for a population mean using a Student’s t distribution |
| `CORREL(array1, array2)` | Returns the correlation coefficient between two data sets |
| `COUNT(value1, [value2], …)` | Counts the number of cells that contain numbers |
| `COUNTA(value1, [value2], …)` | Counts the number of non-empty cells |
| `COUNTBLANK(range)` | Counts the number of blank cells within a range |
| `COUNTIF(range, criteria)` | Counts the number of cells within a range that meet a criterion |
| `COUNTIFS(criteria_range1, criteria1, …)` | Counts cells meeting multiple criteria |
| `COUNTUNIQUE(value1, [value2], …)` | Counts the number of unique values in a list of values and ranges |
| `COUNTUNIQUEIFS(count_range, criteria_range1, criteria1, …)` | Counts the number of unique values meeting multiple criteria |
| `COVAR(array1, array2)` | Returns population covariance (compatibility) |
| `COVARIANCE.P(array1, array2)` | Returns population covariance |
| `COVARIANCE.S(array1, array2)` | Returns sample covariance |
| `CRITBINOM(trials, probability_s, alpha)` | Returns the smallest value for which the cumulative binomial distribution reaches criterion |
| `DEVSQ(number1, [number2], …)` | Returns the sum of squares of deviations |
| `EXPON.DIST(x, lambda, cumulative)` | Returns the exponential distribution |
| `EXPONDIST(x, lambda, cumulative)` | Returns the exponential distribution (compatibility) |
| `F.DIST(x, deg_freedom1, deg_freedom2, cumulative)` | Returns the left-tailed F probability distribution |
| `F.DIST.RT(x, deg_freedom1, deg_freedom2)` | Returns the right-tailed F probability distribution |
| `F.INV(probability, deg_freedom1, deg_freedom2)` | Returns the inverse of the left-tailed F probability distribution |
| `F.INV.RT(probability, deg_freedom1, deg_freedom2)` | Returns the inverse of the right-tailed F probability distribution |
| `F.TEST(array1, array2)` | Returns the result of an F-test comparing variances of two arrays |
| `FDIST(x, deg_freedom1, deg_freedom2)` | Returns the right-tailed F probability distribution (compatibility) |
| `FINV(probability, deg_freedom1, deg_freedom2)` | Returns the inverse of the right-tailed F probability distribution (compatibility) |
| `FISHER(x)` | Returns the Fisher transformation at x |
| `FISHERINV(y)` | Returns the inverse of the Fisher transformation |
| `FORECAST(x, known_y_s, known_x_s)` | Returns a value along a linear trend |
| `FORECAST.LINEAR(x, known_y_s, known_x_s)` | Returns a future value based on existing values using linear regression |
| `FREQUENCY(data_array, bins_array)` | Calculates how often values occur within a range of values and returns a vertical array |
| `FTEST(array1, array2)` | Returns the result of an F-test (compatibility) |
| `GAMMA(number)` | Returns the Gamma function value |
| `GAMMA.DIST(x, alpha, beta, cumulative)` | Returns the gamma distribution |
| `GAMMA.INV(probability, alpha, beta)` | Returns the inverse of the gamma cumulative distribution |
| `GAMMADIST(x, alpha, beta, cumulative)` | Returns the gamma distribution (compatibility) |
| `GAMMAINV(probability, alpha, beta)` | Returns the inverse of the gamma cumulative distribution (compatibility) |
| `GAMMALN(x)` | Returns the natural logarithm of the gamma function |
| `GAMMALN.PRECISE(x)` | Returns the natural logarithm of the gamma function (precise) |
| `GAUSS(z)` | Returns 0.5 less than the standard normal cumulative distribution |
| `GEOMEAN(number1, [number2], …)` | Returns the geometric mean |
| `HARMEAN(number1, [number2], …)` | Returns the harmonic mean |
| `HYPGEOM.DIST(sample_s, number_sample, population_s, number_pop, cumulative)` | Returns the hypergeometric distribution |
| `HYPGEOMDIST(sample_s, number_sample, population_s, number_pop)` | Returns the hypergeometric distribution probability (compatibility) |
| `INTERCEPT(known_y_s, known_x_s)` | Returns the intercept of the linear regression line |
| `KURT(number1, [number2], …)` | Returns the kurtosis of a data set |
| `LARGE(array, k)` | Returns the k-th largest value in a data set |
| `LOGINV(probability, mean, standard_dev)` | Returns the inverse of the lognormal cumulative distribution (compatibility) |
| `LOGNORM.DIST(x, mean, standard_dev, cumulative)` | Returns the lognormal distribution of x |
| `LOGNORM.INV(probability, mean, standard_dev)` | Returns the inverse of the lognormal cumulative distribution |
| `LOGNORMDIST(x, mean, standard_dev)` | Returns the cumulative lognormal distribution (compatibility) |
| `MAX(number1, [number2], …)` | Returns the largest number in a set of values |
| `MAXA(value1, [value2], …)` | Returns the maximum value including numbers, text, and logical values |
| `MAXIFS(max_range, criteria_range1, criteria1, …)` | Returns the maximum value among cells specified by conditions |
| `MEDIAN(number1, [number2], …)` | Returns the median of the given numbers |
| `MIN(number1, [number2], …)` | Returns the smallest number in a set of values |
| `MINA(value1, [value2], …)` | Returns the smallest value including numbers, text, and logical values |
| `MINIFS(min_range, criteria_range1, criteria1, …)` | Returns the minimum value among cells specified by conditions |
| `MODE(number1, [number2], …)` | Returns the most common value in a data set |
| `MODE.MULT(number1, [number2], …)` | Returns a vertical array of the most frequently occurring values |
| `MODE.SNGL(number1, [number2], …)` | Returns the most frequently occurring value in an array or range |
| `NEGBINOM.DIST(number_f, number_s, probability_s, cumulative)` | Returns the negative binomial distribution |
| `NEGBINOMDIST(number_f, number_s, probability_s)` | Returns the negative binomial distribution (compatibility) |
| `NORM.DIST(x, mean, standard_dev, cumulative)` | Returns the normal cumulative distribution |
| `NORM.INV(probability, mean, standard_dev)` | Returns the inverse of the normal cumulative distribution |
| `NORM.S.DIST(z, cumulative)` | Returns the standard normal distribution |
| `NORM.S.INV(probability)` | Returns the inverse of the standard normal cumulative distribution |
| `NORMDIST(x, mean, standard_dev, cumulative)` | Returns the normal distribution (compatibility) |
| `NORMINV(probability, mean, standard_dev)` | Returns the inverse of the normal cumulative distribution (compatibility) |
| `NORMSDIST(z)` | Returns the standard normal cumulative distribution (compatibility) |
| `NORMSINV(probability)` | Returns the inverse of the standard normal cumulative distribution (compatibility) |
| `PEARSON(array1, array2)` | Returns the Pearson product moment correlation coefficient |
| `PERCENTILE(array, k)` | Returns the k-th percentile of values in a range |
| `PERCENTILE.EXC(array, k)` | Returns the k-th percentile of values excluding 0 and 1 |
| `PERCENTILE.INC(array, k)` | Returns the k-th percentile of values including 0 and 1 |
| `PERCENTRANK(array, x, [significance])` | Returns the percentage rank of a value in a data set (compatibility) |
| `PERCENTRANK.EXC(array, x, [significance])` | Returns the rank of a value in a data set as a percentage (0..1, exclusive) |
| `PERCENTRANK.INC(array, x, [significance])` | Returns the rank of a value in a data set as a percentage (0..1, inclusive) |
| `PERMUT(number, number_chosen)` | Returns the number of permutations for a given number of objects |
| `PERMUTATIONA(number, number_chosen)` | Returns the number of permutations with repetitions |
| `PHI(x)` | Returns the value of the density function for a standard normal distribution |
| `POISSON(x, mean, cumulative)` | Returns the Poisson distribution (compatibility) |
| `POISSON.DIST(x, mean, cumulative)` | Returns the Poisson distribution |
| `PROB(x_range, prob_range, lower_limit, [upper_limit])` | Returns the probability that values in a range are between two limits |
| `QUARTILE(array, quart)` | Returns the quartile of a data set |
| `QUARTILE.EXC(array, quart)` | Returns the quartile of a data set based on exclusive percentiles |
| `QUARTILE.INC(array, quart)` | Returns the quartile of a data set based on inclusive percentiles |
| `RANK(number, ref, [order])` | Returns the rank of a number in a list of numbers |
| `RANK.AVG(number, ref, [order])` | Returns the rank of a number, averaging ties |
| `RANK.EQ(number, ref, [order])` | Returns the rank of a number, giving top rank to ties |
| `RSQ(known_y_s, known_x_s)` | Returns the square of the Pearson product moment correlation coefficient |
| `SKEW(number1, [number2], …)` | Returns the skewness of a distribution |
| `SKEW.P(number1, [number2], …)` | Returns the skewness of a distribution based on a population |
| `SLOPE(known_y_s, known_x_s)` | Returns the slope of the linear regression line |
| `SMALL(array, k)` | Returns the k-th smallest value in a data set |
| `STANDARDIZE(x, mean, standard_dev)` | Returns a normalized value from a distribution characterized by mean and standard deviation |
| `STDEV(number1, [number2], …)` | Estimates standard deviation based on a sample |
| `STDEV.P(number1, [number2], …)` | Calculates standard deviation based on the entire population |
| `STDEV.S(number1, [number2], …)` | Estimates standard deviation based on a sample |
| `STDEVA(value1, [value2], …)` | Estimates standard deviation based on a sample, including numbers, text, and logical values |
| `STDEVP(number1, [number2], …)` | Calculates standard deviation based on the entire population |
| `STDEVPA(value1, [value2], …)` | Calculates standard deviation based on the entire population, including text and logical values |
| `STEYX(known_y_s, known_x_s)` | Returns the standard error of the predicted y-value for each x |
| `T.DIST(x, deg_freedom, cumulative)` | Returns the left-tailed Student’s t-distribution |
| `T.DIST.2T(x, deg_freedom)` | Returns the two-tailed Student’s t-distribution |
| `T.DIST.RT(x, deg_freedom)` | Returns the right-tailed Student’s t-distribution |
| `T.INV(probability, deg_freedom)` | Returns the left-tailed inverse of the Student’s t-distribution |
| `T.INV.2T(probability, deg_freedom)` | Returns the two-tailed inverse of the Student’s t-distribution |
| `T.TEST(array1, array2, tails, type)` | Returns the probability associated with a Student’s t-test |
| `TDIST(x, deg_freedom, tails)` | Returns the Student’s t-distribution (compatibility) |
| `TINV(probability, deg_freedom)` | Returns the two-tailed inverse of the Student’s t-distribution (compatibility) |
| `TRIMMEAN(array, percent)` | Returns the mean of the interior of a data set |
| `TTEST(array1, array2, tails, type)` | Returns the probability associated with a Student’s t-test (compatibility) |
| `VAR(number1, [number2], …)` | Estimates variance based on a sample |
| `VAR.P(number1, [number2], …)` | Calculates variance based on the entire population |
| `VAR.S(number1, [number2], …)` | Estimates variance based on a sample |
| `VARA(value1, [value2], …)` | Estimates variance based on a sample, including numbers, text, and logical values |
| `VARP(number1, [number2], …)` | Calculates variance based on the entire population |
| `VARPA(value1, [value2], …)` | Calculates variance based on the entire population, including text and logical values |
| `WEIBULL(x, alpha, beta, cumulative)` | Returns the Weibull distribution (compatibility) |
| `WEIBULL.DIST(x, alpha, beta, cumulative)` | Returns the Weibull distribution |
| `Z.TEST(array, x, [sigma])` | Returns the one-tailed probability-value of a z-test |
| `ZTEST(array, x, [sigma])` | Returns the one-tailed probability-value of a z-test (compatibility) |

## Text

| Function | Result |
|---|---|
| `ARRAYTOTEXT(array, [format])` | Returns an array of text values from any specified range |
| `ASC(text)` | Changes full-width characters within a character string to half-width characters |
| `CHAR(number)` | Returns the character specified by the code number |
| `CLEAN(text)` | Removes all nonprintable characters from text |
| `CODE(text)` | Returns a numeric code for the first character in a text string |
| `CONCAT(text1, [text2], …)` | Combines the text from multiple ranges or strings |
| `CONCATENATE(text1, [text2], …)` | Joins several text items into one text item |
| `DOLLAR(number, [decimals])` | Converts a number to text using currency format |
| `ENCODEURL(text)` | Returns a URL-encoded string |
| `EXACT(text1, text2)` | Checks to see if two text values are identical |
| `FIND(find_text, within_text, [start_num])` | Finds one text value within another (case-sensitive) |
| `FINDB(find_text, within_text, [start_num])` | Finds one text value within another (case-sensitive) using byte positions |
| `FIXED(number, [decimals], [no_commas])` | Formats a number as text with a fixed number of decimals |
| `JOIN(delimiter, value_or_array1, [value_or_array2], …)` | Concatenates the elements of one or more arrays using a specified delimiter |
| `LEFT(text, [num_chars])` | Returns the leftmost characters from a text value |
| `LEFTB(text, [num_bytes])` | Returns the leftmost characters based on byte count |
| `LEN(text)` | Returns the number of characters in a text string |
| `LENB(text)` | Returns the number of bytes used to represent the characters in a text string |
| `LOWER(text)` | Converts text to lowercase |
| `MID(text, start_num, num_chars)` | Returns a specific number of characters from a text string starting at start_num |
| `MIDB(text, start_num, num_bytes)` | Returns characters from a text string based on byte position and count |
| `NUMBERVALUE(text, [decimal_separator], [group_separator])` | Converts text to number in a locale-independent manner |
| `PROPER(text)` | Capitalizes the first letter in each word of a text value |
| `REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])` | Extracts strings within text that match a regex pattern |
| `REGEXMATCH(text, regular_expression)` | Whether a piece of text matches a regular expression |
| `REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])` | Replaces strings within text that match a regex pattern |
| `REGEXTEST(text, pattern, [case_sensitivity])` | Tests whether any part of text matches a regex pattern |
| `REPLACE(old_text, start_num, num_chars, new_text)` | Replaces characters within text |
| `REPLACEB(old_text, start_num, num_bytes, new_text)` | Replaces characters within text based on byte count |
| `REPT(text, number_times)` | Repeats text a given number of times |
| `RIGHT(text, [num_chars])` | Returns the rightmost characters from a text value |
| `RIGHTB(text, [num_bytes])` | Returns the rightmost characters based on byte count |
| `SEARCH(find_text, within_text, [start_num])` | Finds one text value within another (case-insensitive, supports wildcards) |
| `SEARCHB(find_text, within_text, [start_num])` | Finds one text value within another (not case-sensitive) using byte positions |
| `SPLIT(text, delimiter, [split_by_each], [remove_empty_text])` | Divides text around a specified character or string into separate cells |
| `SUBSTITUTE(text, old_text, new_text, [instance_num])` | Substitutes new text for old text in a text string |
| `T(value)` | Converts its arguments to text |
| `TEXT(value, format_text)` | Formats a number and converts it to text |
| `TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])` | Returns text that occurs after a given character or string |
| `TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])` | Returns text that occurs before a given character or string |
| `TEXTJOIN(delimiter, ignore_empty, text1, [text2], …)` | Combines the text from multiple ranges with a delimiter |
| `TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])` | Splits text strings by using column and row delimiters |
| `TRIM(text)` | Removes extra spaces from text |
| `UNICHAR(number)` | Returns the Unicode character referenced by the given numeric value |
| `UNICODE(text)` | Returns the Unicode code point corresponding to the first character |
| `UPPER(text)` | Converts text to uppercase |
| `VALUE(text)` | Converts a text argument to a number |
| `VALUETOTEXT(value, [format])` | Returns text from any specified value |
