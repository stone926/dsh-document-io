// MS-XLS Ftab. Fixed-arity PtgFunc does not store an argument count. A
// variable-arity function is only decoded from a PtgFuncVar with its count.
const functions = new Map<number, { name: string; count?: number }>();
function group(first: number, values: string) {
  for (const [index, value] of values.split(' ').entries()) {
    const [name, size] = value.split('/');
    functions.set(first + index, { name: name!, ...(size !== undefined && { count: Number(size) }) });
  }
}
group(0, 'COUNT IF ISNA/1 ISERROR/1 SUM AVERAGE MIN MAX ROW COLUMN NA/0 NPV STDEV DOLLAR FIXED');
group(15, 'SIN/1 COS/1 TAN/1 ATAN/1 PI/0 SQRT/1 EXP/1 LN/1 LOG10/1 ABS/1 INT/1 SIGN/1 ROUND/2 LOOKUP INDEX');
group(30, 'REPT/2 MID/3 LEN/1 VALUE/1 TRUE/0 FALSE/0 AND OR NOT/1 MOD/2');
group(40, 'DCOUNT/3 DSUM/3 DAVERAGE/3 DMIN/3 DMAX/3 DSTDEV/3 VAR DVAR/3 TEXT/2 LINEST TREND LOGEST GROWTH');
group(56, 'PV FV NPER PMT RATE MIRR/3 IRR RAND/0 MATCH DATE/3 TIME/3 DAY/1 MONTH/1 YEAR/1 WEEKDAY HOUR/1 MINUTE/1 SECOND/1 NOW/0 AREAS/1 ROWS/1 COLUMNS/1 OFFSET');
group(82, 'SEARCH TRANSPOSE/1');
group(86, 'TYPE/1');
group(97, 'ATAN2/2 ASIN/1 ACOS/1 CHOOSE HLOOKUP VLOOKUP');
group(105, 'ISREF/1');
group(109, 'LOG');
group(111, 'CHAR/1 LOWER/1 UPPER/1 PROPER/1 LEFT RIGHT EXACT/2 TRIM/1 REPLACE/4 SUBSTITUTE CODE/1');
group(124, 'FIND CELL ISERR/1 ISTEXT/1 ISNUMBER/1 ISBLANK/1');
group(140, 'DATEVALUE/1 TIMEVALUE/1 SLN/3 SYD/4 DDB');
group(148, 'INDIRECT');
group(162, 'CLEAN/1 MDETERM/1 MINVERSE/1 MMULT/2');
group(167, 'IPMT PPMT COUNTA');
group(183, 'PRODUCT FACT/1');
group(189, 'DPRODUCT/3 ISNONTEXT/1');
group(193, 'STDEVP VARP DSTDEVP/3 DVARP/3 TRUNC ISLOGICAL/1 DCOUNTA/3');
group(212, 'ROUNDUP/2 ROUNDDOWN/2');
group(216, 'RANK');
group(219, 'ADDRESS DAYS360 TODAY/0 VDB');
group(227, 'MEDIAN SUMPRODUCT SINH/1 COSH/1 TANH/1 ASINH/1 ACOSH/1 ATANH/1');
group(252, 'FREQUENCY/2');
group(325, 'LARGE/2 SMALL/2 QUARTILE/2 PERCENTILE/2 PERCENTRANK MODE TRIMMEAN/2');
group(336, 'CONCATENATE POWER/2');
group(342, 'RADIANS/1 DEGREES/1 SUBTOTAL SUMIF COUNTIF/2 COUNTBLANK/1');

export function biffFunction(id: number) { return functions.get(id); }
