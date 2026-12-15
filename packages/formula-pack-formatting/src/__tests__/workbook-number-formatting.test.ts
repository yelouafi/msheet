import {formatCellScalarValue} from "@msheet/formula/display-format";
import {createFormulaPackAuditRunner} from "@msheet/formula/test-utils/conformity";
import {FORMULA_FUNCTION_PACK as TEXT_PACK} from "@msheet/formula-pack-text";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK} from "../index";
import {err, ErrorType} from "./harness";

const runAuditCase = createFormulaPackAuditRunner([FORMULA_FUNCTION_PACK, TEXT_PACK]);

const probe = {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".",
  dateOrderPreference: "dmy" as const, currencySymbol: "MAD"};

// Excel 16.114.1 Mac, probe region: decimal comma, grouping dot, currency MAD.
it.each([
  ["=FIXED(2360.87,1)", "2.360,9"],
  ["=FIXED(-1234567.891,2)", "-1.234.567,89"],
  ["=FIXED(1234.5)", "1.234,50"],
  ["=FIXED(1234.5,-2)", "1.200"],
  ["=FIXED(1234.5,1.9)", "1.234,5"],
  ["=FIXED(1234.5,-1.9)", "1.230"],
  ["=FIXED(1234.567,2,TRUE)", "1234,57"],
  ["=FIXED(1234.5,1,FALSE)", "1.234,5"],
  ["=FIXED(0.5,0)", "1"],
  ["=FIXED(2.5,0)", "3"],
  ["=FIXED(-2.5,0)", "-3"],
  ["=FIXED(-0.4,0)", "0"],
  ["=FIXED(-0.004,2)", "0,00"],
  ["=FIXED(1.005,2)", "1,01"],
  ["=FIXED(0.125-2^-55,2)", "0,13"],
  ["=FIXED(1.0005,3)", "1,001"],
  ["=FIXED(1E+20,0)", "100.000.000.000.000.000.000"],
  ["=FIXED(2^60,0)", "1.152.921.504.606.850.000"],
  ["=FIXED(123456789.123456,10)", "123.456.789,1234560000"],
  ["=FIXED(1234.5,127)", "1.234,5000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000"],
  ["=FIXED(1234.5,128)", err(ErrorType.VALUE)],
  ["=FIXED(1E+191,0)", "100.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000"],
  ["=FIXED(1E+200,0)", err(ErrorType.VALUE)],
  ["=FIXED(-1E+191,0)", err(ErrorType.VALUE)],
  ["=FIXED(1E+200,0,TRUE)", "100000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000"],
  ["=FIXED(1E+150,100)", err(ErrorType.VALUE)],
  ["=FIXED(1E+300,0)", err(ErrorType.VALUE)],
  ["=FIXED(1E+190,0)", "10.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000.000"],
  ["=FIXED(\"2,5\",1)", "2,5"],
  ["=FIXED(TRUE,1)", "1,0"],
  ["=DOLLAR(2360.87)", "MAD2.360,87"],
  ["=DOLLAR(-2360.87)", "(MAD2.360,87)"],
  ["=DOLLAR(-0.004)", "(MAD0,00)"],
  ["=DOLLAR(2360.87,0)", "MAD2.361"],
  ["=DOLLAR(1234.5,-2)", "MAD1.200"],
  ["=DOLLAR(1234.5,4)", "MAD1.234,5000"],
  ["=DOLLAR(1234.5,\"1\")", "MAD1.234,5"],
  ["=DOLLAR(\"2,5\",1)", "MAD2,5"],
  ["=DOLLAR(1.005)", "MAD1,01"],
  ["=DOLLAR(1234.5,127)", "MAD1.234,5000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000"],
  ["=DOLLAR(1234.5,128)", err(ErrorType.VALUE)],
  ["=DOLLAR(1E+190,0)", err(ErrorType.VALUE)],
  ["=DOLLAR(-1E+188,0)", err(ErrorType.VALUE)],
 ] as const)("Excel workbook FIXED/DOLLAR oracle %s", (formula, expected) => {
  runAuditCase({formula, expected, context: probe});
});

it.each([
  ['=LEN(DOLLAR(-1E+187,0))', 255],
  ['=LEN(DOLLAR(1E+188,0))', 254],
  ['=LEN(FIXED(-1E+190,0))', 255],
] as const)('counts signs and parentheses in the Excel length boundary %s', (formula, expected) => {
  runAuditCase({formula, expected, context: probe});
});

it.each([
  ['=FIXED(1234.5)', '1,234.50'],
  ['=DOLLAR(-2360.87)', '($2,360.87)'],
  ['=FIXED(1234.567,2,TRUE)', '1234.57'],
  ['=TEXT(2^60,"0")', '1152921504606850000'],
  ['=TEXT(1.005,"0.00")', '1.01'],
  ['=TEXT(2.675,"0.00")', '2.68'],
  ['=TEXT(-0.004,"0.00")', '0.00'],
] as const)("Excel en-US number oracle %s", (formula, expected) => {
  runAuditCase({formula, expected, context: {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","}});
});

it('uses the shared rounded cell-display path', () => {
  expect(formatCellScalarValue({kind: 'number', value: 2 ** 60}, {displayFormat: '0'}))
    .toBe('1152921504606850000');
});

it.each([
  ['=FIXED(-1250,-2)', '-1.300'],
  ['=FIXED(1249.9999999999998,-2)', '1.300'],
  ['=FIXED(1234.5,-1000)', '0'],
  ['=DOLLAR(-0.4,0)', '(MAD0)'],
] as const)('rounds negative decimal places and signed zero %s', (formula, expected) => {
  runAuditCase({formula, expected, context: probe});
});

it.each([
  ['=FIXED(1234.5)', '1234.50'],
  ['=DOLLAR(1234.5)', '$1234.50'],
] as const)('respects resolved empty grouping %s', (formula, expected) => {
  runAuditCase({formula, expected, context: {locale: 'en-US', decimalSeparator: '.', thousandsSeparator: '.'}});
});
