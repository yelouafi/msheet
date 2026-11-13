import {it} from 'vitest';
import {SpreadsheetError} from '@msheet/core/errors';
import {createFormulaPackAuditRunner} from '@msheet/formula/test-utils/conformity';
import {FORMULA_FUNCTION_PACK as TEXT_PACK} from '@msheet/formula-pack-text';
import {FORMULA_FUNCTION_PACK} from '../index';
import {err, ErrorType} from './harness';

const runAuditCase = createFormulaPackAuditRunner([FORMULA_FUNCTION_PACK, TEXT_PACK]);
const probe = {locale: 'fr-FR', decimalSeparator: ',', thousandsSeparator: '.',
  dateOrderPreference: 'dmy' as const, currencySymbol: 'MAD'};
const textFormula = (value: string, format: string) => `=TEXT(${value},"${format.replace(/"/g, '""')}")`;

// Literal oracles from Excel 16.114.1, Mac decimal comma / grouping dot / MAD.
it.each([
  ['2360.87', '0.00', '2.361'], ['2360.87', '#,##0.00', '2360,87000'],
  ['2360.87', '0,00', '2360,87'], ['1234.5', '0.0', '1.235'],
  ['1234.5', '[$-409]#,##0.00', '1234,5000'], ['1234.5', '#.##0,00', '1.234,50'],
  ['1234.5', '#,##0', '1234,50'], ['1234.5', '0,0E+00', '1,2E+03'],
  ['1E-5', '0,0E+0', '1,0E-5'], ['1234567.891', '0,00E+00', '1,23E+06'],
  ['0.5', '0,0%', '50,0%'], ['1234567', '0.', '1235'], ['1234567', '0..', '1'],
  ['1234567', '#.##0.', '1.235'], ['1234.5', '0,00.', '1,23'],
  ['2360.87', '$#.##0,00', '$2.360,87'], ['-1234.5', '0,00;(0,00)', '(1234,50)'],
  ['1234.5', '0,???', '1234,5  '], ['1234.5', '#.##0,#', '1.234,5'],
  ['1234', '#.##0,#', '1.234,'], ['1234.5', '0,0_)', '1234,5 '],
  ['1234.5', '0,0*x', '1234,5'], ['1234.5', '#.##0,00 \\€', '1.234,50 €'],
  ['1234.5', '[$€-40C] #.##0,00', '€ 1.234,50'],
  ['1234.5', '#.##0,00 [$€-x-sysdec]', '1.234,50 €'],
  ['1234.5', '0,0[$MAD]', '1234,5MAD'], ['1234.5', '0,0 "MAD"', '1234,5 MAD'],
  ['1234.5', '0,00 \\$', '1234,50 $'], ['1234.5', '[>1000]0,0;0', '1234,5'],
  ['1234.5', '0,0;-0,0;"zero";@', '1234,5'], ['0', '0,0;-0,0;"zero"', 'zero'],
  ['"x"', '0;0;0;"t"@', 'tx'], ['-0.004', '0,00', '0,00'],
  ['-0.4', '0', '0'], ['-0.4', '0;(0)', '(0)'], ['2^60', '0', '1152921504606850000'],
  ['2^60', '#.##0', '1.152.921.504.606.850.000'], ['1E+20', '0', '100000000000000000000'],
  ['1.005', '0,00', '1,01'], ['0.125-2^-55', '0,00', '0,13'], ['2.675', '0,00', '2,68'],
  ['44926', 'dd.mm.yyyy', '31.12.2022'], ['44926', 'dd,mm,yyyy', '31,12,2022'],
  ['44926.5', 'dd/mm/yyyy hh:mm:ss,00', '31/12/2022 12:00:00,00'],
  ['44926.5+0.5/86400', 'hh:mm:ss,00', '12:00:00,50'],
  ['44926.5+59.996/86400', 'hh:mm:ss,00', '12:01:00,00'],
  ['44926.5+59.996/86400', 'hh:mm:ss', '12:01:00'],
  ['44926.5+0.1234/86400', 'ss,000', '00,123'], ['44926.5+0.5/86400', 'ss,0', '00,5'],
  ['1.5+0.5/86400', '[h]:mm:ss,00', '36:00:00,50'],
  ['1.5+59.996/86400', '[h]:mm:ss,00', '36:01:00,00'],
  ['1.5+59.996/86400', '[h]:mm:ss', '36:01:00'],
  ['1.5+0.5/86400', '[ss],0', '129600,5'],
  ['44926.75', 'h:mm AM/PM', '6:00 PM'], ['44926', 'mmmm dddd', 'December Saturday'],
  ['1.5', '[h]:mm', '36:00'], ['1234.5', '0 ?/?', '1234 1/2'], ['1234.5', '', ''], ['1234.5', '@', '1234,5'],
  ['"2,5"', '0,00', '2,50'], ['"2.5"', '0,00', '2.5'],
  ['"31/12/2022"', 'dd/mm/yyyy', '31/12/2022'], ['A1', '0,00', '0,00'],
  ['""', '0,00', ''], ['TRUE', '0,00', 'TRUE'], ['TRUE', '0', 'TRUE'],
  ['FALSE', '0', 'FALSE'], ['"abc"', '0,00', 'abc'], ['"abc"', '@', 'abc'],
  ['"abc"', '"label"', 'abc'], ['"abc"', '0;0;0;"label"', 'label'],
  ['1', '"a""b"0', 'ab1'], ['1000.7', '[>1000,5]"big";"small"', 'big'],
  ['1000.2', '[>1000,5]"big";"small"', 'small'],
  ['2360.87', 'general', '2360,87'], ['5', 'General;-General', '5'],
  ['-5', '0,0;(General)', '(5)'], ['5', '"x"General', 'x5'],
  ['1/3', '[Red]General', '0,333333333'],
  ['0.5', '[Red]General', '0,5'], ['1234.5', 'General %', '1234,5 %'],
  ['0.5', '[$-409]General', '0,5'],
] as const)('Excel regional TEXT(%s,%s)', (value, format, expected) => {
  runAuditCase({formula: textFormula(value, format), expected, context: probe});
});

it.each([
  ['1/3', '0,333333333'], ['-1/3', '-0,333333333'], ['1234567.891', '1234567,891'],
  ['123456789012', '1,23457E+11'], ['12345678901.5', '12345678902'], ['1E+20', '1E+20'],
  ['0.0001234', '0,0001234'], ['1.23456789E-10', '1,23457E-10'], ['0', '0'],
  ['1E-9', '0,000000001'], ['1.5E-9', '1,5E-09'], ['0.00001234567', '1,23457E-05'],
  ['1E-7', '0,0000001'], ['123456.7891234', '123456,7891'], ['99999999999.5', '1E+11'],
  ['-123456789012', '-1,23457E+11'], ['1E+11', '1E+11'], ['1E+10', '10000000000'],
  ['12345678901234', '1,23457E+13'], ['0.1+0.2', '0,3'], ['1E-5', '0,00001'],
  ['1.23E-5', '0,0000123'], ['0.000123456789', '0,000123457'], ['99999.99999999', '100000'],
  ['999999999999', '1E+12'], ['1.23E-9', '1,23E-09'], ['1E-10', '1E-10'],
  ['-1.234567E-7', '-1,23457E-07'], ['2/3*1E-8', '6,66667E-09'], ['1E+100', '1E+100'],
  ['1.5E-300', '1,5E-300'], ['123.456789012345', '123,456789'], ['0.999999999999', '1'],
] as const)('Excel TEXT General %s', (value, expected) => {
  runAuditCase({formula: textFormula(value, 'General'), expected, context: probe});
});

it.each([
  ['=TEXT(1/3,"0,0 General")', err(ErrorType.VALUE)],
  ['=TEXT(44926.5,"hh:mm:ss.00")', err(ErrorType.VALUE)],
  ['=TEXT(44926.5+0.12345/86400,"ss,0000")', err(ErrorType.VALUE)],
  ['=TEXT(1/0,"0")', err(ErrorType.DIV0)], ['=TEXT(1,1/0)', err(ErrorType.DIV0)],
  ['=TEXT(1234.5,1)', '1'], ['=TEXT(1234.5,0)', '1235'],
  ['=LEN(TEXT(1E+250,"#.##0"))', err(ErrorType.VALUE)],
  ['=TEXT(1E+200,"0")', '100000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000'],
] as const)('TEXT scalar conversion and errors %s', (formula, expected) => {
  runAuditCase({formula, expected, context: probe});
});

it('lifts TEXT over a referenced range and publishes a three-row spill', () => {
  runAuditCase({formula: '=TEXT(A1:A3,"0")', context: probe,
    grid: [[1.2], [2.6], [3.1]],
    expected: {kind: 'matrix', values: [['1'], ['3'], ['3']]}});
});

it('lifts TEXT over a range containing an error and preserves the other elements', () => {
  runAuditCase({formula: '=TEXT(A1:A3,"0")', context: probe,
    grid: [[1.2], [new SpreadsheetError(ErrorType.DIV0)], [3.1]],
    expected: {kind: 'matrix', values: [['1'], [err(ErrorType.DIV0)], ['3']]}});
});

it.each([
  ['44926.5', 'hh:mm:ss,', '12:00:00,'],
  ['44926.5+0.6/86400', 'hh:mm:ss,', '12:00:01,'],
  ['5/86400', '[ss]', '05'],
  ['0.5', '[hh]:mm', '12:00'],
  ['0.5/24', '[mm]:ss', '30:00'],
  ['0', '[hh]', '00'],
  ['0', '[mm]', '00'],
] as const)('Excel loc35 TEXT(%s,%s)', (value, format, expected) => {
  runAuditCase({formula: textFormula(value, format), expected, context: probe});
});

it.each([[' ', '1 234,5'], ['\u00a0', '1\u00a0234,5'], ['\u202f', '1\u202f234,5']])
('unprobed (no France region): space grouping %j', (thousandsSeparator, expected) => {
  runAuditCase({formula: '=TEXT(1234.5,"# ##0,0")', expected,
    context: {...probe, thousandsSeparator}});
  runAuditCase({formula: '=TEXT(1234.5,"0 ")', expected: '1235 ', context: {...probe, thousandsSeparator}});
});

it('keys TEXT syntax on separators independently of the locale string', () => {
  runAuditCase({formula: '=TEXT(1234.5,"#,##0.00")', expected: '1,234.50',
    context: {...probe, decimalSeparator: '.', thousandsSeparator: ','}});
  runAuditCase({formula: '=TEXT(1234.5,"#.##0,00")', expected: '1.234,50', context: {...probe, locale: 'en-US'}});
});

it.each([['1000.7', 'big'], ['1000.2', 'small']] as const)
('TEXT condition uses the resolved middle-dot decimal for %s', (value, expected) => {
  runAuditCase({formula: textFormula(value, '[>1000·5]"big";"small"'), expected,
    context: {...probe, decimalSeparator: '·'}});
});

it.each([
  ['=TEXT(1234.5,"#,##0.00")', '1,234.50'],
  ['=TEXT(0.5,"0.0%")', '50.0%'],
  ['=TEXT(44926.5+0.5/86400,"hh:mm:ss.00")', '12:00:00.50'],
  ['=TEXT(44926.5,"hh:mm:ss.")', '12:00:00.'],
  ['=TEXT(44926.5+0.6/86400,"hh:mm:ss.")', '12:00:01.'],
] as const)('en-US TEXT identity %s', (formula, expected) => {
  runAuditCase({formula, expected, context: {locale: 'en-US', decimalSeparator: '.', thousandsSeparator: ','}});
});

it.each(['en-US', 'fr-FR'])('keeps built-in short-date codes literal inside TEXT in %s', locale => {
  runAuditCase({formula: '=TEXT(45293,"m/d/yy")', expected: '1/2/24', context: {locale}});
  runAuditCase({formula: '=TEXT(45293.5625,"m/d/yy h:mm")', expected: '1/2/24 13:30', context: {locale}});
});
