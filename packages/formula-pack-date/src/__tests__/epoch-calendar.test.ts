import {it} from 'vitest';
import {runAuditCase, err, ErrorType} from './harness';

it.each([
  ['YEAR(0)', 1900], ['MONTH(0)', 1], ['DAY(0)', 0],
  ['YEAR(0.5)', 1900], ['MONTH(0.5)', 1], ['DAY(0.5)', 0],
  ['YEAR(1)', 1900], ['MONTH(1)', 1], ['DAY(1)', 1],
  ['YEAR(59)', 1900], ['MONTH(59)', 2], ['DAY(59)', 28],
  ['YEAR(59.999999)', 1900], ['MONTH(59.999999)', 2], ['DAY(59.999999)', 29],
  ['YEAR(60)', 1900], ['MONTH(60)', 2], ['DAY(60)', 29],
  ['YEAR(61)', 1900], ['MONTH(61)', 3], ['DAY(61)', 1],
  ['HOUR(1.25)', 6], ['HOUR(60.5)', 12], ['MINUTE(60.75)', 0], ['SECOND(59.999999)', 0],
  ['WEEKDAY(0)', 7], ['WEEKDAY(1)', 1], ['WEEKDAY(60)', 4], ['WEEKDAY(61)', 5],
  ['WEEKDAY(1,2)', 7], ['WEEKDAY(0,3)', 5],
  ['WEEKDAY(1,11)', 7], ['WEEKDAY(1,12)', 6], ['WEEKDAY(1,13)', 5],
  ['WEEKDAY(1,14)', 4], ['WEEKDAY(1,15)', 3], ['WEEKDAY(1,16)', 2], ['WEEKDAY(1,17)', 1],
  ['WEEKDAY(-0.25)', 6], ['WEEKDAY(-7.25)', 6],
  ['DATE(1900,1,1)', 1], ['DATE(1900,2,29)', 60], ['DATE(1900,3,1)', 61],
  ['DATE(1900,1,0)', 0], ['DATE(1900,2,30)', 61], ['DATE(1900,1,60)', 60],
  ['DATE(1900,3,0)', 60], ['DATE(0,1,1)', 1],
  // Continuous pre-1900 extension; Excel returns #NUM!.
  ['YEAR(-1)', 1899], ['YEAR(-0.25)', 1899], ['DATE(1900,1,-1)', -1],
])('Excel calendar fields %s', (formula, expected) => runAuditCase({formula, expected}));

it.each([
  // EPOCH-b replaces these unchanged legacy arithmetic results with Excel's.
  ['EOMONTH(1,0)', 1], ['EDATE(31,1)', 60], ['DAYS360(1,61)', 61],
  ['WEEKNUM(1)', 53], ['YEARFRAC(1,61,0)', 0.16944444444444445], ['DATEDIF(1,61,"md")', 1],
])('EPOCH-b legacy arithmetic remains unchanged: %s', (formula, expected) => runAuditCase({formula, expected}));

it.each([
  ['DATEVALUE("1/1/1900")', 1], ['"1/1/1900"+0', 1],
  ['DATEVALUE("2/29/1900")', 60], ['DATEVALUE("12/31/1899")', 0], ['DATEVALUE("1/1/1899")', -364],
])('en-US formula coercion %s', (formula, expected) => runAuditCase({formula, expected, context: {locale: 'en-US', dateOrderPreference: 'mdy'}}));
it.each([
  ['DATEVALUE("29/2/1900")', 60], ['"29/2/1900"+0', 60], ['DATEVALUE("28/2/1900")', 59],
  ['DATEVALUE("1900-02-29")', 60], ['DATEVALUE("29-Feb-1900")', 60],
  ['"29-Feb-1900 6:00"+0', 60.25], ['YEAR("29/2/1900")', 1900],
])('fr-FR formula coercion %s', (formula, expected) => runAuditCase({formula, expected, context: {locale: 'fr-FR', dateOrderPreference: 'dmy', decimalSeparator: ','}}));
it.each(['0/1/1900', '1/0/1900', '29/2/1901', '30/2/1900'])
('DATEVALUE rejects invalid fr-FR date %s', text => runAuditCase({formula: `DATEVALUE("${text}")`, expected: err(ErrorType.VALUE), context: {locale: 'fr-FR', dateOrderPreference: 'dmy'}}));
