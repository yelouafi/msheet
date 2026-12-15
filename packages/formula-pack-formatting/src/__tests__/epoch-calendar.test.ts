import {it} from 'vitest';
import {runAuditCase} from './harness';
it.each([
  ['TEXT(1,"m/d/yyyy dddd")', '1/1/1900 Sunday'],
  ['TEXT(60,"dddd mmmm d")', 'Wednesday February 29'],
  ['TEXT(0,"yyyy-mm-dd")', '1900-01-00'],
  ['TEXT(0,"m/d/yyyy dddd")', '1/0/1900 Saturday'],
  ['TEXT(60.75,"m/d/yyyy h:mm")', '2/29/1900 18:00'],
])('TEXT Excel calendar %s', (formula, expected) => runAuditCase({formula, expected}));
