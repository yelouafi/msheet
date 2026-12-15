import {expect, it} from 'vitest';
import {createCellDataFromInput} from '../cell-input';
import {buildCommittedCellInput, getLocalizedCellEditorInput} from '../cell-source';
it.each([
  ['Jan 1, 1900', 1, 'd-mmm-yy'], ['Feb 1900', 32, 'mmm-yy'],
  ['2/29/1900', 60, 'm/d/yy'], ['12/31/1899', 0, 'm/d/yy'],
] as const)('entry owns inferred format for %s', (input, value, displayFormat) => {
  const cell = createCellDataFromInput(input, {locale: 'en-US'});
  expect(cell).toMatchObject({value: {kind: 'number', value}, source: {kind: 'temporal', temporalKind: 'date'}, format: {displayFormat}});
  const committed = buildCommittedCellInput(cell, 'en-US');
  expect(createCellDataFromInput(committed, {locale: 'en-US', format: cell.format})).toMatchObject({value: {kind: 'number', value}, source: {kind: 'temporal', temporalKind: 'date'}, format: {displayFormat}});
});
it('stored day-zero entry text is reparsable while leap day remains fictitious', () => {
  for (const [value, expected] of [[0, '12/31/1899'], [60, '2/29/1900']] as const) {
    const cell = {input: '', value: {kind: 'number' as const, value}, source: {kind: 'temporal' as const, temporalKind: 'date' as const}};
    expect(buildCommittedCellInput(cell, 'en-US')).toBe(expected);
    expect(getLocalizedCellEditorInput(cell, 'en-US')).toBe(expected);
  }
});

// These entry shapes apply across years, not just the 1900 boundary.
it.each([
  ['Jan 2024', 45292, 'mmm-yy'], ['Feb 2024', 45323, 'mmm-yy'],
  ['Mar 2024', 45352, 'mmm-yy'], ['Apr 2024', 45383, 'mmm-yy'],
  ['May 2024', 45413, 'mmm-yy'], ['Jun 2024', 45444, 'mmm-yy'],
  ['Jul 2024', 45474, 'mmm-yy'], ['Aug 2024', 45505, 'mmm-yy'],
  ['Sep 2024', 45536, 'mmm-yy'], ['Oct 2024', 45566, 'mmm-yy'],
  ['Nov 2024', 45597, 'mmm-yy'], ['Dec 2024', 45627, 'mmm-yy'],
  ['Jan 5, 2024', 45296, 'd-mmm-yy'], ['Feb 5, 2024', 45327, 'd-mmm-yy'],
  ['Mar 5, 2024', 45356, 'd-mmm-yy'], ['Apr 5, 2024', 45387, 'd-mmm-yy'],
  ['May 5, 2024', 45417, 'd-mmm-yy'], ['Jun 5, 2024', 45448, 'd-mmm-yy'],
  ['Jul 5, 2024', 45478, 'd-mmm-yy'], ['Aug 5, 2024', 45509, 'd-mmm-yy'],
  ['Sep 5, 2024', 45540, 'd-mmm-yy'], ['Oct 5, 2024', 45570, 'd-mmm-yy'],
  ['Nov 5, 2024', 45601, 'd-mmm-yy'], ['Dec 5, 2024', 45631, 'd-mmm-yy'],
  ['Mar 2000', 36586, 'mmm-yy'], ['Jan 2100', 73051, 'mmm-yy'],
  ['Feb 29, 2000', 36585, 'd-mmm-yy'], ['Mar 1, 2100', 73110, 'd-mmm-yy'],
] as const)('modern month-name entry %s retains serial and inferred format', (input, value, displayFormat) => {
  const cell = createCellDataFromInput(input, {locale: 'en-US'});
  expect(cell.value).toEqual({kind: 'number', value});
  expect(cell.source).toEqual({kind: 'temporal', temporalKind: 'date'});
  expect(cell.format).toEqual({displayFormat});
  const committed = buildCommittedCellInput(cell, 'en-US');
  const reparsed = createCellDataFromInput(committed, {locale: 'en-US', format: cell.format});
  expect(reparsed.value).toEqual({kind: 'number', value});
  expect(reparsed.source).toEqual({kind: 'temporal', temporalKind: 'date'});
  expect(reparsed.format).toEqual({displayFormat});
});
