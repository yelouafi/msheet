import {expect, it} from 'vitest';
import {createWorkbookPivotInsertion} from '../workbook-pivot-insertion';
import {getWorkbookPivotEditorReadModel} from '../workbook-pivot-editor';
import {getWorkbookPivotNumericGroupingReadModel} from '../workbook-pivot-numeric-grouping';
import {createWorkbookSession} from '../workbook-session';
import {getWorkbookFormulaBarReadModel} from '../workbook-formula-bar';
import {formatCellDisplay} from '@msheet/formula/display-format';

it('elapsed formula bar and unchanged F2 retain the duration value and format', async () => {
  const session = createWorkbookSession({settings: {locale: 'en-US'}}, error => {throw error;});
  try {
    session.beginEdit('30:00');
    expect(await session.commitEdit()).toMatchObject({status: 'committed'});
    const workbook = session.snapshot().workbook, cell = workbook.cell('sheet-1', {row: 0, col: 0})!;
    expect(workbook.document().sheets['sheet-1'].cells).toHaveLength(1);
    expect(cell.value).toEqual({kind: 'number', value: 1.25});
    expect(cell.format).toEqual({displayFormat: '[h]:mm:ss'});
    expect(formatCellDisplay({input: cell.input, value: cell.value, format: cell.format}, 'en-US').text).toBe('30:00:00');
    expect(workbook.cellEditorInput('sheet-1', {row: 0, col: 0})).toBe('12/31/1899 6:00:00 AM');
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe('12/31/1899 6:00:00 AM');
    session.beginEdit();
    expect(session.snapshot().editing?.input).toBe('12/31/1899 6:00:00 AM');
    expect(await session.commitEdit()).toMatchObject({status: 'committed'});
    expect(session.snapshot().editing).toBeNull();
    expect(session.snapshot().workbook.cells('sheet-1', {start: {row: 0, col: 0}, end: {row: 0, col: 0}})).toHaveLength(1);
    expect(session.snapshot().workbook.cell('sheet-1', {row: 0, col: 0})).toMatchObject({value: {kind: 'number', value: 1.25}, format: {displayFormat: '[h]:mm:ss'}});
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe('12/31/1899 6:00:00 AM');
  } finally {session.dispose();}
});

it.each(["empty", "recommended", "automatic"] as const)("elapsed pivot fields use Values Sum and offer numeric grouping with %s placement", async initialFieldPlacement => {
  const session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
  try {
    await session.pasteText("Team\tDuration\nA\t0.25\nA\t0.5\nB\t0.75\nB\t1");
    await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [1, 2, 3, 4].map(row => ({row, col: 1, format: {displayFormat: "[h]:mm:ss"}}))});
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 1}}]});
    const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {
      expect((await insertion.submit({name: model.name, initialFieldPlacement, destination: {kind: "newSheet", name: model.newSheetName}})).status).toBe("committed");
    } finally {insertion.dispose();}
    const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
    expect(read().fields).toHaveLength(2);
    expect(read().fields[1]).toMatchObject({id: "field-2", kind: "number", displayFormat: "[h]:mm:ss"});
    if (initialFieldPlacement === "empty") {
      expect(read().report.definition.measures).toEqual([]);
      expect((await session.execute(read().fields[1].checkCommand!)).status).toBe("committed");
    }
    expect(read().report.definition.measures).toEqual([{id: initialFieldPlacement === "empty" ? "pivot-source-1:measure:1" : "measure-1", sourceFieldId: "field-2", caption: "Sum of Duration", summarizeBy: "sum"}]);
    expect(read().fields[1].placedIn).toEqual(["values"]);
    expect(read().report.definition.dateGroupings).toEqual([]);
    if (initialFieldPlacement !== "empty") expect(read().report.definition.rowFieldIds).toEqual(["field-1"]);
    const addRows = read().fields[1].addCommands.find(option => option.area === "rows")!.command!;
    expect((await session.execute(addRows)).status).toBe("committed");
    expect(getWorkbookPivotNumericGroupingReadModel(session.snapshot(), "pivot-1", "field-2"))
      .toMatchObject({start: "0.25", end: "1", step: "0.1", target: {kind: "session.editPivotGrouping", fieldId: "field-2"}});
  } finally {session.dispose();}
});
