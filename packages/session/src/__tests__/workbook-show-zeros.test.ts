import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel, getWorkbookCellReadModels, getWorkbookCellTextReadModel} from "../workbook-cell-read-model";
import {getWorkbookPrintReadModel} from "../workbook-print-read-model";

const sheetId = "sheet-1";
function setup(showZeros?: boolean) {
  const seed = createWorkbookSession({rows: 25, cols: 5, settings: {locale: "en-US"}}, () => {});
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    [sheetId]: {...document.sheets[sheetId], ...(showZeros === undefined ? {} : {showZeros})}}}, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.session;
}
const examples = [
  {input: "0", format: ""},
  {input: "0", format: "0.00"},
  {input: "=1-1", format: ""},
  {input: "=-0.0000001*0", format: ""},
  {input: "0", format: "d/m/yyyy"},
  {input: "0", format: "0%"},
  {input: "0", format: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-'},
  {input: "0", format: '0;-0;"zero"'},
  {input: "0", format: '#,##0.00;-#,##0.00;"nil"'},
  {input: "0", format: "0.00;-0.00;0.00"},
  {input: "0.0001", format: "0.00"},
  {input: "FALSE", format: ""},
  {input: '=\"0\"', format: ""},
  {input: '={1,0}', format: ""},
  {input: '=TEXT(0,"0.00")', format: ""},
  {input: "0", format: '0";"'},
];
it.each([
  {showZeros: false, texts: ["", "", "", "", "", "", " -   ", "zero", "nil", "0.00", "0.00", "FALSE", "0", "1", "0.00", ""]},
  {showZeros: undefined, texts: ["0", "0.00", "0", "0", "30/12/1899", "0%", " -   ", "zero", "nil", "0.00", "0.00", "FALSE", "0", "1", "0.00", "0;"]},
])("applies the Excel zero display matrix with showZeros=$showZeros without changing content", async ({showZeros, texts}) => {
  const session = setup(showZeros);
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: examples.map(({input}, row) => ({row, col: 0, input}))},
      {kind: "cells.format", sheetId, writes: examples.map(({format}, row) => ({row, col: 0, format: {displayFormat: format}}))},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), document = snapshot.workbook.document();
    expect(examples.map((_, row) => getWorkbookCellReadModel(snapshot, {row, col: 0}).display.text)).toEqual(texts);
    const batch = getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 0}, bottomRight: {row: 15, col: 0}});
    expect(batch).toHaveLength(16); expect(batch.map(model => model.display.text)).toEqual(texts);
    expect(batch.map(model => model.hasContent)).toEqual(Array(16).fill(true));
    expect(batch.map(model => model.hidden)).toEqual(Array(16).fill(false));
    expect(getWorkbookCellReadModel(snapshot, {row: 13, col: 1})).toMatchObject({display: {text: showZeros === false ? "" : "0"}, hasContent: true,
      cell: {value: {kind: "number", value: 0}, spill: {kind: "child"}}});
    expect(snapshot.workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=1-1", value: {kind: "number", value: 0}});
    expect(snapshot.workbook.cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "=-0.0000001*0", value: {kind: "number", value: 0}});
    expect(getWorkbookCellTextReadModel(snapshot.workbook, sheetId, {row: 1, col: 0}).display.text).toBe(showZeros === false ? "" : "0.00");
    await session.selectCell(sheetId, {row: 2, col: 0}); session.beginEdit();
    expect(session.snapshot().editing).toMatchObject({input: "=1-1"}); session.cancelEdit();
    expect(session.snapshot().workbook.document()).toEqual(document);
  } finally {session.dispose();}
});

it("copies hidden zeros as empty text and prints the explicit zero section", async () => {
  const session = setup(false);
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 1, input: "0"}, {row: 0, col: 2, input: "5"}, {row: 0, col: 3, input: "=1-1"},
      {row: 1, col: 1, input: "0"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {displayFormat: '0;-0;"zero"'}}]})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 3}}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "\t5\t", clipboard: {rows: 1, cols: 3}});
    const print = getWorkbookPrintReadModel(session.snapshot());
    expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells.map(({row, col, text, hasContent}) => ({row, col, text, hasContent}))).toEqual([
      {row: 0, col: 1, text: "", hasContent: true}, {row: 0, col: 2, text: "5", hasContent: true},
      {row: 0, col: 3, text: "", hasContent: true}, {row: 1, col: 1, text: "zero", hasContent: true},
    ]);
  } finally {session.dispose();}
});

it("uses effective conditional number formats for zero sections in cell text and clipboard", async () => {
  const session = setup(false);
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}]})).status).toBe("committed");
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=A1=0"},
      format: {displayFormat: '0;-0;"conditional zero"'},
    }})).status).toBe("committed");
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 0})).toMatchObject({display: {text: "conditional zero"}, hidden: false, hasContent: true});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "conditional zero"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "0", value: {kind: "number", value: 0}});
  } finally {session.dispose();}
});

it.each([
  {format: '[=0]0;[<0]-0;"third"', text: "", clipboardText: "\t5"},
  {format: '[>0]0;0;"third"', text: "", clipboardText: "\t5"},
  {format: '[>0]0;[<0]-0;"third"', text: "third", clipboardText: "third\t5"},
])("only exempts the selected third section of $format in reads, print and clipboard", async ({format, text, clipboardText}) => {
  const session = setup(false);
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}, {row: 0, col: 1, input: "5"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: format}}]},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot();
    expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0})).toMatchObject({display: {text}, hidden: false, hasContent: true});
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells.map(cell => cell.text)).toEqual([text, "5"]);
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: clipboardText, clipboard: {rows: 1, cols: 2}});
  } finally {session.dispose();}
});

it("hides zero when a conditional-format override selects the first number-format section", async () => {
  const session = setup(false);
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}, {row: 0, col: 1, input: "5"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: '0;-0;"base zero"'}}]},
      {kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=A1=0"},
        format: {displayFormat: '[=0]0;[<0]-0;"third"'},
      }},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot();
    expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0})).toMatchObject({
      display: {text: ""}, hidden: false, hasContent: true, cell: {format: {displayFormat: '[=0]0;[<0]-0;"third"'}},
    });
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells.map(cell => cell.text)).toEqual(["", "5"]);
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "\t5", clipboard: {rows: 1, cols: 2}});
  } finally {session.dispose();}
});

it("isolates opposite sheet zero settings in interleaved active and inactive reads, workbook print and copy", async () => {
  const seed = setup(false);
  expect((await seed.createSheet("Visible zeros")).status).toBe("committed");
  const otherId = seed.snapshot().activeSheetId;
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    [otherId]: {...document.sheets[otherId], showZeros: true}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    for (const id of [sheetId, otherId]) expect((await session.execute({kind: "cells.write", sheetId: id,
      writes: [{row: 0, col: 0, input: "0"}, {row: 0, col: 1, input: "0"}]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}};
    for (const activeId of [sheetId, otherId]) {
      session.select(activeId, {activeCell: {row: 0, col: 0}, ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]});
      const snapshot = session.snapshot();
      expect(snapshot.activeSheetId).toBe(activeId);
      // Interleave the same coordinates on both sheets while either sheet is inactive.
      expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0}, sheetId)).toMatchObject({display: {text: ""}, hasContent: true, hidden: false});
      expect(getWorkbookCellReadModels(snapshot, bounds, otherId).map(model => model.display.text)).toEqual(["0", "0"]);
      expect(getWorkbookCellReadModels(snapshot, bounds, sheetId).map(model => model.display.text)).toEqual(["", ""]);
      expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0}, otherId)).toMatchObject({display: {text: "0"}, hasContent: true, hidden: false});
      expect(getWorkbookCellTextReadModel(snapshot.workbook, sheetId, {row: 0, col: 0}).display.text).toBe("");
      expect(getWorkbookCellTextReadModel(snapshot.workbook, otherId, {row: 0, col: 0}).display.text).toBe("0");
      session.setPrintScope("workbook");
      const print = getWorkbookPrintReadModel(session.snapshot());
      expect(print.sheets).toHaveLength(2);
      expect(print.sheets[0].sheetId).toBe(sheetId);
      expect(print.sheets[0].cells.map(cell => cell.text)).toEqual(["", ""]);
      expect(print.sheets[1].sheetId).toBe(otherId);
      expect(print.sheets[1].cells.map(cell => cell.text)).toEqual(["0", "0"]);
      expect(session.copySelection()).toMatchObject({status: "copied", text: activeId === sheetId ? "\t" : "0\t0", clipboard: {rows: 1, cols: 2}});
    }
  } finally {session.dispose();}
});
