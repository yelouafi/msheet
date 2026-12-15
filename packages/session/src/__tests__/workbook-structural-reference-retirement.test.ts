import {afterEach, expect, it, vi} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
const sheetId = "sheet-1";
export interface StructuralReferenceProjection {
  conditionalFormat: unknown;
  dataValidation: unknown;
  formula: string | undefined;
  merges: Array<{ end: CellCoord; start: CellCoord }>;
  namedRange: {
    end: CellCoord | undefined;
    referenceError: ErrorType | null;
    sheetId: string | undefined;
    start: CellCoord | undefined;
  };
}


function capture(session: WorkbookSession): StructuralReferenceProjection {
  const workbook = session.snapshot().workbook, document = workbook.document(), sheet = document.sheets[sheetId];
  const cf = sheet.conditionalFormats?.[0], validation = sheet.dataValidationRules?.[0];
  const name = Object.values(document.namedRanges).find(name => name.name === "Tracked");
  return {
    conditionalFormat: cf ? {condition: cf.condition, ranges: cf.ranges} : null,
    dataValidation: validation ? {condition: validation.condition, ranges: validation.ranges} : null,
    formula: workbook.cell(sheetId, {row: 0, col: 0})?.input,
    merges: Object.values(sheet.merges).map(merge => ({start: {...merge.start}, end: {...merge.end}})),
    namedRange: {start: name?.start, end: name?.end, sheetId: name?.sheetId, referenceError: name?.referenceError === ErrorType.REF ? ErrorType.REF : null},
  };
}
async function setup(axis: "row" | "column", deleting: boolean) {
  const session = createWorkbookSession({rows: 20, cols: 16, formulaFunctionPacks: [aggregates]}, error => {throw error;}); sessions.push(session);
  const row = axis === "row", source = row ? range(3,4,4,4) : range(3,3,3,4);
  const options = {
    conditionalFormula: deleting ? row ? "=SUM($E$4:$E$5)>0" : "=SUM($D$4:$E$4)>0" : row ? "=$E4>0" : "=D$4>0",
    conditionalRange: deleting ? row ? range(0,1,1,1) : range(1,0,2,0) : row ? range(3,1,4,1) : range(4,3,4,4),
    mergeRange: deleting ? row ? range(3,5,4,6) : range(5,3,6,4) : row ? range(6,5,7,6) : range(6,6,7,7),
    validationRange: deleting ? row ? range(0,2,1,2) : range(1,1,2,1) : row ? range(3,2,4,2) : range(5,3,5,4),
  };
  const writes = [{row: 0, col: 0, input: row ? "=SUM(E4:E5)" : "=SUM(D4:E4)"}];
  let value = 1;
  for (let r=source.start.row;r<=source.end.row;r++) for(let c=source.start.col;c<=source.end.col;c++) writes.push({row:r,col:c,input:String(value++)});
  expect(await session.execute({kind:"cells.write", sheetId, writes})).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"name.setRange", name:"Tracked", sheetId, ...source})).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"conditionalFormat.create", sheetId, definition:{condition:{type:"formula",formula:options.conditionalFormula},format:{bgColor:"#abcdef"},ranges:[options.conditionalRange]}})).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"dataValidation.create",sheetId,definition:{allowBlank:true,invalidBehavior:"reject",ranges:[options.validationRange],condition:{kind:"list",source:{kind:"reference",formula:row ? "=$E$4:$E$5" : "=$D$4:$E$4"},formulaAnchor:options.validationRange.start}}})).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"cells.merge",sheetId,range:options.mergeRange,mode:"all",coveredContent:"reject"})).toMatchObject({status:"committed"});
  return session;
}
async function change(session: WorkbookSession, axis: "row" | "column", operation: "insert" | "delete", index: number, count: number) {
  const before = session.snapshot();
  expect(await session.execute({kind:"sheet.spliceAxis",sheetId,axis,operation,index,count})).toMatchObject({status:"committed"});
  const after = session.snapshot(), projection = capture(session);
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(capture(session)).toEqual(projection);
  return projection;
}
it.each(["row","column"] as const)("%s insertion and inverse deletion preserve all reference owners and exact history", async axis => {
  const session = await setup(axis,false), baseline = capture(session);
  const shifted = await change(session,axis,"insert",1,1);
  expect(shifted).toEqual(projectExpected(axis === "row" ? {
    conditionalFormula:"=$E5>0",conditionalRange:range(4,1,5,1),formula:"=SUM(E5:E6)",mergeRange:range(7,5,8,6),namedRange:range(4,4,5,4),sheetId,validationRange:range(4,2,5,2),validationSource:"=$E$5:$E$6",
  } : {
    conditionalFormula:"=E$4>0",conditionalRange:range(4,4,4,5),formula:"=SUM(E4:F4)",mergeRange:range(6,7,7,8),namedRange:range(3,4,3,5),sheetId,validationRange:range(5,4,5,5),validationSource:"=$E$4:$F$4",
  }));
  expect(await change(session,axis,"delete",1,1)).toEqual(baseline);
  expect(session.snapshot().workbook.cell(sheetId,{row:0,col:0})?.value).toEqual({kind:"number",value:3});
});
it.each(["row","column"] as const)("%s deletion invalidates removed references without rebinding through history and reload", async axis => {
  const session = await setup(axis,true);
  const invalid = await change(session,axis,"delete",3,2);
  expect(invalid.formula).toBe("=SUM(#REF!)");
  expect(invalid.namedRange).toMatchObject({referenceError:ErrorType.REF,sheetId});
  expect(invalid.conditionalFormat).toMatchObject({condition:{type:"formula",formula:"=SUM(#REF!)>0"}});
  expect(invalid.dataValidation).toMatchObject({condition:{kind:"list",source:{kind: "reference", formula: "=#REF!"}, formulaAnchor: axis === "row" ? {row: 0, col: 2} : {row: 1, col: 1}}});
  expect(invalid.merges).toEqual([]);
  const document = session.snapshot().workbook.document(), loaded=loadWorkbookSession(document,{formulaFunctionPacks:[aggregates]},error=>{throw error;});
  expect(loaded.status).toBe("loaded"); if(loaded.status!=="loaded") throw Error(loaded.message);
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(document);expect(capture(loaded.session)).toEqual(invalid);} finally {loaded.session.dispose();}
});
function projectExpected(options: {
  conditionalFormula: string;
  conditionalRange: CellRange;
  formula: string;
  mergeRange: CellRange;
  namedRange: CellRange;
  sheetId: string;
  validationRange: CellRange;
  validationSource: string;
}): StructuralReferenceProjection {
  return {
    conditionalFormat: {
      condition: { type: "formula", formula: options.conditionalFormula },
      ranges: [options.conditionalRange],
    },
    dataValidation: {
      condition: {
        kind: "list",
        source: {kind: "reference", formula: options.validationSource},
        formulaAnchor: options.validationRange.start,
      },
      ranges: [options.validationRange],
    },
    formula: options.formula,
    merges: [{ start: options.mergeRange.start, end: options.mergeRange.end }],
    namedRange: {
      end: options.namedRange.end,
      referenceError: null,
      sheetId: options.sheetId,
      start: options.namedRange.start,
    },
  };
}

function range(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): CellRange {
  return {
    start: { row: startRow, col: startCol },
    end: { row: endRow, col: endCol },
  };
}

it.each(["row", "column"] as const)("%s deletion rewrites cross-sheet single and range references with history and reload", async axis => {
  const session = createWorkbookSession({rows:20,cols:16,formulaFunctionPacks:[aggregates]}, error => {throw error;}); sessions.push(session);
  const source = "sheet-1", report = "sheet-2", row = axis === "row", second = row ? "A2" : "B1";
  expect(await session.pasteText(row ? "10\n20" : "10\t20")).toMatchObject({status:"committed"});
  expect(await session.createSheet("Report")).toMatchObject({status:"committed"});
  expect(await session.pasteText(`=Sheet1!${second}\n=SUM(Sheet1!A1:${second})`)).toMatchObject({status:"committed"});
  session.activateSheet(source); session.goTo(second);
  const before = session.snapshot();
  expect(await session.execute({kind:"sheet.spliceAxis",sheetId:source,axis,operation:"delete",index:1,count:1})).toMatchObject({status:"committed"});
  const after = session.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  expect(after.workbook.cell(report,{row:0,col:0})?.input).toBe("=#REF!");
  expect(after.workbook.cell(report,{row:1,col:0})).toMatchObject({input:"=SUM(Sheet1!A1:A1)",value:{kind:"number",value:10}});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().workbook.cell(report,{row:0,col:0})?.value).toEqual({kind:"number",value:20});
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  const loaded=loadWorkbookSession(after.workbook.document(),{formulaFunctionPacks:[aggregates]},error=>{throw error;});
  expect(loaded.status).toBe("loaded"); if(loaded.status!=="loaded") throw Error(loaded.message);
  try {
    expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(loaded.session.snapshot().workbook.cell(report,{row:1,col:0})?.value).toEqual({kind:"number",value:10});
  } finally {loaded.session.dispose();}
});
