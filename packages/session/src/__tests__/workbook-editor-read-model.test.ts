import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import { createWorkbookSession, getWorkbookEditorReadModel, getWorkbookFormulaReferencesReadModel } from "../runtime";
it("preserves exact editor text and colors a multi-area name only once", async () => {
  const session = createWorkbookSession({}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "name.setFormula", sheetId, name: "Areas", baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1,Sheet1!$C$3)"});
  expect(getWorkbookEditorReadModel(session.snapshot())).toBeNull();
  session.beginEdit("  +Areas+B2");
  const before = session.snapshot(), model = getWorkbookEditorReadModel(before)!;
  expect(model.formulaAssist.refTextSegments.map(segment => segment.text).join("")).toBe("  +Areas+B2");
  expect(model.formulaAssist.refTextSegments.filter(segment => segment.color).map(segment => segment.text)).toEqual(["Areas", "B2"]);
  expect(Object.isFrozen(model.formulaAssist.refTextSegments)).toBe(true);
  session.setEditInput("plain text");
  expect(getWorkbookEditorReadModel(session.snapshot())?.formulaAssist.refTextSegments).toEqual([{text: "plain text"}]);
  expect(getWorkbookEditorReadModel(before)).toEqual(model);
  session.dispose();
});
it("keeps a budget-limited draft visible with uncolored text", () => {
  const session = createWorkbookSession({calculationLimits: {maxExpressionSteps: 4, maxCellReads: 10}}, () => {});
  session.beginEdit("=A1:B3");
  expect(getWorkbookEditorReadModel(session.snapshot())).toMatchObject({referencesStatus: "calculationLimit",
    formulaAssist: {refTextSegments: [{text: "=A1:B3"}]}});
  session.dispose();
});

it("colors named and ordinary references while retaining the exact edit buffer",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});const sheetId="sheet-1";
  try {
    expect((await session.execute({kind:"name.setRange",name:"Sales",sheetId,start:{row:1,col:1},end:{row:2,col:2}})).status).toBe("committed");
    session.beginEdit("=SUM(Sales)+A1");const before=session.snapshot(),references=getWorkbookFormulaReferencesReadModel(before);
    expect(references.status).toBe("available");if(references.status!=="available")throw Error("Expected references");
    expect(references.refs.map(ref=>ref.label)).toEqual(["Sales","A1"]);
    expect(references.refs[0]).toMatchObject({cells:[{row:1,col:1},{row:2,col:2}],sheet:"Sheet1"});
    const segments=getWorkbookEditorReadModel(before)!.formulaAssist.refTextSegments;
    expect(segments).toEqual([{text:"="},{text:"SUM("},{text:"Sales",color:references.refs[0].color},{text:")+"},{text:"A1",color:references.refs[1].color}]);
    expect(segments.map(segment=>segment.text).join("")).toBe(before.editing!.input);expect(Object.isFrozen(segments)).toBe(true);expect(session.snapshot()).toBe(before);
    session.setEditInput("=A2");expect(getWorkbookEditorReadModel(before)!.formulaAssist.refTextSegments).toEqual(segments);
  }finally{session.dispose();}
});
