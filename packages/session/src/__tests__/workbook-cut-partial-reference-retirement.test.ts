import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, type WorkbookSessionCommand} from "../runtime";
const sheetId = "sheet-1", ownerCell = {row: 2, col: 7};
const partial = {start: {row: 0, col: 0}, end: {row: 1, col: 2}};
const fixtures = ["cell formula range token", "repeated-qualified cell formula reference range", "range hyperlink target", "rectangular named range", "general defined-name formula range token", "conditional-format formula range token", "data-validation formula range token", "data-validation list range"] as const;
it.each(fixtures.flatMap(name => [false, true].map(cross => ({name, cross}))))("rejects the original partially intersecting $name (cross-sheet: $cross)", async ({name, cross}) => {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const execute = async (command: WorkbookSessionCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  try {
    await execute({kind: "sheet.rename", sheetId, name: "Inputs"}); await s.pasteText("10\t20\n30\t40");
    if (cross) await s.createSheet("Report"); const target = s.snapshot().activeSheetId;
    switch (name) {
      case "cell formula range token":
      case "repeated-qualified cell formula reference range":
        await execute({kind: "cells.write", sheetId, writes: [{...ownerCell, input: name === "cell formula range token" ? "=SUM(A1:C2)" : "=Inputs!A1:Inputs!C2"}]}); break;
      case "range hyperlink target":
        await execute({kind: "cells.write", sheetId, writes: [{...ownerCell, input: "Jump"}]});
        await execute({kind: "cells.annotate", sheetId, writes: [{...ownerCell, hyperlink: {kind: "range", sheetId, range: partial}}]}); break;
      case "rectangular named range":
        await execute({kind: "name.setRange", name: "PartialBlock", sheetId, ...partial}); break;
      case "general defined-name formula range token":
        await execute({kind: "name.setFormula", name: "PartialFormula", sheetId, baseCell: {row: 8, col: 8}, refersTo: "=SUM(A1:C2)"}); break;
      case "conditional-format formula range token":
        await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: ownerCell, end: ownerCell}], condition: {type: "formula", formula: "=SUM(A1:C2)>0"}, format: {bold: true}}}); break;
      case "data-validation formula range token":
        await execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: ownerCell, end: ownerCell}], condition: {kind: "customFormula", formula: "=SUM(A1:C2)>0", formulaAnchor: ownerCell}, invalidBehavior: "warn", allowBlank: true}}); break;
      case "data-validation list range":
        await execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: ownerCell, end: ownerCell}], condition: {kind: "list", source: {kind: "range", sheetId, range: partial}}, invalidBehavior: "warn", allowBlank: true}}); break;
    }
    s.activateSheet(sheetId); s.goTo("A1:B2"); expect(s.cutSelection()).toMatchObject({status: "cut"});
    s.activateSheet(target); s.goTo("D4"); const before = s.snapshot();
    const publications: unknown[] = []; const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangeMove"});} finally {unsubscribe();}
    expect(s.snapshot()).toBe(before); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(publications).toEqual([]); expect(s.snapshot().clipboard?.mode).toBe("cut");
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("10");
    expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})).toBeUndefined();
  } finally {s.dispose();}
});
