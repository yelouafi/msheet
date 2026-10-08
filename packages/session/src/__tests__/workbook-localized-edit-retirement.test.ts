import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId="sheet-1", cell={row:1,col:1};
it.each(["fr","en"] as const)("opens canonical formulas with independent %s vocabulary and decimal-comma separators",async functionLanguage=>{
  const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:[aggregates]},error=>{throw error;});
  try {
    expect(await session.execute({kind:"workbook.setSettings",settings:{locale:"fr-FR",decimalSeparator:",",functionLanguage}})).toMatchObject({status:"committed"});
    const input=functionLanguage==="fr"?"=SOMME(A1;B1)":"=SUM(A1;B1)";
    session.goTo("B2"); session.beginEdit(input);
    expect(await session.commitEdit()).toMatchObject({status:"committed"});
    expect(session.snapshot().workbook.cell(sheetId,cell)?.input).toBe("=SUM(A1,B1)");
    const before=session.snapshot(); session.beginEdit();
    expect(session.snapshot().editing).toMatchObject({cell,input});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(await session.commitEdit()).toMatchObject({status:"unchanged"});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("reopens a date after a locale change and preserves its value through localized recommit and history",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    expect(session.snapshot().workbook.settings.locale).toBe("en-US");
    session.goTo("B2"); session.beginEdit("2/1/2024");
    expect(await session.commitEdit()).toMatchObject({status:"committed"});
    const original=session.snapshot();
    expect(await session.execute({kind:"workbook.setSettings",settings:{locale:"fr-FR"}})).toMatchObject({status:"committed"});
    const localized=session.snapshot(); session.beginEdit();
    expect(session.snapshot().editing).toMatchObject({cell,input:"1/2/2024"});
    expect(session.snapshot().workbook.cell(sheetId,cell)?.value).toEqual(original.workbook.cell(sheetId,cell)?.value);
    expect(session.snapshot().workbook).toBe(localized.workbook); expect(session.snapshot().history).toEqual(localized.history);
    // Recommitting the localized date records the new authored spelling.
    expect(await session.commitEdit()).toMatchObject({status:"committed"});
    const recommitted=session.snapshot();
    expect(recommitted.workbook.cell(sheetId,cell)?.input).toBe("1/2/2024");
    expect(recommitted.workbook.cell(sheetId,cell)?.value).toEqual(original.workbook.cell(sheetId,cell)?.value);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(localized.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(recommitted.workbook.document());
    await session.undo();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    session.beginEdit(); expect(session.snapshot().editing?.input).toBe("2/1/2024"); session.cancelEdit();
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(localized.workbook.document());
    session.beginEdit(); expect(session.snapshot().editing?.input).toBe("1/2/2024");
  } finally {session.dispose();}
});
