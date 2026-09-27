import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession, getWorkbookFormulaBarReadModel} from "../runtime";
it("shows authored formulas and keeps edit drafts separate from committed content", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("=1+2");
  const before = getWorkbookFormulaBarReadModel(session.snapshot());
  expect(before.input).toBe("=1+2"); expect(before.nameBox.label).toBe("A1");
  session.beginEdit(); session.setEditInput("=4+5");
  const during = getWorkbookFormulaBarReadModel(session.snapshot());
  expect(during.input).toBe("=4+5"); expect(during.nameBox.enabled).toBe(false);
  session.cancelEdit(); expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe("=1+2");
  expect(before.input).toBe("=1+2"); session.dispose();
});

it.each([
  {locale:"en-US",functionLanguage:"en" as const,decimalSeparator:"",separator:","},
  {locale:"fr-FR",functionLanguage:"fr" as const,decimalSeparator:"",separator:";"},
  {locale:"fr-FR",functionLanguage:"en" as const,decimalSeparator:"",separator:";"},
  {locale:"en-US",functionLanguage:"fr" as const,decimalSeparator:"",separator:","},
  {locale:"en-US",functionLanguage:"en" as const,decimalSeparator:",",separator:";"},
  {locale:"fr-FR",functionLanguage:"fr" as const,decimalSeparator:".",separator:","},
])("derives the formula-bar separator from $locale / $functionLanguage / $decimalSeparator",({separator,...settings})=>{
  const session=createWorkbookSession({rows:10,cols:10,settings},error=>{throw error;});
  try {
    const before=session.snapshot();
    expect(getWorkbookFormulaBarReadModel(before).argumentSeparator).toBe(separator);
    session.beginEdit("=1+2");
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).argumentSeparator).toBe(separator);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  }finally{session.dispose();}
});
