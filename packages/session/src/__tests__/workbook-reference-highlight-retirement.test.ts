import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Highlight contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Highlight contracts must use the current session");});
import {createWorkbookSession, createWorkbookConditionalFormatEditor, getWorkbookReferenceHighlightsReadModel, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
function setup() {const s = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(s); return s;}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
it("owns apply-range and named-formula highlights without document or history writes", async () => {
  const s = setup(), range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect((await s.execute({kind: "name.setRange", name: "Sales", sheetId: "sheet-1", ...range})).status).toBe("committed");
  const editor = createWorkbookConditionalFormatEditor(s), before = s.snapshot();
  try {
    editor.setReferenceHighlight({target: "applyRange", ranges: [range]});
    const apply = s.snapshot(); range.end.row = 9;
    expect(getWorkbookReferenceHighlightsReadModel(apply)).toMatchObject({status: "available", refs: [{label: "A1:B2", sheet: "Sheet1", cells: [{row: 0, col: 0}, {row: 1, col: 1}]}]});
    editor.setReferenceHighlight({target: "formulaInput", input: "=Sales"});
    expect(getWorkbookReferenceHighlightsReadModel(s.snapshot())).toMatchObject({status: "available", refs: [{label: "Sales", sheet: "Sheet1", cells: [{row: 0, col: 0}, {row: 1, col: 1}]}]});
    const named = s.snapshot();
    expect(() => editor.setReferenceHighlight({target: "formulaInput", input: 123 as never})).toThrow(TypeError);
    expect(s.snapshot()).toBe(named);
    editor.setReferenceHighlight(null);
    expect(getWorkbookReferenceHighlightsReadModel(s.snapshot()).status).toBe("inactive");
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toBe(before.history);
    expect(getWorkbookReferenceHighlightsReadModel(apply)).toMatchObject({refs: [{label: "A1:B2"}]});
  } finally {editor.dispose();}
});
it("does not let disposed panel callbacks recreate or clear live highlights", () => {
  const s = setup(), stale = createWorkbookConditionalFormatEditor(s); stale.dispose();
  const current = createWorkbookConditionalFormatEditor(s);
  try {
    current.setReferenceHighlight({target: "formulaInput", input: "=C3"});
    const before = s.snapshot();
    stale.setReferenceHighlight(null); stale.setReferenceHighlight({target: "formulaInput", input: "=A1"});
    expect(s.snapshot()).toBe(before);
    expect(getWorkbookReferenceHighlightsReadModel(before)).toMatchObject({refs: [{label: "C3"}]});
  } finally {current.dispose();}
});
