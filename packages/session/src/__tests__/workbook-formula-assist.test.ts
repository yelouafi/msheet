import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookFormulaAssistReadModel } from "../workbook-formula-assist";
it("inherits string-literal completion suppression and resumes after the closing quote", () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {});
  try {
    session.beginEdit('=IF("a""SUM",1,2)');
    for (const [input, cursor] of [
      ['=IF("a""SUM",1,2)', 11], ['=IF("a""SUM', 11],
      ['=IF("a\\SUM",1,2)', 10], ['=IF("a\\SUM', 10],
    ] as const) {
      session.setEditInput(input, cursor);
      const before = session.snapshot();
      expect(getWorkbookFormulaAssistReadModel(before)).toMatchObject({
        status: "available", result: {autocomplete: null}, autocompleteIndex: -1,
      });
      expect(session.applyFormulaCompletion("function:sum")).toBe(false);
      expect(session.snapshot()).toBe(before);
      expect(session.snapshot().editing).toMatchObject({input, selectionStart: cursor, selectionEnd: cursor});
    }
    session.setEditInput('="a""b\\"SUM', 11);
    const model = getWorkbookFormulaAssistReadModel(session.snapshot());
    if (model.status !== "available") throw Error("Expected formula assistance");
    expect(model.result.autocomplete?.suggestions.map(suggestion => suggestion.label)).toEqual(["SUM", "SUMIF", "SUMIFS", "SUMPRODUCT"]);
    expect(session.applyFormulaCompletion("function:sum")).toBe(true);
    expect(session.snapshot().editing).toMatchObject({input: '="a""b\\"SUM(', selectionStart: 12, selectionEnd: 12});
    expect(session.snapshot().history.undoDepth).toBe(0);
  } finally {session.dispose();}
});

it("applies current completions with text/caret together and exposes signature help", () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {});
  session.beginEdit("=SU"); const model = getWorkbookFormulaAssistReadModel(session.snapshot());
  if (model.status !== "available") throw new Error("Expected assist");
  const suggestion = model.result.autocomplete?.suggestions.find(item => item.label === "SUM");
  expect(suggestion).toBeDefined();
  expect(session.applyFormulaCompletion(suggestion!.key)).toBe(true);
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(", selectionStart: 5, selectionEnd: 5});
  expect(getWorkbookFormulaAssistReadModel(session.snapshot())).toMatchObject({status: "available", result: {signature: {functionId: "sum"}}});
  expect(session.snapshot().history.undoDepth).toBe(0); session.dispose();
});
it("rejects stale suggestions and disables assist for selections and committing drafts", async () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {}); session.beginEdit("=SU");
  const model = getWorkbookFormulaAssistReadModel(session.snapshot());
  if (model.status !== "available") throw new Error("Expected assist");
  const key = model.result.autocomplete!.suggestions[0].key;
  session.setEditInput("text"); const before = session.snapshot();
  expect(session.applyFormulaCompletion(key)).toBe(false); expect(session.snapshot()).toBe(before);
  session.setEditInput("=SU", 1, 3); expect(getWorkbookFormulaAssistReadModel(session.snapshot()).status).toBe("inactive");
  session.setEditInput("1"); const pending = session.commitEdit();
  expect(getWorkbookFormulaAssistReadModel(session.snapshot()).status).toBe("inactive"); await pending;
  session.dispose();
});
it("reports calculation limits without disturbing the active draft", () => {
  const session = createWorkbookSession({calculationLimits: {maxCellReads: 1}}, () => {}); session.beginEdit("=SU");
  const before = session.snapshot(); expect(getWorkbookFormulaAssistReadModel(before)).toEqual({status: "calculationLimit"});
  expect(session.applyFormulaCompletion("SUM")).toBe(false); expect(session.snapshot()).toBe(before); session.dispose();
});

it("cycles completion choices, dismisses without cancelling, and reopens for a new draft", () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {}); session.beginEdit("=S");
  const first = getWorkbookFormulaAssistReadModel(session.snapshot()); if (first.status !== "available") throw new Error("Expected assist");
  const suggestions = first.result.autocomplete!.suggestions;
  expect(suggestions.length).toBeGreaterThan(1);
  expect(session.handleFormulaAssistKey("ArrowUp")).toBe(true);
  expect(getWorkbookFormulaAssistReadModel(session.snapshot())).toMatchObject({autocompleteIndex: suggestions.length - 1});
  session.handleFormulaAssistKey("ArrowDown");
  expect(session.handleFormulaAssistKey("Escape")).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=S");
  expect(getWorkbookFormulaAssistReadModel(session.snapshot())).toMatchObject({result: {autocomplete: null}});
  expect(session.handleFormulaAssistKey("Escape")).toBe(false);
  session.setEditInput("=SU"); expect(session.handleFormulaAssistKey("Tab")).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUM("); expect(session.snapshot().history.undoDepth).toBe(0);
  session.dispose();
});
it("selects and applies valid signature options without committing the edit", () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {});
  session.beginEdit("=SUBTOTAL(9,A1:A3)"); session.setEditSelection(11, 11);
  const before = session.snapshot(); expect(session.applyFormulaSignatureOption("999")).toBe(false); expect(session.snapshot()).toBe(before);
  expect(session.handleFormulaAssistKey("ArrowDown")).toBe(true);
  expect(session.handleFormulaAssistKey("Enter")).toBe(true);
  expect(session.snapshot().editing).toMatchObject({input: "=SUBTOTAL(10,A1:A3)", selectionStart: 12, selectionEnd: 12});
  expect(session.applyFormulaSignatureOption("109")).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUBTOTAL(109,A1:A3)");
  expect(session.snapshot().history.undoDepth).toBe(0); session.dispose();
});

it("validates pointer hover against current choices and preserves history", () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {});
  session.beginEdit("=S");
  expect(session.setFormulaAssistIndex("autocomplete", 1)).toBe(true);
  expect(getWorkbookFormulaAssistReadModel(session.snapshot())).toMatchObject({autocompleteIndex: 1});
  const before = session.snapshot();
  for (const index of [-1, 0.5, NaN, Infinity, 99999]) expect(session.setFormulaAssistIndex("autocomplete", index)).toBe(false);
  expect(session.setFormulaAssistIndex("autocomplete", 1)).toBe(true);
  expect(session.snapshot()).toBe(before);
  session.setEditInput("=SUBTOTAL(9,A1:A3)", 11);
  expect(session.setFormulaAssistIndex("signature", 0)).toBe(true);
  expect(session.handleFormulaAssistKey("Enter")).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUBTOTAL(1,A1:A3)");
  session.setEditInput("plain");
  const plain = session.snapshot();
  expect(session.setFormulaAssistIndex("autocomplete", 0)).toBe(false);
  expect(session.snapshot()).toBe(plain);
  expect(session.snapshot().history.undoDepth).toBe(0);
  session.dispose();
});

it("picks references through cell selection without committing the formula", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("=");
  await session.selectCell("sheet-1", {row: 1, col: 1});
  expect(session.snapshot().editing?.input).toBe("=B2");
  await session.selectCell("sheet-1", {row: 3, col: 2}, true);
  expect(session.snapshot().editing?.input).toBe("=B2:C4");
  expect(session.snapshot().history.undoDepth).toBe(0);
  session.dispose();
});

it("keeps autocomplete hidden while moving inside an existing formula and resumes it on typing", async () => {
  const session = createWorkbookSession({formulaFunctionPacks: [aggregates]}, () => {});
  try {
    await session.pasteText("12"); await session.commitNameBoxValue("HT");
    session.selectCell("sheet-1", {row: 0, col: 1}); await session.pasteText("=SUM(HT)");
    session.beginEdit(); session.setEditSelection(6, 6);
    const existing = getWorkbookFormulaAssistReadModel(session.snapshot());
    expect(existing).toMatchObject({status: "available", result: {autocomplete: null, signature: {functionId: "sum"}}});
    session.setEditInput("=SUM(H", 6);
    const typed = getWorkbookFormulaAssistReadModel(session.snapshot());
    expect(typed.status).toBe("available");
    if (typed.status !== "available") throw Error("Expected formula assistance");
    expect(typed.result.autocomplete?.suggestions.some(item => item.label === "HT")).toBe(true);
    expect(session.handleFormulaAssistKey("Escape")).toBe(true);
    session.setEditSelection(5, 5); session.setEditSelection(6, 6);
    expect(getWorkbookFormulaAssistReadModel(session.snapshot())).toMatchObject({status: "available", result: {autocomplete: null}});
    session.setEditInput("=SUM(HT", 7);
    const resumed = getWorkbookFormulaAssistReadModel(session.snapshot());
    expect(resumed.status).toBe("available");
    if (resumed.status !== "available") throw Error("Expected resumed formula assistance");
    expect(resumed.result.autocomplete?.suggestions.some(item => item.label === "HT")).toBe(true);
  } finally {session.dispose();}
});
