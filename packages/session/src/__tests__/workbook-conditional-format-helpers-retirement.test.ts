import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookConditionalFormatEditor, getWorkbookReferenceHighlightsReadModel} from "../runtime";

it("preserves localized range, formula and named-reference editing contracts", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
    const ranges = editor.parseRangeText("A1:B2; C3");
    expect(ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 2, col: 2}, end: {row: 2, col: 2}}]);
    expect(editor.formatRanges(ranges!)).toBe("A1:B2; C3");
    expect(editor.parseRangeText("A1; Z99")).toBeNull();
    editor.setReferenceHighlight({target: "applyRange", ranges: ranges!});
    expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({refs: [{label: "A1:B2", cells: [{row: 0, col: 0}, {row: 1, col: 1}]}, {label: "C3"}]});
    expect(editor.readPanel()?.rangeSeparator).toBe(";");
    expect(editor.normalizeFormulaInputForUi("SOMME(A1;1,5)")).toBe("=SUM(A1,1.5)");
    expect(editor.localizeFormulaForUi("=SUM(A1,1.5)")).toBe("=SOMME(A1;1,5)");
    expect(editor.isFormulaOperandInput("=A1")).toBe(true);
    expect(editor.isFormulaOperandInput("A1")).toBe(false);
    expect(editor.isValidFormulaOperandInput("=A1")).toBe(true);
    expect((await session.execute({kind: "name.setRange", name: "Sales", sheetId: "sheet-1", ...ranges![0]})).status).toBe("committed");
    expect(editor.formatFormulaReferenceRanges(ranges!.slice(0, 1), "sheet-1")).toBe("Sales");
    editor.setReferenceHighlight({target: "formulaInput", input: "=Sales"});
    expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({refs: [{label: "Sales", cells: [{row: 0, col: 0}, {row: 1, col: 1}]}]});
    const inserted = editor.startFormulaReferenceEdit({value: "7", label: "B2", selectionStart: 1, selectionEnd: 1, target: {row: 1, col: 1}, current: {row: 1, col: 1}, sheetId: "sheet-1", replaceNonFormulaValue: true});
    expect(inserted.value).toBe("=B2");
    const replaced = editor.startFormulaReferenceEdit({value: inserted.value, label: "B2:C3", selectionStart: inserted.cursor, selectionEnd: inserted.cursor, target: {row: 1, col: 1}, current: {row: 2, col: 2}, sheetId: "sheet-1", activeState: inserted.referenceState});
    expect(replaced.value).toBe("=B2:C3");
  } finally {editor.dispose(); session.dispose();}
});

it("derives panel settings and selection availability from the current session", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, error => {throw error;});
  const editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€"}});
    await editor.rememberColor("#ABCDEF");
    session.goTo("A1:B2");
    await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 5, format: {bgColor: "#fce8e6"}});
    const panel = editor.readPanel();
    expect(panel).toMatchObject({customColors: ["#abcdef"], formatSettings: {currencySymbol: "€", dateOrderPreference: "browser", decimalSeparator: ",", functionLanguage: "fr", locale: "fr-FR", thousandsSeparator: " "}, rangeSeparator: ";"});
    expect(panel?.allRules).toEqual(session.snapshot().workbook.sheet("sheet-1").conditionalFormats);
    expect(panel?.allRules).toHaveLength(1);
    expect(editor.getActiveSheetId()).toBe("sheet-1");
    expect(editor.getRulesMenuAvailability()).toEqual({clearAll: true, clearSelected: true});
    expect(editor.getCurrentSelectionRangeText()).toBe("A1:B2");
    expect(editor.getCurrentSelectionRanges()).toEqual(session.snapshot().selection.ranges);
    session.goTo("E5");
    expect(editor.getRulesMenuAvailability()).toEqual({clearAll: true, clearSelected: false});
    expect(editor.getCurrentSelectionRangeText()).toBe("E5");
  } finally {editor.dispose(); session.dispose();}
});
