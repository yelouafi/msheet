import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {expect, it, vi} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookDataValidationEditor} from "../runtime";

it("keeps Arabic decimal operands ASCII-safe when reopening and reapplying", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "ar-EG"}})).status).toBe("committed");
    const editor = createWorkbookDataValidationEditor(session);
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "decimal", operator: "between", operand: 1.5, operand2: 2.5})).toEqual({ok: true, changed: true});
    const readModel = createWorkbookDataValidationEditor(session).read();
    expect(readModel?.numericOperandText).toBe("1٫5");
    expect(readModel?.numericOperand2Text).toBe("2٫5");
    expect(readModel?.numericOperandText).not.toMatch(/[٠-٩]/);
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "decimal", operator: "between", operand: readModel!.numericOperandText!, operand2: readModel!.numericOperand2Text!})).toMatchObject({ok: true});
    expect(editor.read()?.activeRule?.condition).toMatchObject({kind: "number", operand: {kind: "literal", value: 1.5}, operand2: {kind: "literal", value: 2.5}});
  } finally {session.dispose();}
});

it("reapplies Arabic-localized date operands without changing serials and preserves history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "ar-EG", dateOrderPreference: "dmy"}})).status).toBe("committed");
    const editor = createWorkbookDataValidationEditor(session);
    const before = session.snapshot().workbook.document();
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "date", operator: "between", operand: "01/08/2026", operand2: "31/08/2026"})).toEqual({ok: true, changed: true});
    const authored = session.snapshot().workbook.document();
    const readModel = createWorkbookDataValidationEditor(session).read();
    expect(readModel?.numericOperandText).toContain("2026");
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "date", operator: "between", operand: readModel!.numericOperandText!, operand2: readModel!.numericOperand2Text!})).toMatchObject({ok: true});
    expect(editor.read()?.activeRule?.condition).toMatchObject({mode: "date", operand: {kind: "literal", value: buildDateSerial(2026, 8, 1)}, operand2: {kind: "literal", value: buildDateSerial(2026, 8, 31)}});
    const reapplied = session.snapshot().workbook.document();
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(authored);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(authored);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(reapplied);
  } finally {session.dispose();}
});

for (const kind of ["numeric", "custom"] as const) {
  it(`authors, localizes and copies ${kind} formula validation with exact history`, async () => {
    const session = createWorkbookSession({rows: 10, cols: 8, formulaFunctionPacks: [aggregates, logical]}, error => {throw error;});
    try {
      await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
      session.goTo(kind === "custom" ? "A1:A2" : "A1");
      const editor = createWorkbookDataValidationEditor(session);
      expect(await editor.dispatchCommand(kind === "numeric"
        ? {kind: "applyNumericRule", mode: "decimal", operator: "greaterThanOrEqual", operand: "=SOMME(B1;1)"}
        : {kind: "applyCustomFormulaRule", formula: '=ET(A1>0;B1="oui")', allowBlank: false})).toEqual({ok: true, changed: true});
      const original = kind === "numeric"
        ? {kind: "number", operand: {kind: "formula", formula: "=SUM(B1,1)"}, formulaAnchor: {row: 0, col: 0}}
        : {kind: "customFormula", formula: '=AND(A1>0,B1="oui")', formulaAnchor: {row: 0, col: 0}};
      expect(editor.read()?.activeRule?.condition).toMatchObject(original);
      expect(editor.read()).toMatchObject(kind === "numeric" ? {numericOperandText: "=SOMME(B1;1)"} : {customFormulaText: '=ET(A1>0;B1="oui")'});
      const before = session.snapshot().workbook.document();
      session.copySelection(); session.goTo("D1");
      expect((await session.pasteSpecial({mode: "validation", operation: "none", transpose: false, skipBlanks: false})).status).toBe("committed");
      const copied = createWorkbookDataValidationEditor(session).read()?.activeRule;
      expect(copied?.condition).toMatchObject(kind === "numeric"
        ? {operand: {kind: "formula", formula: "=SUM(E1,1)"}, formulaAnchor: {row: 0, col: 3}}
        : {kind: "customFormula", formula: '=AND(D1>0,E1="oui")', formulaAnchor: {row: 0, col: 3}});
      if (kind === "custom") expect(copied?.ranges).toEqual([{start: {row: 0, col: 3}, end: {row: 1, col: 3}}]);
      const after = session.snapshot().workbook.document();
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
      expect(createWorkbookDataValidationEditor(session).read()?.activeRule).toBeNull();
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    } finally {session.dispose();}
  });
}
