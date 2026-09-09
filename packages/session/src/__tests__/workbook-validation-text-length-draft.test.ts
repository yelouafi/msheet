import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";

const sheetId = "sheet-1";

it("rejects invalid text-length dialog bounds without changing rules or history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  try {
    const editor = createWorkbookDataValidationEditor(session);
    const initial = session.snapshot().workbook.document();
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "textLength", operator: "between",
      operand: "2", operand2: "4"})).toEqual({ok: true, changed: true});
    const authored = session.snapshot().workbook.document();
    for (const operand of ["1,5", "-1", "1.5", "1e2", "", "   ", "9007199254740992", "=1+"]) {
      for (const field of ["operand", "operand2"] as const) {
        expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "textLength", operator: "between",
          operand: "2", operand2: "4", [field]: operand})).toEqual({ok: false, code: "invalidRule"});
        expect(session.snapshot().workbook.document()).toEqual(authored);
      }
    }
    expect(editor.read()).toMatchObject({numericOperandText: "2", numericOperand2Text: "4"});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(initial);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(authored);
  } finally {session.dispose();}
});

it("authors formula text-length bounds and enforces recalculated bounds after dependency edits", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  try {
    const editor = createWorkbookDataValidationEditor(session);
    const write = (col: number, input: string) => session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
    expect((await write(1, "2")).status).toBe("committed");
    expect((await write(2, "4")).status).toBe("committed");
    expect(await editor.dispatchCommand({kind: "applyNumericRule", mode: "textLength", operator: "between",
      operand: "=B1", operand2: "=C1", allowBlank: false})).toEqual({ok: true, changed: true});
    expect(editor.read()).toMatchObject({numericOperandText: "=B1", numericOperand2Text: "=C1",
      activeRule: {condition: {formulaAnchor: {row: 0, col: 0}}}});
    for (const input of ['="abc"', '="abcd"']) expect((await write(0, input)).status).toBe("committed");
    for (const input of ['="a"', '="abcde"']) expect((await write(0, input)).status).toBe("rejected");
    expect((await write(2, "5")).status).toBe("committed");
    expect((await write(0, '="abcde"')).status).toBe("committed");
    await session.undo(); await session.undo();
    expect((await write(0, '="abcde"')).status).toBe("rejected");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("abcd");
  } finally {session.dispose();}
});
