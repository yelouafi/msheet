import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPasteSpecialReadModel} from "../workbook-paste-special";
it("offers all captured modes, normalizes incompatible options and disables edits during cell editing", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).enabled).toBe(false);
  session.copySelection();
  const options = {mode: "values" as const, operation: "multiply" as const, skipBlanks: true, transpose: true};
  const values = getWorkbookPasteSpecialReadModel(session.snapshot(), options);
  expect(values.pasteTypeOptions.filter(option => option.enabled)).toHaveLength(5);
  expect(values.command.options.operation).toBe("multiply");
  for (const option of values.pasteTypeOptions) {
    expect(option.command).toEqual({kind: "session.pasteSpecial", options: {mode: option.mode, operation: "none", transpose: false, skipBlanks: false}});
    expect(Object.isFrozen(option.command.options)).toBe(true);
  }
  const widths = getWorkbookPasteSpecialReadModel(session.snapshot(), {...options, mode: "column-width"});
  expect(widths.command.options).toEqual({mode: "column-width", operation: "none", skipBlanks: false, transpose: false});
  expect(widths.operationOptions.some(option => option.enabled)).toBe(false);
  session.beginEdit();
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).pasteTypeOptions.every(option => !option.enabled)).toBe(true);
  expect(values.enabled).toBe(true); session.dispose();
});
