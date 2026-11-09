import {expect, it} from "vitest";
import {buildFormulaAxisReferenceLabel} from "../index";

it("builds relative and absolute whole-axis labels with quoted sheet prefixes", () => {
  const context = {editingSheetId: "sheet-1", sheets: {"sheet-1": {name: "Sheet1"}, "sheet-2": {name: "O'Brien Data"}}};
  expect(buildFormulaAxisReferenceLabel({axis: "columns", start: 2, end: 4, absolute: false}, "sheet-1", context)).toBe("C:E");
  expect(buildFormulaAxisReferenceLabel({axis: "columns", start: 2, end: 2, absolute: true}, "sheet-1", context)).toBe("$C:$C");
  expect(buildFormulaAxisReferenceLabel({axis: "rows", start: 2, end: 4, absolute: false}, "sheet-1", context)).toBe("3:5");
  expect(buildFormulaAxisReferenceLabel({axis: "rows", start: 4, end: 4, absolute: true}, "sheet-2", context)).toBe("'O''Brien Data'!$5:$5");
  expect(buildFormulaAxisReferenceLabel({axis: "columns", start: 1, end: 1, absolute: false}, "sheet-2", context)).toBe("'O''Brien Data'!B:B");
});
