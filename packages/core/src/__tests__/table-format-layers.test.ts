import { expect, it } from "vitest";
import type { CellFormat } from "../types";
import { resolveSpreadsheetTableCellFormat } from "../table-cell-style";

const header = {backgroundColor: "#123456", textColor: "#fff", bold: true};

it("keeps authored colors, table emphasis and conditional overrides in distinct layers", () => {
  const authored = {bgColor: "#abcdef", textColor: "#000000", bold: false, italic: true};
  expect(resolveSpreadsheetTableCellFormat(authored, header)).toEqual({hidden: false, format: {...authored, bold: true}});
  expect(resolveSpreadsheetTableCellFormat(authored, header, {bold: false, bgColor: "#ff0000"})).toEqual({hidden: false,
    format: {...authored, bgColor: "#ff0000", bold: false}});
  expect(authored.bold).toBe(false);
  expect(resolveSpreadsheetTableCellFormat(undefined, header).format).toEqual({bgColor: "#123456", textColor: "#ffffff", bold: true});
});

it("retains conditional semantics after table defaults become ordinary authored formatting", () => {
  const authored: CellFormat = {bold: false, displayFormat: "0.00", locked: false};
  const converted = resolveSpreadsheetTableCellFormat(authored, header).format;
  const rules: (CellFormat | undefined)[] = [undefined, {bold: false}, {bold: true, textColor: "#ff0000"}, {bgColor: "#00ff00", italic: true},
    {iconSet: {iconSet: "3Arrows", iconIndex: 1, showValue: false}}];
  for (const conditional of rules)
    expect(resolveSpreadsheetTableCellFormat(converted, null, conditional)).toEqual(resolveSpreadsheetTableCellFormat(authored, header, conditional));
  expect(converted?.iconSet).toBeUndefined();
});

it("separates hidden content from formatting and detaches nested conditional presentation", () => {
  const conditional: CellFormat = {iconSet: {iconSet: "3Arrows", iconIndex: 1, showValue: false}};
  const result = resolveSpreadsheetTableCellFormat({bgColor: "#abcdef"}, {backgroundColor: null, hidden: true}, conditional);
  expect(result.hidden).toBe(true);
  expect(result.format?.bgColor).toBe("#abcdef");
  result.format!.iconSet!.showValue = true;
  expect(conditional.iconSet?.showValue).toBe(false);
});
