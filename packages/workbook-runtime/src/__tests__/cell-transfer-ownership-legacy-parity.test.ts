import {expect, expectTypeOf, it} from "vitest";
import type {CellData, CellFormat} from "@msheet/core/types";
import type {AuthoredCell} from "../model/workbook";
import {CELL_TRANSFER_FIELD_POLICY, createCellTransferRecord} from "../features/cell-transfer-record";
import {ownData} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
function createRichCell(): CellData {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {
    input: "=A1",
    value: { kind: "number", value: 42 },
    source: { kind: "formula" },
    format: {
      bold: true,
      locked: false,
      hiddenFormula: true,
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    },
    spill: { kind: "child", anchor: { row: 0, col: 0 } },
    hyperlink: {
      kind: "range",
      sheetId: "sheet-2",
      range: {
        start: { row: 2, col: 3 },
        end: { row: 4, col: 5 },
      },
    },
    note: { author: "Ada", text: "Review" },
    commentThread: {
      persons: [{ id: personId, displayName: "Reviewer" }],
      comments: [{
        id: "22222222-2222-4222-8222-222222222222",
        personId,
        createdAt: "2026-08-22T10:00:00.000Z",
        text: "Looks good",
      }],
    },
  };
}

it("covers every authored transfer field and all four transfer operations at compile time", () => {
  expectTypeOf<keyof typeof CELL_TRANSFER_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredCell>();
  type Policy = typeof CELL_TRANSFER_FIELD_POLICY;
  type Operation = Parameters<typeof createCellTransferRecord>[0]["operation"];
  type OperationsByField = {[Field in keyof AuthoredCell]-?: keyof Policy[Field]};
  expectTypeOf<OperationsByField>().toEqualTypeOf<{[Field in keyof AuthoredCell]-?: Operation}>();
  expectTypeOf<Operation>().toEqualTypeOf<"move" | "copy" | "fillCopy" | "fillSeries">();
  type DifferentSources<Left extends Operation, Right extends Operation> = {[Field in keyof Policy]:
    Policy[Field][Left] extends Policy[Field][Right]
      ? Policy[Field][Right] extends Policy[Field][Left] ? never : Field : Field}[keyof Policy];
  expectTypeOf<DifferentSources<"copy", "move">>().toEqualTypeOf<never>();
  expectTypeOf<DifferentSources<"copy", "fillCopy">>().toEqualTypeOf<never>();
  expectTypeOf<DifferentSources<"copy", "fillSeries">>().toEqualTypeOf<"hyperlink" | "note" | "commentThread">();
  type TransferredField<Kind extends Operation> = {[Field in keyof Policy]:
    Policy[Field][Kind] extends "source" | "preparedContent" ? Field : never}[keyof Policy];
  expectTypeOf<TransferredField<"copy">>().toEqualTypeOf<keyof AuthoredCell>();
  expectTypeOf<TransferredField<"copy">>().toEqualTypeOf<TransferredField<"move">>();
  expectTypeOf<TransferredField<"copy">>().toEqualTypeOf<TransferredField<"fillCopy">>();
  expectTypeOf<keyof ReturnType<typeof createCellTransferRecord>>().toEqualTypeOf<"content" | "format" | "hyperlink" | "note" | "commentThread">();
  expectTypeOf<Extract<keyof ReturnType<typeof createCellTransferRecord>, "input" | "value" | "source" | "spill">>().toEqualTypeOf<never>();
  for (const field of Object.keys(CELL_TRANSFER_FIELD_POLICY) as (keyof AuthoredCell)[]) {
    expect(CELL_TRANSFER_FIELD_POLICY[field].copy).toBe(CELL_TRANSFER_FIELD_POLICY[field].move);
    expect(CELL_TRANSFER_FIELD_POLICY[field].copy).toBe(CELL_TRANSFER_FIELD_POLICY[field].fillCopy);
  }
});
it("captures and clones only ordinary-transfer fields deeply", () => {
  const source = createRichCell(), content = {kind: "formula" as const, formula: source.input};
  const payload = createCellTransferRecord({operation: "copy", source: {...source, content}, destination: undefined, content});
  const clone = ownData(payload);
  expect(payload).toEqual({content, format: source.format, hyperlink: source.hyperlink, note: source.note, commentThread: source.commentThread});
  for (const field of ["input", "value", "source", "spill"]) expect(payload).not.toHaveProperty(field);
  source.format!.iconSet!.iconIndex = 0;
  if (source.hyperlink?.kind === "range") source.hyperlink.range.start.row = 9;
  source.note!.text = "Changed";
  source.commentThread!.comments[0].text = "Changed";
  expect(clone.format?.iconSet?.iconIndex).toBe(2);
  expect(clone.hyperlink).toMatchObject({kind: "range", range: {start: {row: 2, col: 3}}});
  expect(clone.note?.text).toBe("Review");
  expect(clone.commentThread?.comments[0].text).toBe("Looks good");
});
it("deeply clones and compares every CellData field through the ownership boundary", () => {
  const source = createRichCell(), clone = ownData(source);
  expect(clone).toEqual(source);
  for (const field of Object.keys(source) as (keyof CellData)[]) {
    expect(equalData({input: "", value: null, [field]: source[field]}, {input: "", value: null, [field]: clone[field]}), field).toBe(true);
  }
  expect(equalData(source, clone)).toBe(true);
  (source.value as {kind: "number"; value: number}).value = 7;
  if (source.spill?.kind === "child") source.spill.anchor.row = 8;
  source.format!.iconSet!.iconIndex = 0;
  source.commentThread!.persons[0].displayName = "Changed";
  expect(clone.value).toEqual({kind: "number", value: 42});
  expect(clone.spill).toEqual({kind: "child", anchor: {row: 0, col: 0}});
  expect(clone.format?.iconSet?.iconIndex).toBe(2);
  expect(clone.commentThread?.persons[0].displayName).toBe("Reviewer");
  expect(equalData(source, clone)).toBe(false);
});
  it("compares every currently declared CellFormat field", () => {
    const format: Required<CellFormat> = {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Inter",
      fontSize: 14,
      textColor: "#112233",
      bgColor: "#ddeeff",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 2,
      displayFormat: "0.00",
      displayFormatSource: "auto",
      locked: false,
      hiddenFormula: true,
      dataBar: {
        color: "#336699",
        ratio: 0.75,
        axisRatio: 0.25,
        axisColor: "#000000",
        direction: "positive",
        showValue: false,
      },
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    };
    expect(equalData(format, JSON.parse(JSON.stringify(format)))).toBe(true);
    for (const field of Object.keys(format) as Array<keyof CellFormat>) {
      const changed = JSON.parse(JSON.stringify(format)) as CellFormat;
      delete changed[field];
      expect(equalData(format, changed), field).toBe(false);
    }
  });

