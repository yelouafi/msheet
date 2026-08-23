import { describe, expect, expectTypeOf, it } from "vitest";
import type { CellData, CellFormat } from "@msheet/core/types";
import {
  applyWorkbookCellInputMutation,
  applyWorkbookCellTransferPayload,
  areWorkbookCellFormatsEqual,
  areWorkbookCellsEqual,
  captureWorkbookCellTransferPayload,
  cloneWorkbookCell,
  cloneWorkbookCellTransferPayload,
  createWorkbookCellTransferWrite,
  projectWorkbookCellMutation,
  type CellDataMutationOperation,
  SpreadsheetEngine,
  type WorkbookCellTransferPayload,
  type WorkbookCellTransferField,
  WORKBOOK_CELL_MUTATION_FIELD_POLICY,
} from "../index";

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

describe("Workbook cell transfer contract", () => {
  it("is compile-time exhaustive over CellData fields, operations, and transfer keys", () => {
    expectTypeOf<keyof typeof WORKBOOK_CELL_MUTATION_FIELD_POLICY>()
      .toEqualTypeOf<keyof CellData>();
    expectTypeOf<keyof typeof WORKBOOK_CELL_MUTATION_FIELD_POLICY.input.operations>()
      .toEqualTypeOf<CellDataMutationOperation>();
    expectTypeOf<keyof WorkbookCellTransferPayload>().toEqualTypeOf<
      "input" | "format" | "hyperlink" | "note" | "commentThread"
    >();
    expectTypeOf<WorkbookCellTransferField<"copy">>()
      .toEqualTypeOf<WorkbookCellTransferField<"cut">>();
    expectTypeOf<WorkbookCellTransferField<"copy">>()
      .toEqualTypeOf<WorkbookCellTransferField<"fillCopy">>();
  });

  it("captures and clones only ordinary-transfer fields deeply", () => {
    const source = createRichCell();
    const payload = captureWorkbookCellTransferPayload(source);
    const clonedPayload = cloneWorkbookCellTransferPayload(payload);

    expect(payload).toEqual({
      input: "=A1",
      format: source.format,
      hyperlink: source.hyperlink,
      note: source.note,
      commentThread: source.commentThread,
    });
    expect(payload).not.toHaveProperty("value");
    expect(payload).not.toHaveProperty("source");
    expect(payload).not.toHaveProperty("spill");

    source.format!.iconSet!.iconIndex = 0;
    if (source.hyperlink?.kind === "range") source.hyperlink.range.start.row = 9;
    source.note!.text = "Changed";
    source.commentThread!.comments[0]!.text = "Changed";
    expect(clonedPayload.format?.iconSet?.iconIndex).toBe(2);
    expect(clonedPayload.hyperlink).toMatchObject({
      kind: "range",
      range: { start: { row: 2, col: 3 } },
    });
    expect(clonedPayload.note?.text).toBe("Review");
    expect(clonedPayload.commentThread?.comments[0]?.text).toBe("Looks good");
  });

  it("deeply clones and compares every CellData field through the policy", () => {
    const source = createRichCell();
    const clone = cloneWorkbookCell(source);
    expect(clone).toEqual(source);
    for (const field of Object.keys(WORKBOOK_CELL_MUTATION_FIELD_POLICY) as Array<keyof CellData>) {
      expect(areWorkbookCellsEqual(
        { input: "", value: null, [field]: source[field] } as CellData,
        { input: "", value: null, [field]: clone[field] } as CellData,
      ), field).toBe(true);
    }
    expect(areWorkbookCellsEqual(source, clone)).toBe(true);

    (source.value as { kind: "number"; value: number }).value = 7;
    if (source.spill?.kind === "child") source.spill.anchor.row = 8;
    source.format!.iconSet!.iconIndex = 0;
    source.commentThread!.persons[0]!.displayName = "Changed";
    expect(clone.value).toEqual({ kind: "number", value: 42 });
    expect(clone.spill).toEqual({ kind: "child", anchor: { row: 0, col: 0 } });
    expect(clone.format?.iconSet?.iconIndex).toBe(2);
    expect(clone.commentThread?.persons[0]?.displayName).toBe("Reviewer");
    expect(areWorkbookCellsEqual(source, clone)).toBe(false);
  });

  it("interprets fill, sort, structural, and clear behavior from every field policy", () => {
    const source = createRichCell();
    const preserved = createRichCell();
    preserved.hyperlink = { kind: "external", target: "https://example.com/destination" };
    preserved.note = { author: "Grace", text: "destination note" };
    preserved.commentThread = undefined;
    const generated: CellData = {
      input: "43",
      value: { kind: "number", value: 43 },
      source: { kind: "number", fractionDigits: 0, isPercent: false },
    };

    const filled = applyWorkbookCellInputMutation(generated, preserved, {
      operation: "fillSeries",
      source,
    });
    expect(filled).toEqual({
      ...generated,
      format: source.format,
      hyperlink: preserved.hyperlink,
      note: preserved.note,
    });
    expect(filled.spill).toBeUndefined();
    expect(filled.commentThread).toBeUndefined();

    const sorted = projectWorkbookCellMutation("sort", {
      source,
      translated: { input: "=A2" },
      recalculated: {
        input: "=A2",
        value: { kind: "number", value: 84 },
        source: { kind: "formula" },
      },
    });
    expect(sorted).toEqual({
      ...source,
      input: "=A2",
      value: { kind: "number", value: 84 },
      source: { kind: "formula" },
      spill: undefined,
    });

    expect(projectWorkbookCellMutation("structural", { source }))
      .toEqual(source);
    expect(projectWorkbookCellMutation("clearContent", { preserved: source }))
      .toEqual({ input: "", value: null, format: source.format });
    expect(projectWorkbookCellMutation("clearFormatting", { preserved: source }))
      .toEqual({ ...source, format: undefined });
    expect(projectWorkbookCellMutation("clearAll", { preserved: source }))
      .toEqual({ input: "", value: null });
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
    expect(areWorkbookCellFormatsEqual(format, structuredClone(format))).toBe(true);
    for (const field of Object.keys(format) as Array<keyof CellFormat>) {
      const changed = structuredClone(format) as CellFormat;
      delete changed[field];
      expect(areWorkbookCellFormatsEqual(format, changed), field).toBe(false);
    }
  });

  it("applies copied metadata to a recalculated base without copying spill", () => {
    const source = createRichCell();
    const payload = captureWorkbookCellTransferPayload(source);
    const applied = applyWorkbookCellTransferPayload({
      input: "=B2",
      value: { kind: "number", value: 84 },
      source: { kind: "formula" },
    }, payload, { input: "=B2" });

    expect(applied).toMatchObject({
      input: "=B2",
      value: { kind: "number", value: 84 },
      source: { kind: "formula" },
      format: source.format,
      hyperlink: source.hyperlink,
      note: source.note,
      commentThread: source.commentThread,
    });
    expect(applied.spill).toBeUndefined();
  });

  it("uses the same transfer write for parsed and explicitly materialized cells", () => {
    let engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "stale");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/stale",
    });

    const formulaPayload: WorkbookCellTransferPayload = {
      input: "=A2",
      format: { bold: true },
      note: { author: "Ada", text: "copied" },
    };
    expect(engine.writeCells([createWorkbookCellTransferWrite({
      sheetId,
      row: 0,
      col: 0,
    }, formulaPayload, {
      input: "=B2",
      formulaMode: "canonical",
    })])).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "=B2",
      source: { kind: "formula" },
      format: { bold: true },
      note: { author: "Ada", text: "copied" },
    });
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toBeUndefined();

    const materializedPayload: WorkbookCellTransferPayload = {
      input: "generated",
      commentThread: createRichCell().commentThread,
    };
    expect(engine.writeCells([createWorkbookCellTransferWrite({
      sheetId,
      row: 2,
      col: 2,
    }, materializedPayload, {
      materialization: {
        value: { kind: "number", value: 99 },
        source: { kind: "number", fractionDigits: 0, isPercent: false },
      },
    })])).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 2, 2)).toMatchObject({
      input: "generated",
      value: { kind: "number", value: 99 },
      source: { kind: "number", fractionDigits: 0, isPercent: false },
      commentThread: materializedPayload.commentThread,
    });
  });

  it("clears every absent optional transfer field at the destination", () => {
    let engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 1, 1, "stale");
    engine.formatCells(sheetId, [{ row: 1, col: 1 }], { bold: true });
    engine.setCellHyperlink(sheetId, 1, 1, {
      kind: "external",
      target: "https://example.com/stale",
    });
    const document = engine.createWorkbookDocument();
    const target = document.sheets[sheetId]!.cells["1,1"]!;
    target.note = { author: "Ada", text: "stale" };
    target.commentThread = createRichCell().commentThread;
    engine = SpreadsheetEngine.fromDocument(document, { persistence: null });

    expect(engine.writeCells([createWorkbookCellTransferWrite({
      sheetId,
      row: 1,
      col: 1,
    }, { input: "plain" })])).toMatchObject({ ok: true });
    expect(engine.getCellData(sheetId, 1, 1)).toEqual({
      input: "plain",
      value: "plain",
      source: { kind: "text" },
    });
  });

  it("uses the transfer candidate for data-validation preview before commit", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "wholeNumber",
      operator: "greaterThan",
      operand: 5,
      invalidBehavior: "reject",
      allowBlank: false,
    });

    expect(engine.writeCells([createWorkbookCellTransferWrite({
      sheetId,
      row: 0,
      col: 0,
    }, {
      input: "2",
      note: { author: "Ada", text: "must not commit" },
    })])).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({ input: "10" });
    expect(engine.getCellData(sheetId, 0, 0)?.note).toBeUndefined();
  });
});
