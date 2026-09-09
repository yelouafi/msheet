import { describe, expect, expectTypeOf, it } from "vitest";
import type {
  ConditionalFormatRule,
  DataValidationRule,
  Worksheet,
} from "@msheet/core/types";
import {
  buildWorkbookRangeTransferPayload,
  cloneWorkbookRangeTransferPayload,
  isWorkbookRangeTransferPayload,
  getWorkbookMutationHistoryScope,
  getWorkbookRangeMutationEffect,
  type WorkbookDocument,
  type WorkbookRangeMutationEffectOperation,
  type WorkbookRangeMutationOperation,
  type WorkbookRangeTransferBuilderInput,
  type WorkbookRangeTransferField,
  type WorkbookRangeTransferPayload,
  WORKBOOK_CELL_MUTATION_FIELD_POLICY,
  WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY,
  WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY,
} from "../index";

interface TestCellPayload {
  input: string;
  metadata: { label: string };
}

describe("Workbook range-transfer contract", () => {
  it("accepts JSON-omitted border sides while rejecting malformed contributions", () => {
    const edge = {start: {style: {color: "#ff0000", width: 2, lineStyle: "dashed" as const}, order: 1}, end: undefined};
    const payload = {cells: {}, borderEdges: {"v:1:0": edge}};
    const isCell = (_value: unknown): _value is never => false;
    expect(isWorkbookRangeTransferPayload(payload, isCell)).toBe(true);
    expect(isWorkbookRangeTransferPayload(JSON.parse(JSON.stringify(payload)), isCell)).toBe(true);
    for (const invalid of [
      {...edge, end: null}, {...edge, extra: true},
      {...edge, start: {...edge.start, style: {...edge.start.style, width: "2"}}},
    ]) expect(isWorkbookRangeTransferPayload({cells: {}, borderEdges: {"v:1:0": invalid}}, isCell)).toBe(false);
  });
  it("is exhaustive over Worksheet/document fields and operation keys", () => {
    expectTypeOf<keyof typeof WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY>()
      .toEqualTypeOf<keyof Worksheet>();
    expectTypeOf<keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY>()
      .toEqualTypeOf<keyof WorkbookDocument>();
    expectTypeOf<
      keyof typeof WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY.cells.operations
    >().toEqualTypeOf<WorkbookRangeMutationOperation>();
    expectTypeOf<
      keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY.sheets.operations
    >().toEqualTypeOf<WorkbookRangeMutationOperation>();
    expectTypeOf<WorkbookRangeMutationOperation>().toEqualTypeOf<
      "transfer" | "referenceMove" | "history"
    >();
    expectTypeOf<WorkbookRangeTransferField>().toEqualTypeOf<
      | "cells"
      | "borderEdges"
      | "conditionalFormats"
      | "dataValidationRules"
      | "columnWidths"
    >();
    expectTypeOf<keyof WorkbookRangeTransferBuilderInput<TestCellPayload>>()
      .toEqualTypeOf<WorkbookRangeTransferField>();
    expectTypeOf<keyof WorkbookRangeTransferPayload<TestCellPayload>>()
      .toEqualTypeOf<WorkbookRangeTransferField>();
    expectTypeOf<WorkbookRangeMutationEffectOperation>().toEqualTypeOf<
      | "fillCopy"
      | "fillSeries"
      | "clearContent"
      | "clearFormatting"
      | "clearAll"
    >();
  });

  it("guards merges from transfer and delegates spills to CellData", () => {
    expect(WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY.merges.operations.transfer)
      .toBe("guard");
    expect(WORKBOOK_CELL_MUTATION_FIELD_POLICY.spill.operations.copy)
      .toBe("exclude");
  });

  it("declares the exact Worksheet stores directly written by clear and fill operations", () => {
    expect(getWorkbookRangeMutationEffect("clearContent")).toEqual({
      kind: "worksheet-fields",
      fields: ["cells"],
    });
    expect(getWorkbookRangeMutationEffect("clearFormatting")).toEqual({
      kind: "worksheet-fields",
      fields: ["cells", "borderEdges", "conditionalFormats"],
    });
    expect(getWorkbookRangeMutationEffect("clearAll")).toEqual({
      kind: "worksheet-fields",
      fields: [
        "cells",
        "borderEdges",
        "conditionalFormats",
        "dataValidationRules",
      ],
    });
    expect(getWorkbookRangeMutationEffect("fillCopy")).toEqual({
      kind: "worksheet-fields",
      fields: [
        "cells",
        "borderEdges",
        "conditionalFormats",
        "dataValidationRules",
      ],
    });
    expect(getWorkbookRangeMutationEffect("fillSeries")).toEqual({
      kind: "worksheet-fields",
      fields: [
        "cells",
        "borderEdges",
        "conditionalFormats",
        "dataValidationRules",
      ],
    });
  });

  it("builds and deeply clones every transferable range-owned store", () => {
    const conditionalFormat: ConditionalFormatRule = {
      id: "cf-1",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      priority: 0,
      condition: { type: "text", operator: "contains", value: "A" },
      format: { bold: true },
    };
    const validationRule: DataValidationRule = {
      id: "dv-1",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: {
        kind: "list",
        source: { kind: "literal", values: ["A", "B"] },
      },
      invalidBehavior: "reject",
      allowBlank: true,
    };
    const payload = buildWorkbookRangeTransferPayload<TestCellPayload>({
      cells: {
        "0,0": { input: "A", metadata: { label: "source" } },
        "0,1": null,
      },
      borderEdges: {
        "horizontal:0:0": {
          end: {
            order: 1,
            style: { color: "#112233", lineStyle: "dashed", width: 2 },
          },
        },
      },
      conditionalFormats: [conditionalFormat],
      dataValidationRules: [validationRule],
      columnWidths: { 0: 120, 1: null },
    });

    const cloned = cloneWorkbookRangeTransferPayload(payload, (cell) => (
      cell ? { ...cell, metadata: { ...cell.metadata } } : null
    ));

    cloned.cells["0,0"]!.metadata.label = "clone";
    cloned.borderEdges!["horizontal:0:0"]!.end!.style.color = "#ffffff";
    cloned.conditionalFormats![0]!.ranges[0]!.start.row = 3;
    const clonedCondition = cloned.dataValidationRules![0]!.condition;
    if (clonedCondition.kind === "list" && clonedCondition.source.kind === "literal") {
      clonedCondition.source.values[0] = "Changed";
    }
    cloned.columnWidths![0] = 240;

    expect(payload.cells["0,0"]!.metadata.label).toBe("source");
    expect(payload.borderEdges!["horizontal:0:0"]!.end!.style.color)
      .toBe("#112233");
    expect(payload.conditionalFormats![0]!.ranges[0]!.start.row).toBe(0);
    expect(
      validationRule.condition.kind === "list"
      && validationRule.condition.source.kind === "literal"
        ? validationRule.condition.source.values
        : [],
    ).toEqual(["A", "B"]);
    expect(payload.columnWidths![0]).toBe(120);
  });

  it("fails closed to document history for unknown or uncovered effects", () => {
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: ["cells", "gridRows"],
    })).toBe("cell-range");
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: ["cells", "borderEdges"],
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: ["futureRangeStore"],
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: ["__proto__"],
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({
      kind: "document-fields",
      fields: ["config"],
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: "cells",
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({
      kind: "worksheet-fields",
      fields: [],
    })).toBe("document");
    expect(getWorkbookMutationHistoryScope({ kind: "unknown" }))
      .toBe("document");
  });
});
