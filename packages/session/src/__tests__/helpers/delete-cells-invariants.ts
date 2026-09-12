import { coordToLabel } from "@msheet/core/cell-address";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { ErrorType } from "@msheet/core/errors";
import type { CellCommentThread, CellCoord, CellRange } from "@msheet/core/types";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
  type DocumentSnapshot,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { expect } from "vitest";
import { SpreadsheetSession } from "../../SpreadsheetSession";

export type DeleteCellsShift = "up" | "left";

export const DELETE_CELLS_CASES = [
  { shift: "up" },
  { shift: "left" },
] as const satisfies readonly { shift: DeleteCellsShift }[];

export const DELETE_RANGE: CellRange = {
  start: { row: 3, col: 3 },
  end: { row: 4, col: 4 },
};

const SOURCE_THREAD: CellCommentThread = {
  persons: [{
    id: "81111111-1111-4111-8111-111111111111",
    displayName: "Lane Reviewer",
  }],
  comments: [{
    id: "82222222-2222-4222-8222-222222222222",
    personId: "81111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T15:00:00.000Z",
    text: "Move this lane bundle",
  }],
};

const DELETED_THREAD: CellCommentThread = {
  persons: [{
    id: "83333333-3333-4333-8333-333333333333",
    displayName: "Deleted Reviewer",
  }],
  comments: [{
    id: "84444444-4444-4444-8444-444444444444",
    personId: "83333333-3333-4333-8333-333333333333",
    createdAt: "2026-08-22T15:05:00.000Z",
    text: "Delete this band",
  }],
};

const SOURCE_BORDER = {
  color: "#2563eb",
  lineStyle: "dashed" as const,
  width: 2,
};

const DELETED_BORDER = {
  color: "#dc2626",
  lineStyle: "double" as const,
  width: 3,
};

export interface DeleteCellsHarness {
  auditConditionalFormatId: string;
  auditDataValidationId: string;
  auditSheetId: string;
  auditTableId: string;
  baselineDocument: DocumentSnapshot;
  chartId: string;
  deletedConditionalFormatId: string;
  deletedDataValidationId: string;
  edgeDestinationCoords: readonly CellCoord[];
  edgeSourceCoords: readonly CellCoord[];
  engine: SpreadsheetEngine;
  finalEditableLane: CellRange;
  finalRange: CellRange;
  getSaveCount(): number;
  pivotSourceId: string;
  pivotTableId: string;
  resetSaveCount(): void;
  setSaveFailure(error: Error | null): void;
  session: SpreadsheetSession;
  sheetId: string;
  shift: DeleteCellsShift;
  sourceConditionalFormatId: string;
  sourceDataValidationId: string;
  sourceRange: CellRange;
}

export function createDeleteCellsHarness(shift: DeleteCellsShift): DeleteCellsHarness {
  let saves = 0;
  let saveFailure: Error | null = null;
  const persistence: PersistenceAdapter = {
    load: () => null,
    save: () => {
      saves += 1;
      if (saveFailure) throw saveFailure;
    },
  };
  const engine = new SpreadsheetEngine({ cols: 12, persistence, rows: 12 });
  const sheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(sheetId, "Grid")).toBe(true);
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);
  const sourceRange = getDeleteCellsSourceRange(shift);
  const finalRange = DELETE_RANGE;

  expect(engine.writeCells([{
    kind: "input",
    sheetId,
    ...DELETE_RANGE.start,
    input: "DELETE ME",
    format: { bgColor: "#fee2e2", bold: true },
    hyperlink: { kind: "external", target: "https://example.test/deleted" },
    note: { author: "Grace", text: "Deleted band note" },
    commentThread: DELETED_THREAD,
  }, {
    kind: "input",
    sheetId,
    row: DELETE_RANGE.start.row,
    col: DELETE_RANGE.end.col,
    input: "deleted peer",
  }, {
    kind: "input",
    sheetId,
    row: DELETE_RANGE.end.row,
    col: DELETE_RANGE.start.col,
    input: "deleted tail",
  }, {
    kind: "input",
    sheetId,
    ...DELETE_RANGE.end,
    input: "deleted corner",
  }, {
    kind: "input",
    sheetId,
    ...sourceRange.start,
    input: "Metric",
    format: { align: "center", bgColor: "#dbeafe", bold: true },
    hyperlink: { kind: "external", target: "https://example.test/source" },
    note: { author: "Ada", text: "Shifted lane note" },
    commentThread: SOURCE_THREAD,
  }, {
    kind: "input",
    sheetId,
    row: sourceRange.start.row,
    col: sourceRange.end.col,
    input: "Amount",
  }, {
    kind: "input",
    sheetId,
    row: sourceRange.end.row,
    col: sourceRange.start.col,
    input: "Tea",
  }, {
    kind: "input",
    sheetId,
    ...sourceRange.end,
    input: "=40+2",
    formulaMode: "canonical",
    format: { displayFormat: "0.00", italic: true },
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(sheetId, [{
    key: createBorderEdgeKey(
      "horizontal",
      sourceRange.start.row,
      sourceRange.start.col,
    ),
    owner: "end",
    style: SOURCE_BORDER,
  }, {
    key: createBorderEdgeKey(
      "horizontal",
      DELETE_RANGE.start.row,
      DELETE_RANGE.start.col,
    ),
    owner: "end",
    style: DELETED_BORDER,
  }])).toEqual({ ok: true });

  const sourceConditionalFormatId = engine.addConditionalFormatRule(sheetId, {
    ranges: [sourceRange],
    condition: {
      type: "formula",
      formula: `=${coordToLabel(sourceRange.start)}<>""`,
    },
    format: { bold: true, textColor: "#1d4ed8" },
  });
  const deletedConditionalFormatId = engine.addConditionalFormatRule(sheetId, {
    ranges: [DELETE_RANGE],
    condition: { type: "text", operator: "contains", value: "DELETE" },
    format: { textColor: "#dc2626" },
  });
  const sourceDataValidationId = engine.addCustomFormulaDataValidationRule(sheetId, {
    ranges: [sourceRange],
    formula: `=${coordToLabel(sourceRange.start)}<>""`,
    formulaAnchor: sourceRange.start,
    invalidBehavior: "allow",
  });
  const deletedDataValidationId = engine.addListDataValidationRule(sheetId, {
    ranges: [DELETE_RANGE],
    values: ["DELETE ME", "deleted peer", "deleted tail", "deleted corner"],
    invalidBehavior: "allow",
  });
  for (const id of [
    sourceConditionalFormatId,
    deletedConditionalFormatId,
    sourceDataValidationId,
    deletedDataValidationId,
  ]) expect(id).not.toBeNull();

  expect(engine.defineNamedRange("ShiftedOwner", {
    sheetId,
    start: sourceRange.start,
    end: sourceRange.end,
  })).toBe(true);
  expect(engine.defineNamedRange("DeletedOwner", {
    sheetId,
    start: DELETE_RANGE.start,
    end: DELETE_RANGE.end,
  })).toBe(true);

  const sourceLabel = coordToLabel(sourceRange.start);
  const laneFormula = `=Grid!${sourceLabel}`;
  const deletedFormula = `=Grid!${coordToLabel(DELETE_RANGE.start)}`;
  expect(engine.setCellInput(auditSheetId, 0, 0, laneFormula)).toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 1, 0, deletedFormula)).toEqual({ ok: true });
  expect(engine.defineNamedFormula("LaneFormulaOwner", {
    baseSheetId: auditSheetId,
    baseCell: { row: 0, col: 0 },
    refersTo: laneFormula,
  })).toBe(true);
  const auditConditionalFormatId = engine.addConditionalFormatRule(auditSheetId, {
    ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
    condition: { type: "formula", formula: `${laneFormula}<>""` },
    format: { bold: true },
  });
  const auditDataValidationId = engine.addCustomFormulaDataValidationRule(auditSheetId, {
    ranges: [{ start: { row: 4, col: 0 }, end: { row: 4, col: 0 } }],
    formula: `${laneFormula}<>""`,
    formulaAnchor: { row: 4, col: 0 },
    invalidBehavior: "allow",
  });
  expect(auditConditionalFormatId).not.toBeNull();
  expect(auditDataValidationId).not.toBeNull();
  expect(engine.setCellInput(auditSheetId, 5, 0, "lane jump")).toEqual({ ok: true });
  expect(engine.setCellHyperlink(auditSheetId, 5, 0, {
    kind: "range",
    sheetId,
    range: sourceRange,
  })).toBe(true);
  expect(engine.setCellInput(auditSheetId, 6, 0, "deleted jump")).toEqual({ ok: true });
  expect(engine.setCellHyperlink(auditSheetId, 6, 0, {
    kind: "range",
    sheetId,
    range: DELETE_RANGE,
  })).toBe(true);

  expect(engine.setCellInput(auditSheetId, 0, 7, "Label")).toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 0, 8, "Derived")).toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 1, 7, "row")).toEqual({ ok: true });
  const auditTable = engine.createTableFromRange(auditSheetId, {
    topLeft: { row: 0, col: 7 },
    bottomRight: { row: 2, col: 8 },
  }, { name: `Delete${shift === "up" ? "Up" : "Left"}Owners` });
  if (!auditTable) throw new Error("Expected the audit table fixture.");
  expect(engine.setCellInput(auditSheetId, 1, 8, laneFormula)).toEqual({ ok: true });

  const pivotSourceId = `delete-${shift}-pivot-source`;
  expect(engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    sheetId,
    range: sourceRange,
  }))).not.toBeNull();
  const pivot = engine.createPivotTable({
    anchor: { row: 8, col: 0 },
    definition: {
      columnFieldIds: [],
      filters: [],
      measures: [{
        caption: "Sum of Amount",
        id: `${pivotSourceId}:sum`,
        sourceFieldId: `${pivotSourceId}:field:2`,
        summarizeBy: "sum",
      }],
      repeatItemLabels: false,
      rowFieldIds: [`${pivotSourceId}:field:1`],
    },
    sheetId: auditSheetId,
    sourceId: pivotSourceId,
  });
  if (!pivot.ok) throw new Error("Expected the PivotTable fixture.");
  const chart = engine.createChartSheetObject(auditSheetId, {
    name: `Delete ${shift} chart owner`,
    anchor: { cell: { row: 7, col: 7 }, width: 360, height: 220 },
    chart: {
      type: "column",
      source: {
        kind: "range",
        orientation: "columns",
        sheetId,
        range: sourceRange,
      },
    },
  });
  if (!chart) throw new Error("Expected the chart fixture.");

  expect(engine.setWorksheetProtection(sheetId, {
    permissions: {},
    editableRanges: [{
      name: "Affected lane",
      ranges: [shift === "up"
        ? { start: DELETE_RANGE.start, end: { row: 11, col: DELETE_RANGE.end.col } }
        : { start: DELETE_RANGE.start, end: { row: DELETE_RANGE.end.row, col: 11 } }],
      access: { kind: "open" },
    }, {
      name: "Shifted inputs",
      ranges: [sourceRange],
      access: { kind: "open" },
    }, {
      name: "Deleted inputs",
      ranges: [DELETE_RANGE],
      access: { kind: "open" },
    }],
  })).toBe(true);
  expect(engine.setWorksheetPrintSettings(sheetId, {
    printArea: [sourceRange, DELETE_RANGE],
  })).toBe(true);

  const edgeSourceCoords = shift === "up"
    ? [{ row: 10, col: 3 }, { row: 11, col: 4 }]
    : [{ row: 3, col: 10 }, { row: 4, col: 11 }];
  const edgeDestinationCoords = shift === "up"
    ? [{ row: 8, col: 3 }, { row: 9, col: 4 }]
    : [{ row: 3, col: 8 }, { row: 4, col: 9 }];
  edgeSourceCoords.forEach((coord, index) => {
    expect(engine.setCellInput(sheetId, coord.row, coord.col, `edge-${index + 1}`))
      .toEqual({ ok: true });
  });

  const session = new SpreadsheetSession(engine);
  session.sheets.setActiveSheet(sheetId);
  session.selection.setRange(sourceRange.start, sourceRange.end);
  session.clipboard.copy();
  session.selection.setRange(DELETE_RANGE.start, DELETE_RANGE.end);
  const baselineDocument = engine.createDocumentSnapshot();
  saves = 0;

  return {
    auditConditionalFormatId: auditConditionalFormatId!,
    auditDataValidationId: auditDataValidationId!,
    auditSheetId,
    auditTableId: auditTable.id,
    baselineDocument,
    chartId: chart.id,
    deletedConditionalFormatId: deletedConditionalFormatId!,
    deletedDataValidationId: deletedDataValidationId!,
    edgeDestinationCoords,
    edgeSourceCoords,
    engine,
    finalEditableLane: shift === "up"
      ? { start: DELETE_RANGE.start, end: { row: 9, col: DELETE_RANGE.end.col } }
      : { start: DELETE_RANGE.start, end: { row: DELETE_RANGE.end.row, col: 9 } },
    finalRange,
    getSaveCount: () => saves,
    pivotSourceId,
    pivotTableId: pivot.pivotTable.id,
    resetSaveCount: () => { saves = 0; },
    setSaveFailure: (error) => { saveFailure = error; },
    session,
    sheetId,
    shift,
    sourceConditionalFormatId: sourceConditionalFormatId!,
    sourceDataValidationId: sourceDataValidationId!,
    sourceRange,
  };
}

export function expectDeleteCellsSuccess(harness: DeleteCellsHarness): void {
  const {
    auditSheetId,
    engine,
    finalRange,
    sheetId,
    sourceRange,
  } = harness;
  const finalLabel = coordToLabel(finalRange.start);
  const finalFormula = `=Grid!${finalLabel}`;
  expect(engine.getCellData(sheetId, finalRange.start.row, finalRange.start.col))
    .toMatchObject({
      input: "Metric",
      format: { align: "center", bgColor: "#dbeafe", bold: true },
      hyperlink: { kind: "external", target: "https://example.test/source" },
      note: { author: "Ada", text: "Shifted lane note" },
      commentThread: SOURCE_THREAD,
    });
  expect(engine.getCellData(sheetId, finalRange.end.row, finalRange.end.col))
    .toMatchObject({ input: "=40+2", format: { displayFormat: "0.00", italic: true } });
  expect(engine.getCellData(sheetId, sourceRange.start.row, sourceRange.start.col))
    .toBeUndefined();
  expect(getCellBorderStyle(
    engine.getSheet(sheetId)?.borderEdges,
    finalRange.start.row,
    finalRange.start.col,
    "top",
  )).toMatchObject(SOURCE_BORDER);
  expect(getCellBorderStyle(
    engine.getSheet(sheetId)?.borderEdges,
    sourceRange.start.row,
    sourceRange.start.col,
    "top",
  )).toBeUndefined();

  const sheet = engine.getSheet(sheetId)!;
  expect(sheet.conditionalFormats?.find(
    (rule) => rule.id === harness.sourceConditionalFormatId,
  )).toMatchObject({
    ranges: [finalRange],
    condition: { type: "formula", formula: `=${finalLabel}<>""` },
  });
  expect(sheet.conditionalFormats?.some(
    (rule) => rule.id === harness.deletedConditionalFormatId,
  )).toBe(false);
  expect(engine.getDataValidationRules(sheetId).find(
    (rule) => rule.id === harness.sourceDataValidationId,
  )).toMatchObject({
    ranges: [finalRange],
    condition: {
      kind: "customFormula",
      formula: `=${finalLabel}<>""`,
      formulaAnchor: finalRange.start,
    },
  });
  expect(engine.getDataValidationRules(sheetId).some(
    (rule) => rule.id === harness.deletedDataValidationId,
  )).toBe(false);

  expect(engine.getNamedRange("ShiftedOwner")).toMatchObject({
    sheetId,
    start: finalRange.start,
    end: finalRange.end,
  });
  expect(engine.getNamedRange("DeletedOwner")?.referenceError).toBe(ErrorType.REF);
  expect(engine.getNamedRange("LaneFormulaOwner")?.refersTo).toBe(finalFormula);
  expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe(finalFormula);
  expect(engine.getCellData(auditSheetId, 1, 0)?.input).toBe("=#REF!");
  expect(engine.getSheet(auditSheetId)?.conditionalFormats?.find(
    (rule) => rule.id === harness.auditConditionalFormatId,
  )?.condition).toEqual({ type: "formula", formula: `${finalFormula}<>""` });
  expect(engine.getDataValidationRules(auditSheetId).find(
    (rule) => rule.id === harness.auditDataValidationId,
  )?.condition).toMatchObject({
    kind: "customFormula",
    formula: `${finalFormula}<>""`,
  });
  expect(engine.getTable(harness.auditTableId)?.columns[1]?.calculatedFormula)
    .toBe(finalFormula);
  expect(engine.getPivotSource(harness.pivotSourceId)).toMatchObject({
    kind: "range",
    sheetId,
    range: finalRange,
  });
  expect(engine.getPivotTable(harness.pivotTableId)).toMatchObject({
    sheetId: auditSheetId,
    sourceId: harness.pivotSourceId,
  });
  expect(engine.getSheetObject(harness.chartId)).toMatchObject({
    kind: "chart",
    sheetId: auditSheetId,
    chart: { source: { sheetId, range: finalRange } },
  });
  expect(engine.getCellData(auditSheetId, 5, 0)?.hyperlink).toMatchObject({
    kind: "range",
    sheetId,
    range: finalRange,
  });
  expect(engine.getCellData(auditSheetId, 6, 0)?.hyperlink).toBeUndefined();
  const editableRanges = engine.getWorksheetProtection(sheetId)?.editableRanges ?? [];
  expect(editableRanges).toEqual(expect.arrayContaining([{
    name: "Affected lane",
    ranges: [harness.finalEditableLane],
    access: { kind: "open" },
  }, {
    name: "Shifted inputs",
    ranges: [finalRange],
    access: { kind: "open" },
  }]));
  expect(editableRanges.some((range) => range.name === "Deleted inputs")).toBe(false);
  expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([finalRange]);

  harness.edgeDestinationCoords.forEach((coord, index) => {
    expect(engine.getCellData(sheetId, coord.row, coord.col)?.input)
      .toBe(`edge-${index + 1}`);
  });
  harness.edgeSourceCoords.forEach((coord) => {
    expect(engine.getCellData(sheetId, coord.row, coord.col)).toBeUndefined();
  });
}

export function getDeleteCellsSourceRange(shift: DeleteCellsShift): CellRange {
  return shift === "up"
    ? { start: { row: 5, col: 3 }, end: { row: 6, col: 4 } }
    : { start: { row: 3, col: 5 }, end: { row: 4, col: 6 } };
}
