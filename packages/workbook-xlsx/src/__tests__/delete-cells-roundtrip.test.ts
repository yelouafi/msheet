import {
  createBorderEdgeKey,
  getCellBorderStyle,
} from "@msheet/core/borders";
import type { CellCommentThread, CellRange } from "@msheet/core/types";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "../index";

type DeleteShift = "up" | "left";

const DELETE_RANGE: CellRange = {
  start: { row: 3, col: 3 },
  end: { row: 4, col: 4 },
};

const FINAL_RANGE: CellRange = DELETE_RANGE;

const THREAD: CellCommentThread = {
  persons: [{
    id: "61111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "62222222-2222-4222-8222-222222222222",
    personId: "61111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T16:30:00.000Z",
    text: "Preserve the shifted XLSX bundle",
  }],
};

function sourceRange(shift: DeleteShift): CellRange {
  return shift === "up"
    ? { start: { row: 5, col: 3 }, end: { row: 6, col: 4 } }
    : { start: { row: 3, col: 5 }, end: { row: 4, col: 6 } };
}

function sheetByName(document: WorkbookDocument, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

function createDeletedDocument(shift: DeleteShift): WorkbookDocument {
  const engine = new SpreadsheetEngine({ cols: 16, persistence: null, rows: 20 });
  const gridSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(gridSheetId, "Grid")).toBe(true);
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);
  const source = sourceRange(shift);

  expect(engine.writeCells([{
    kind: "input",
    sheetId: gridSheetId,
    ...DELETE_RANGE.start,
    input: "delete",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    ...source.start,
    input: "Region",
    format: { align: "center", bgColor: "#dbeafe", bold: true },
    hyperlink: {
      kind: "external",
      target: "https://example.test/delete-cells",
      tooltip: "Shifted bundle",
    },
    note: { author: "Grace", text: "Shift this note" },
    commentThread: THREAD,
  }, {
    kind: "input",
    sheetId: gridSheetId,
    row: source.start.row,
    col: source.end.col,
    input: "Amount",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    row: source.end.row,
    col: source.start.col,
    input: "East",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    ...source.end,
    input: "=40+2",
    formulaMode: "canonical",
    format: { displayFormat: "0.00", italic: true },
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(gridSheetId, [{
    key: createBorderEdgeKey("horizontal", source.start.row, source.start.col),
    owner: "end",
    style: { color: "#2563eb", lineStyle: "dashed", width: 2 },
  }])).toEqual({ ok: true });
  expect(engine.addConditionalFormatRule(gridSheetId, {
    ranges: [source],
    condition: { type: "text", operator: "contains", value: "East" },
    format: { bold: true, textColor: "#1d4ed8" },
  })).not.toBeNull();
  expect(engine.addListDataValidationRule(gridSheetId, {
    ranges: [source],
    values: ["Region", "Amount", "East", "42"],
    invalidBehavior: "allow",
  })).not.toBeNull();
  expect(engine.defineNamedRange("ShiftedOwner", {
    sheetId: gridSheetId,
    start: source.start,
    end: source.end,
  })).toBe(true);
  expect(engine.setWorksheetPrintSettings(gridSheetId, { printArea: [source] })).toBe(true);

  expect(engine.setCellInput(auditSheetId, 0, 0, `=Grid!${shift === "up" ? "D6" : "F4"}`))
    .toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 1, 0, "Jump")).toEqual({ ok: true });
  expect(engine.setCellHyperlink(auditSheetId, 1, 0, {
    kind: "range",
    sheetId: gridSheetId,
    range: source,
  })).toBe(true);

  const pivotSourceId = `delete-${shift}-xlsx-source`;
  expect(engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    sheetId: gridSheetId,
    range: source,
  }))).not.toBeNull();
  const pivot = engine.createPivotTable({
    anchor: { row: 6, col: 0 },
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
  if (!pivot.ok) throw new Error("Expected the XLSX PivotTable fixture.");
  expect(engine.createChartSheetObject(auditSheetId, {
    name: `Delete ${shift} owner`,
    anchor: { cell: { row: 1, col: 6 }, width: 360, height: 220 },
    chart: {
      type: "column",
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: gridSheetId,
        range: source,
      },
    },
  })).not.toBeNull();

  expect(engine.deleteRangeCells({
    sheetId: gridSheetId,
    range: DELETE_RANGE,
    shift,
  })).toEqual({ ok: true, changed: true });
  return engine.createWorkbookDocument();
}

describe("XLSX Delete Cells Shift Up/Left compatibility", () => {
  it.each(["up", "left"] as const)(
    "round-trips supported post-delete %s semantics with no warnings",
    async (shift) => {
      const deleted = createDeletedDocument(shift);
      const serialized = await serializeXlsxWorkbook(deleted);
      const parsed = await parseXlsxWorkbook(serialized.bytes);
      const grid = sheetByName(parsed.state, "Grid");
      const audit = sheetByName(parsed.state, "Audit");

      expect(serialized.warnings).toEqual([]);
      expect(parsed.warnings).toEqual([]);
      expect(grid.sheet.cells["3,3"]).toMatchObject({
        input: "Region",
        format: { align: "center", bgColor: "#dbeafe", bold: true },
        hyperlink: {
          kind: "external",
          target: "https://example.test/delete-cells",
          tooltip: "Shifted bundle",
        },
        note: { author: "Grace", text: "Shift this note" },
        commentThread: THREAD,
      });
      expect(grid.sheet.cells["4,4"]).toMatchObject({
        input: "=40+2",
        format: { displayFormat: "0.00", italic: true },
      });
      expect(getCellBorderStyle(grid.sheet.borderEdges, 3, 3, "top")).toEqual({
        color: "#2563eb",
        lineStyle: "dashed",
        width: 2,
      });
      expect(grid.sheet.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [FINAL_RANGE],
        condition: { type: "text", operator: "contains", value: "East" },
      }));
      expect(grid.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [FINAL_RANGE],
        condition: expect.objectContaining({
          kind: "list",
          source: { kind: "literal", values: ["Region", "Amount", "East", "42"] },
        }),
      }));
      expect(Object.values(parsed.state.namedRanges ?? {})).toContainEqual(
        expect.objectContaining({
          name: "ShiftedOwner",
          sheetId: grid.id,
          start: FINAL_RANGE.start,
          end: FINAL_RANGE.end,
        }),
      );
      expect(grid.sheet.printSettings?.printArea).toEqual([FINAL_RANGE]);
      expect(audit.sheet.cells["0,0"]?.input).toBe("=Grid!D4");
      expect(audit.sheet.cells["1,0"]?.hyperlink).toEqual({
        kind: "range",
        sheetId: grid.id,
        range: FINAL_RANGE,
      });

      const pivotSource = Object.values(parsed.state.pivotSources ?? {})
        .find((source) => source.kind === "range");
      expect(pivotSource).toMatchObject({
        kind: "range",
        sheetId: grid.id,
        range: FINAL_RANGE,
      });
      expect(Object.values(parsed.state.pivotTables ?? {})).toContainEqual(
        expect.objectContaining({ sheetId: audit.id }),
      );
      const chart = Object.values(parsed.state.sheetObjects ?? {})
        .find((object) => object.kind === "chart");
      expect(chart).toMatchObject({
        kind: "chart",
        sheetId: audit.id,
        chart: {
          type: "column",
          source: {
            kind: "range",
            orientation: "columns",
            sheetId: grid.id,
            range: FINAL_RANGE,
          },
        },
      });
    },
  );
});
