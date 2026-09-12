import { normalizeBounds } from "@msheet/core/bounds";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";
import type { DeleteCellsShift } from "./helpers/delete-cells-invariants";

const SHIFTS = ["up", "left"] as const;
const RESTRICTIONS = [
  "merge",
  "table",
  "filter",
  "spill",
  "pivotSource",
  "pivotResult",
  "protection",
] as const;

type DeleteCellsRestriction = typeof RESTRICTIONS[number];

interface DeleteCellsGuardFixture {
  engine: SpreadsheetEngine;
  range: { start: { row: number; col: number }; end: { row: number; col: number } };
  session: SpreadsheetSession;
  sheetId: string;
}

describe("Delete Cells Shift Up/Left canonical guards", () => {
  it.each(RESTRICTIONS.flatMap((restriction) =>
    SHIFTS.map((shift) => ({ restriction, shift }))))(
    "rejects shift $shift that would partially mutate a $restriction owner",
    ({ restriction, shift }) => {
      const fixture = createDeleteCellsGuardFixture(restriction, shift);
      const readModel = fixture.session.structural.getCellShiftReadModel();
      const deleteOption = readModel.deleteOptions.find((option) => option.shift === shift);
      const contextItem = fixture.session.gridContextMenu.getModel("cell").sections
        .find((section) => section.kind === "cellStructural")?.items
        .find((item) => item.kind === (shift === "up" ? "deleteCellsUp" : "deleteCellsLeft"));

      expect(fixture.engine.canDeleteCells(
        fixture.sheetId,
        fixture.range,
        shift,
      )).toBe(false);
      expect(deleteOption).toMatchObject({ shift, enabled: false });
      expect(contextItem).toMatchObject({ enabled: false });
      expectDeleteRejectedAtomically(
        fixture.engine,
        fixture.session,
        () => fixture.session.structural.deleteCells(shift),
      );
    },
  );
});

function createDeleteCellsGuardFixture(
  restriction: DeleteCellsRestriction,
  shift: DeleteCellsShift,
): DeleteCellsGuardFixture {
  const engine = new SpreadsheetEngine({
    cols: 12,
    persistence: null,
    rows: 12,
    includeDefaultFormulaFunctionPacks: restriction === "spill" ? false : undefined,
    formulaFunctionPacks: restriction === "spill" ? FORMULA_FUNCTION_PACKS : undefined,
  });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  let sheetId = sourceSheetId;
  let range = {
    start: { row: 3, col: 3 },
    end: { row: 4, col: 4 },
  };

  if (restriction === "pivotResult") {
    [["Region", "Amount"], ["East", "10"], ["West", "20"]].forEach(
      (inputs, row) => inputs.forEach((input, col) => {
        expect(engine.setCellInput(sourceSheetId, row, col, input)).toEqual({ ok: true });
      }),
    );
    const pivotSourceId = `delete-${shift}-result-source`;
    expect(engine.addPivotSource(createPivotRangeSource({
      id: pivotSourceId,
      sheetId: sourceSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
    }))).not.toBeNull();
    sheetId = engine.addSheet();
    const pivot = engine.createPivotTable({
      anchor: { row: 2, col: 2 },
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
      sheetId,
      sourceId: pivotSourceId,
    });
    if (!pivot.ok) throw new Error("Expected guard PivotTable fixture.");
    const region = engine.getPivotTableResultState(pivot.pivotTable.id)?.region?.range;
    if (!region) throw new Error("Expected guard PivotTable region.");
    range = shift === "up"
      ? {
          start: { row: region.start.row, col: region.start.col },
          end: { row: region.start.row, col: region.start.col },
        }
      : {
          start: { row: region.start.row, col: region.start.col },
          end: { row: region.start.row, col: region.start.col },
        };
  } else {
    const partialRange = shift === "up"
      ? { start: { row: 5, col: 2 }, end: { row: 7, col: 3 } }
      : { start: { row: 2, col: 5 }, end: { row: 3, col: 7 } };
    if (restriction === "merge") {
      expect(engine.mergeRange(sheetId, {
        topLeft: partialRange.start,
        bottomRight: partialRange.end,
      })).toMatchObject({ ok: true, changed: true });
    } else if (restriction === "table") {
      fillRect(engine, sheetId, partialRange);
      expect(engine.createTableFromRange(sheetId, {
        topLeft: partialRange.start,
        bottomRight: partialRange.end,
      })).not.toBeNull();
    } else if (restriction === "filter") {
      fillRect(engine, sheetId, partialRange);
      expect(engine.applyRangeFilter(sheetId, normalizeBounds(partialRange), {})).toBe(true);
    } else if (restriction === "spill") {
      const anchor = partialRange.start;
      expect(engine.setCellInput(sheetId, anchor.row, anchor.col, "=SEQUENCE(2,2)"))
        .toEqual({ ok: true });
      expect(engine.getCellData(sheetId, anchor.row, anchor.col)?.spill)
        .toEqual({ kind: "anchor", width: 2, height: 2 });
    } else if (restriction === "pivotSource") {
      fillRect(engine, sheetId, partialRange);
      expect(engine.addPivotSource(createPivotRangeSource({
        id: `delete-${shift}-partial-source`,
        sheetId,
        range: partialRange,
      }))).not.toBeNull();
    } else {
      expect(engine.setWorksheetProtection(sheetId, {
        permissions: {},
        editableRanges: [{
          name: "Partial editable owner",
          ranges: [partialRange],
          access: { kind: "open" },
        }],
      })).toBe(true);
    }
  }

  const session = new SpreadsheetSession(engine);
  session.sheets.setActiveSheet(sourceSheetId);
  session.selection.setActiveCell({ row: 10, col: 10 });
  expect(engine.setCellInput(sourceSheetId, 10, 10, "clipboard sentinel"))
    .toEqual({ ok: true });
  session.clipboard.copy();
  session.sheets.setActiveSheet(sheetId);
  session.selection.setRange(range.start, range.end);
  return { engine, range, session, sheetId };
}

function fillRect(
  engine: SpreadsheetEngine,
  sheetId: string,
  range: { start: { row: number; col: number }; end: { row: number; col: number } },
): void {
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      expect(engine.setCellInput(sheetId, row, col, `cell-${row}-${col}`))
        .toEqual({ ok: true });
    }
  }
}

function expectDeleteRejectedAtomically(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  reject: () => boolean,
): void {
  const documentBefore = engine.createDocumentSnapshot();
  const revisionBefore = engine.getRuntimeRevision();
  const historyBefore = {
    head: session.getState().historyHeadVersion,
    undo: [...session.getState().undoStack],
    redo: [...session.getState().redoStack],
  };
  const selectionBefore = structuredClone(session.getState().selection);
  const clipboardBefore = session.clipboard.getPayload();
  const clipboardOverlayBefore = session.clipboard.getOverlayModel();
  const listener = vi.fn();
  const unsubscribe = engine.subscribe(listener);

  expect(reject()).toBe(false);

  unsubscribe();
  expect.soft(engine.createDocumentSnapshot()).toEqual(documentBefore);
  expect.soft(engine.getRuntimeRevision()).toBe(revisionBefore);
  expect.soft(listener).not.toHaveBeenCalled();
  expect.soft(session.getState()).toMatchObject({
    historyHeadVersion: historyBefore.head,
    undoStack: historyBefore.undo,
    redoStack: historyBefore.redo,
    selection: selectionBefore,
  });
  expect.soft(session.clipboard.getPayload()).toEqual(clipboardBefore);
  expect.soft(session.clipboard.getOverlayModel()).toEqual(clipboardOverlayBefore);
}
