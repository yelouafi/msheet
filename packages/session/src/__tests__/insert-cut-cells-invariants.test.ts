import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  createInsertCutHarness,
  expectedAuditFormula,
  expectRichSourceAtTarget,
  expectShiftedLane,
  expectSourceCleared,
  INSERT_CUT_CASES,
  INSERT_CUT_TARGET_RANGE,
  prepareInsertCut,
  shiftedTargetRange,
} from "./helpers/insert-cut-cells-invariants";

describe("contiguous Insert Cut Cells bundle invariants", () => {
  it.each(INSERT_CUT_CASES)(
    "$scope / shift $shift transfers every rich store, clears the source, and shifts the target lane",
    (testCase) => {
      const harness = createInsertCutHarness(testCase);
      prepareInsertCut(harness);

      expect(harness.session.clipboard.insertCells(testCase.shift)).toBe(true);

      expectRichSourceAtTarget(harness);
      expectSourceCleared(harness);
      expectShiftedLane(harness);
    },
  );

  it.each(INSERT_CUT_CASES)(
    "$scope / shift $shift composes the insert shift and cut move for every durable reference owner",
    (testCase) => {
      const harness = createInsertCutHarness(testCase);
      prepareInsertCut(harness);

      expect(harness.session.clipboard.insertCells(testCase.shift)).toBe(true);

      const expectedFormula = expectedAuditFormula(harness);
      const shifted = shiftedTargetRange(testCase.shift);
      expect(harness.engine.getCellData(harness.auditSheetId, 0, 0)?.input)
        .toBe(expectedFormula);
      expect(harness.engine.getNamedRange("ComposedOwner")?.refersTo)
        .toBe(expectedFormula);
      expect(harness.engine.getTable(harness.tableId)?.columns[1]?.calculatedFormula)
        .toBe(expectedFormula);
      expect(harness.engine.getSheet(harness.auditSheetId)?.conditionalFormats
        ?.find((rule) => rule.id === harness.auditConditionalFormatId)?.condition)
        .toEqual({ type: "formula", formula: `${expectedFormula}<>\"\"` });
      expect(harness.engine.getDataValidationRules(harness.auditSheetId)
        .find((rule) => rule.id === harness.auditDataValidationId)?.condition)
        .toMatchObject({
          kind: "customFormula",
          formula: `${expectedFormula}<>\"\"`,
        });

      expect(harness.engine.getNamedRange("MovedSource")).toMatchObject({
        sheetId: harness.targetSheetId,
        start: INSERT_CUT_TARGET_RANGE.start,
        end: INSERT_CUT_TARGET_RANGE.end,
      });
      expect(harness.engine.getNamedRange("ShiftedLane")).toMatchObject({
        sheetId: harness.targetSheetId,
        start: shifted.start,
        end: shifted.end,
      });
      expect(harness.engine.getPivotSource(harness.pivotSourceId)).toMatchObject({
        kind: "range",
        sheetId: harness.targetSheetId,
        range: INSERT_CUT_TARGET_RANGE,
      });

      const chart = harness.engine.getSheetObject(harness.chartObjectId)?.chart;
      expect(chart?.source).toEqual({
        kind: "range",
        orientation: "columns",
        sheetId: harness.targetSheetId,
        range: INSERT_CUT_TARGET_RANGE,
      });
      expect(chart?.categorySource).toEqual({
        sheetId: harness.targetSheetId,
        range: {
          start: shifted.start,
          end: { row: shifted.end.row, col: shifted.start.col },
        },
      });
      expect(harness.engine.getCellData(harness.auditSheetId, 7, 0)?.hyperlink)
        .toEqual({
          kind: "range",
          sheetId: harness.targetSheetId,
          range: INSERT_CUT_TARGET_RANGE,
        });
    },
  );

  it.each(INSERT_CUT_CASES)(
    "$scope / shift $shift publishes one document transaction and records exact undo/redo history",
    (testCase) => {
      const harness = createInsertCutHarness(testCase);
      prepareInsertCut(harness);
      const documentBefore = harness.engine.createDocumentSnapshot();
      const revisionBefore = harness.engine.getRuntimeRevision();
      const clipboardBefore = harness.session.clipboard.getPayload();
      const listener = vi.fn();
      const unsubscribe = harness.engine.subscribe(listener);

      expect(documentBefore).toEqual(harness.baselineDocument);
      expect(clipboardBefore?.clipboardMode).toBe("cut");
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 0,
        undoStack: [],
        redoStack: [],
      });
      expect(harness.session.clipboard.insertCells(testCase.shift)).toBe(true);

      const documentAfter = harness.engine.createDocumentSnapshot();
      const revisionAfter = harness.engine.getRuntimeRevision();
      const historyEntry = harness.session.getState().undoStack[0];
      expect(revisionAfter).toBe(revisionBefore + 1);
      expect(listener).toHaveBeenCalledTimes(1);
      expect(historyEntry).toMatchObject({
        kind: "snapshot",
        before: expect.any(Object),
        after: expect.any(Object),
      });
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [historyEntry],
        redoStack: [],
        clipboard: null,
        clipboardMode: null,
        clipboardOverlayVisible: false,
        selection: {
          activeCell: INSERT_CUT_TARGET_RANGE.start,
          ranges: [INSERT_CUT_TARGET_RANGE],
        },
      });
      expect(harness.session.clipboard.getPayload()).toBeNull();

      listener.mockClear();
      harness.session.undo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(harness.engine.getRuntimeRevision()).toBe(revisionAfter + 1);
      expect(listener).toHaveBeenCalledTimes(1);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 2,
        undoStack: [],
        redoStack: [historyEntry],
        clipboard: null,
        clipboardMode: null,
        clipboardOverlayVisible: false,
      });
      expect(harness.session.clipboard.getPayload()).toBeNull();

      listener.mockClear();
      harness.session.redo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(documentAfter);
      expect(harness.engine.getRuntimeRevision()).toBe(revisionAfter + 2);
      expect(listener).toHaveBeenCalledTimes(1);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 3,
        undoStack: [historyEntry],
        redoStack: [],
        clipboard: null,
        clipboardMode: null,
        clipboardOverlayVisible: false,
      });
      expect(harness.session.clipboard.getPayload()).toBeNull();
      unsubscribe();
    },
  );
});

describe("contiguous Insert Cut Cells rejection atomicity", () => {
  it.each([{
    shift: "down" as const,
    target: { row: 2, col: 3 },
    overflow: { row: 5, col: 3 },
  }, {
    shift: "right" as const,
    target: { row: 3, col: 2 },
    overflow: { row: 3, col: 5 },
  }])(
    "rejects $shift when the occupied insertion lane would overflow the grid",
    ({ shift, target, overflow }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const session = new SpreadsheetSession(engine);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "cut source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, overflow.row, overflow.col, "overflow"))
        .toEqual({ ok: true });
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(target);

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("cut source");
      expect(engine.getCellData(targetSheetId, target.row, target.col)?.input).toBe("target");
      expect(engine.getCellData(targetSheetId, overflow.row, overflow.col)?.input)
        .toBe("overflow");
    },
  );

  it.each(([
    ["same-sheet", "down", { row: 2, col: 3 }, { row: 5, col: 3 }],
    ["same-sheet", "right", { row: 3, col: 2 }, { row: 3, col: 5 }],
    ["cross-sheet", "down", { row: 2, col: 3 }, { row: 5, col: 3 }],
    ["cross-sheet", "right", { row: 3, col: 2 }, { row: 3, col: 5 }],
  ] as const).map(([scope, shift, target, overflow]) => ({
    scope,
    shift,
    target,
    overflow,
  })))(
    "$scope rejects $shift when an editable range occupies the blank overflow band",
    ({ scope, shift, target, overflow }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
      expect(engine.setCellInput(sourceSheetId, 0, 0, "cut source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target lane"))
        .toEqual({ ok: true });
      expect(engine.setWorksheetProtection(targetSheetId, {
        permissions: { insertColumns: true, insertRows: true },
        editableRanges: [{
          name: "Overflow input",
          ranges: [{ start: overflow, end: overflow }],
          access: { kind: "open" },
        }],
      })).toBe(true);
      expect(engine.getCellData(targetSheetId, overflow.row, overflow.col)).toBeUndefined();
      const protectionBefore = engine.getWorksheetProtection(targetSheetId);
      const session = new SpreadsheetSession(engine);
      session.sheets.setActiveSheet(sourceSheetId);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(target);

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getWorksheetProtection(targetSheetId)).toEqual(protectionBefore);
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("cut source");
      expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
        .toBe("target lane");
    },
  );

  it.each([{
    shift: "down" as const,
    target: { row: 2, col: 3 },
    overflow: { row: 5, col: 3 },
  }, {
    shift: "right" as const,
    target: { row: 3, col: 2 },
    overflow: { row: 3, col: 5 },
  }])(
    "rejects $shift when an externally owned chart directly references the overflow edge",
    ({ shift, target, overflow }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const chartSheetId = engine.addSheet();
      const edgeRange = { start: overflow, end: overflow };
      const edgeCell = { sheetId: targetSheetId, cell: overflow };
      const edgeSource = { sheetId: targetSheetId, range: edgeRange };
      const chart = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 0 } },
        chart: {
          type: "bubble",
          titleOptions: { source: edgeCell },
          axes: {
            primaryCategory: { title: { source: edgeCell } },
            primaryValue: { title: { source: edgeCell } },
            secondaryCategory: { title: { source: edgeCell } },
            secondaryValue: { title: { source: edgeCell } },
          },
          source: {
            kind: "range",
            orientation: "columns",
            ...edgeSource,
          },
          categorySource: edgeSource,
          series: [{
            nameSource: edgeCell,
            valuesSource: edgeSource,
            xValuesSource: edgeSource,
            bubbleSizeSource: edgeSource,
          }],
        },
      });
      if (!chart) throw new Error("Expected the external chart fixture.");
      expect(engine.setCellInput(sourceSheetId, 0, 0, "cut source"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(target);
      const chartBefore = engine.getSheetObject(chart.id);

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getSheetObject(chart.id)).toEqual(chartBefore);
    },
  );

  it.each([{
    shift: "down" as const,
    target: { row: 2, col: 3 },
    edgeReference: "D6",
  }, {
    shift: "right" as const,
    target: { row: 3, col: 2 },
    edgeReference: "F4",
  }])(
    "rejects $shift when external formula owners reference the blank overflow edge",
    ({ shift, target, edgeReference }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const ownerSheetId = engine.addSheet();
      const targetName = engine.getSheet(targetSheetId)?.name;
      if (!targetName) throw new Error("Expected the target sheet.");
      const formula = `=${targetName}!${edgeReference}`;
      const ownerRange = {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 0 },
      };

      expect(engine.setCellInput(ownerSheetId, 0, 0, formula)).toEqual({ ok: true });
      expect(engine.addConditionalFormatRule(ownerSheetId, {
        ranges: [ownerRange],
        condition: { type: "formula", formula: `${formula}>0` },
        format: { bold: true },
      })).not.toBeNull();
      expect(engine.addCustomFormulaDataValidationRule(ownerSheetId, {
        ranges: [ownerRange],
        formula: `${formula}>0`,
      })).not.toBeNull();
      expect(engine.addNumericDataValidationRule(ownerSheetId, {
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        mode: "wholeNumber",
        operator: "greaterThan",
        operand: { kind: "formula", formula },
      })).not.toBeNull();
      expect(engine.defineNamedFormula("OverflowOwner", {
        refersTo: formula,
        baseSheetId: ownerSheetId,
      })).toBe(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "cut source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target lane"))
        .toEqual({ ok: true });

      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(target);

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getCellData(ownerSheetId, 0, 0)?.input).toBe(formula);
      expect(engine.getNamedRange("OverflowOwner")?.refersTo).toBe(formula);
    },
  );

  it.each(["down", "right"] as const)(
    "rejects a stale %s cut before shifting or deleting anything",
    (shift) => {
      const { engine, session, sourceSheetId, targetSheetId } = createSmallCutSession(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "old source"))
        .toEqual({ ok: true });
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      expect(engine.setCellInput(sourceSheetId, 0, 0, "newer source"))
        .toEqual({ ok: true });
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell({ row: 3, col: 3 });

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("newer source");
      expect(engine.getCellData(targetSheetId, 3, 3)?.input).toBe("target");
    },
  );

  it.each(["down", "right"] as const)(
    "rolls a rejected %s destination validation back without publication",
    (shift) => {
      const { engine, session, sourceSheetId, targetSheetId } = createSmallCutSession(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "Blocked"))
        .toEqual({ ok: true });
      expect(engine.addListDataValidationRule(sourceSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        values: ["Allowed"],
        allowBlank: false,
        invalidBehavior: "reject",
      })).not.toBeNull();
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell({ row: 3, col: 3 });

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("Blocked");
      expect(engine.getCellData(targetSheetId, 3, 3)?.input).toBe("target");
    },
  );

  it.each(["down", "right"] as const)(
    "rejects a same-sheet %s cut whose live source overlaps the shifted lane",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const session = new SpreadsheetSession(engine);
      const sheetId = session.getState().activeSheetId;
      const target = { row: 2, col: 2 };
      const source = shift === "down"
        ? { row: 5, col: 2 }
        : { row: 2, col: 5 };
      expect(engine.setCellInput(sheetId, source.row, source.col, "overlapping source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, target.row, target.col, "valuable target"))
        .toEqual({ ok: true });
      session.selection.setActiveCell(source);
      session.clipboard.cut();
      session.selection.setActiveCell(target);

      expectRejectedAtomically(engine, session, () => session.clipboard.insertCells(shift));
      expect(engine.getCellData(sheetId, source.row, source.col)?.input)
        .toBe("overlapping source");
      expect(engine.getCellData(sheetId, target.row, target.col)?.input)
        .toBe("valuable target");
    },
  );

  it.each(["down", "right"] as const)(
    "allows a cross-sheet %s cut at the same coordinates because the ranges cannot overlap",
    (shift) => {
      const { engine, session, sourceSheetId, targetSheetId } = createSmallCutSession(false);
      expect(engine.setCellInput(sourceSheetId, 3, 3, "cross-sheet source"))
        .toEqual({ ok: true });
      session.selection.setActiveCell({ row: 3, col: 3 });
      session.clipboard.cut();
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell({ row: 3, col: 3 });

      expect(session.clipboard.insertCells(shift)).toBe(true);
      expect(engine.getCellData(sourceSheetId, 3, 3)).toBeUndefined();
      expect(engine.getCellData(targetSheetId, 3, 3)?.input)
        .toBe("cross-sheet source");
    },
  );

  it.each(["merge", "table", "spill", "pivot"] as const)(
    "rejects a target lane that would split a %s without leaking state",
    (restriction) => {
      const fixture = createRestrictedTargetFixture(restriction);
      expectRejectedAtomically(
        fixture.engine,
        fixture.session,
        () => fixture.session.clipboard.insertCells("down"),
      );
      fixture.expectFixtureIntact();
    },
  );
});

function createSmallCutSession(seedTarget: boolean): {
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  sourceSheetId: string;
  targetSheetId: string;
} {
  const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  const targetSheetId = engine.addSheet();
  const session = new SpreadsheetSession(engine);
  if (seedTarget) {
    expect(engine.setCellInput(targetSheetId, 3, 3, "target")).toEqual({ ok: true });
  }
  return { engine, session, sourceSheetId, targetSheetId };
}

function expectRejectedAtomically(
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
  const clipboardBefore = session.clipboard.getPayload();
  const clipboardOverlayBefore = session.clipboard.getOverlayModel();
  const listener = vi.fn();
  const unsubscribe = engine.subscribe(listener);

  expect(reject()).toBe(false);

  unsubscribe();
  expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
  expect(engine.getRuntimeRevision()).toBe(revisionBefore);
  expect(listener).not.toHaveBeenCalled();
  expect(session.getState()).toMatchObject({
    historyHeadVersion: historyBefore.head,
    undoStack: historyBefore.undo,
    redoStack: historyBefore.redo,
    clipboardMode: "cut",
  });
  expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
  expect(session.clipboard.getOverlayModel()).toEqual(clipboardOverlayBefore);
}

function createRestrictedTargetFixture(
  restriction: "merge" | "table" | "spill" | "pivot",
): {
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  expectFixtureIntact(): void;
} {
  const engine = new SpreadsheetEngine({
    cols: 10,
    persistence: null,
    rows: 10,
    includeDefaultFormulaFunctionPacks: restriction === "spill" ? false : undefined,
    formulaFunctionPacks: restriction === "spill" ? FORMULA_FUNCTION_PACKS : undefined,
  });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.setCellInput(sourceSheetId, 7, 7, "cut source")).toEqual({ ok: true });
  let targetSheetId = sourceSheetId;
  let target = { row: 1, col: 1 };
  let expectFixtureIntact: () => void;

  if (restriction === "merge") {
    expect(engine.mergeRange(targetSheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 1, col: 2 },
    })).toMatchObject({ ok: true, changed: true });
    expectFixtureIntact = () => {
      expect(engine.getMergeInfo(targetSheetId, target)?.region).toEqual({
        start: { row: 1, col: 1 },
        end: { row: 1, col: 2 },
      });
    };
  } else if (restriction === "table") {
    expect(engine.setCellInput(targetSheetId, 1, 1, "Name")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 1, 2, "Value")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 2, 1, "Tea")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 2, 2, "2")).toEqual({ ok: true });
    const table = engine.createTableFromRange(targetSheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 3, col: 2 },
    });
    if (!table) throw new Error("Expected restricted table fixture creation to succeed.");
    expectFixtureIntact = () => {
      expect(engine.getTable(table.id)?.range).toEqual({
        start: { row: 1, col: 1 },
        end: { row: 3, col: 2 },
      });
    };
  } else if (restriction === "spill") {
    expect(engine.setCellInput(targetSheetId, 0, 1, "=SEQUENCE(2,2)"))
      .toEqual({ ok: true });
    target = { row: 1, col: 1 };
    expect(engine.getCellData(targetSheetId, target.row, target.col)?.spill)
      .toEqual({ kind: "child", anchor: { row: 0, col: 1 } });
    expectFixtureIntact = () => {
      expect(engine.getCellData(targetSheetId, 0, 1)?.spill)
        .toEqual({ kind: "anchor", width: 2, height: 2 });
      expect(engine.getCellData(targetSheetId, 1, 1)?.spill)
        .toEqual({ kind: "child", anchor: { row: 0, col: 1 } });
    };
  } else {
    [["Region", "Sales"], ["East", "10"], ["West", "20"]].forEach(
      (inputs, row) => inputs.forEach((input, col) => {
        expect(engine.setCellInput(sourceSheetId, row, col, input)).toEqual({ ok: true });
      }),
    );
    const session = new SpreadsheetSession(engine);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const created = session.pivotTables.createFromSelection(undefined, {
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected restricted PivotTable fixture creation to succeed.");
    targetSheetId = created.pivotTable.sheetId;
    const region = engine.getPivotTableResultState(created.pivotTable.id)?.region?.range;
    if (!region) throw new Error("Expected the restricted PivotTable to have a result region.");
    target = {
      row: Math.min(region.end.row, region.start.row + 1),
      col: region.start.col,
    };
    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell({ row: 7, col: 7 });
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell(target);
    return {
      engine,
      session,
      expectFixtureIntact: () => {
        expect(engine.getPivotTableResultState(created.pivotTable.id)?.region?.range)
          .toEqual(region);
      },
    };
  }

  const session = new SpreadsheetSession(engine);
  session.selection.setActiveCell({ row: 7, col: 7 });
  session.clipboard.cut();
  session.sheets.setActiveSheet(targetSheetId);
  session.selection.setActiveCell(target);
  return { engine, session, expectFixtureIntact };
}
