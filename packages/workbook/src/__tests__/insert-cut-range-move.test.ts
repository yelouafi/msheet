import { describe, expect, it, vi } from "vitest";
import {
  captureWorkbookCellTransferPayload,
  createPivotRangeSource,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeFillMetadataPlan,
  type WorkbookRangeMoveBundleInput,
} from "../index";

function emptyMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

function singleCellInsertMove(
  engine: SpreadsheetEngine,
  sourceSheetId: string,
  targetSheetId: string,
  shift: "down" | "right",
  target = { row: 4, col: 4 },
): WorkbookRangeMoveBundleInput {
  return {
    sourceRuntimeIdentity: engine.getRuntimeIdentity(),
    sourceRuntimeRevision: engine.getRuntimeRevision(),
    sourceSheetId,
    targetSheetId,
    sourceRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    targetStart: target,
    targetWrites: [createWorkbookCellTransferWrite(
      { sheetId: targetSheetId, ...target },
      captureWorkbookCellTransferPayload(engine.getCellData(sourceSheetId, 0, 0)!),
    )],
    targetMetadataPlan: emptyMetadataPlan(),
    targetPlacement: { kind: "insertCells", shift },
  };
}

describe("Workbook insert-cells cut range move", () => {
  it.each([
    { scope: "same", shift: "down", shifted: "E6" },
    { scope: "same", shift: "right", shifted: "F5" },
    { scope: "cross", shift: "down", shifted: "E6" },
    { scope: "cross", shift: "right", shifted: "F5" },
  ] as const)(
    "$scope-sheet shift $shift applies the structural transform before the cut transform",
    ({ scope, shift, shifted }) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
      const targetSheetId = scope === "same" ? sourceSheetId : engine.addSheet();
      if (scope === "cross") expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      const targetQualifier = scope === "cross" ? "Report!" : "";
      expect(engine.setCellInput(
        sourceSheetId,
        0,
        0,
        `=A1+${targetQualifier}E5`,
      )).toEqual({ ok: true });
      expect(engine.setCellInput(
        sourceSheetId,
        8,
        8,
        `=A1+${targetQualifier}E5`,
      )).toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, 4, 4, "lane"))
        .toEqual({ ok: true });

      expect(engine.moveRangeBundle(singleCellInsertMove(
        engine,
        sourceSheetId,
        targetSheetId,
        shift,
      ))).toEqual({ ok: true });

      expect(engine.getCellData(sourceSheetId, 0, 0)).toBeUndefined();
      expect(engine.getCellData(targetSheetId, 4, 4)?.input)
        .toBe(`=E5+${targetQualifier}${shifted}`);
      expect(engine.getCellData(sourceSheetId, 8, 8)?.input)
        .toBe(`=${targetQualifier}E5+${targetQualifier}${shifted}`);
      const shiftedCoord = shift === "down"
        ? { row: 5, col: 4 }
        : { row: 4, col: 5 };
      expect(engine.getCellData(targetSheetId, shiftedCoord.row, shiftedCoord.col)?.input)
        .toBe("lane");
    },
  );

  it("transforms detached cell, range hyperlink, CF, and DV references before placement", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "=A1+E5")).toEqual({ ok: true });
    expect(engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "range",
      sheetId,
      range: { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } },
    })).toBe(true);
    const sourceRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
    const cfId = engine.addConditionalFormatRule(sheetId, {
      ranges: [sourceRange],
      condition: { type: "formula", formula: "=A1+E5>0" },
      format: { bold: true },
    });
    const dvId = engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [sourceRange],
      formula: "=A1+E5>0",
      invalidBehavior: "warn",
    });
    const sourceCf = engine.createDocumentSnapshot().sheets[sheetId]?.conditionalFormats
      ?.find((rule) => rule.id === cfId)!;
    const sourceDv = engine.getDataValidationRules(sheetId)
      .find((rule) => rule.id === dvId)!;
    const input = singleCellInsertMove(engine, sheetId, sheetId, "down");

    expect(engine.moveRangeBundle({
      ...input,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{ ...sourceCf, ranges: [targetRange] }],
        dataValidationRules: [{ ...sourceDv, ranges: [targetRange] }],
        targetRanges: [targetRange],
      },
    })).toMatchObject({ ok: true });

    expect(engine.getCellData(sheetId, 4, 4)).toMatchObject({
      input: "=E5+E6",
      hyperlink: {
        kind: "range",
        sheetId,
        range: { start: { row: 5, col: 4 }, end: { row: 5, col: 4 } },
      },
    });
    expect(engine.getSheet(sheetId)?.conditionalFormats).toEqual(
      expect.arrayContaining([expect.objectContaining({
        condition: { type: "formula", formula: "=E5+E6>0" },
        ranges: [targetRange],
      })]),
    );
    expect(engine.getDataValidationRules(sheetId)).toEqual(
      expect.arrayContaining([expect.objectContaining({
        condition: expect.objectContaining({
          kind: "customFormula",
          formula: "=E5+E6>0",
        }),
        ranges: [targetRange],
      })]),
    );
  });

  it("expands repeated-qualified partial-lane ranges in surviving and detached formulas", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Target Sheet")).toBe(true);
    const formula = "=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)";
    expect(engine.setCellInput(sourceSheetId, 0, 0, formula)).toEqual({ ok: true });
    expect(engine.setCellInput(sourceSheetId, 8, 8, formula)).toEqual({ ok: true });

    expect(engine.moveRangeBundle(singleCellInsertMove(
      engine,
      sourceSheetId,
      targetSheetId,
      "down",
    ))).toEqual({ ok: true });

    const expected = "=SUM('Target Sheet'!D5:'TARGET SHEET'!F8)";
    expect(engine.getCellData(targetSheetId, 4, 4)?.input).toBe(expected);
    expect(engine.getCellData(sourceSheetId, 8, 8)?.input).toBe(expected);
  });

  it("validates a moved range-list rule against the populated final target batch", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
    const values = [
      ["Allowed", "Allowed"],
      ["Allowed", "Invalid"],
      ["Other", "Other"],
    ];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sourceSheetId, rowIndex, colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceRange = { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } };
    const ruleId = engine.addListDataValidationRule(sourceSheetId, {
      ranges: [sourceRange],
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
      },
      invalidBehavior: "warn",
    });
    const sourceRule = engine.getDataValidationRules(sourceSheetId)
      .find((rule) => rule.id === ruleId)!;
    const targetRange = { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } };
    const targetWrites = values.flatMap((row, rowIndex) => row.map((_value, colIndex) => (
      createWorkbookCellTransferWrite(
        { sheetId: targetSheetId, row: 4 + rowIndex, col: 4 + colIndex },
        captureWorkbookCellTransferPayload(
          engine.getCellData(sourceSheetId, rowIndex, colIndex)!,
        ),
      )
    )));

    expect(engine.moveRangeBundle({
      sourceRuntimeIdentity: engine.getRuntimeIdentity(),
      sourceRuntimeRevision: engine.getRuntimeRevision(),
      sourceSheetId,
      targetSheetId,
      sourceRange,
      targetStart: targetRange.start,
      targetWrites,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        dataValidationRules: [{ ...sourceRule, ranges: [targetRange] }],
        targetRanges: [targetRange],
      },
      targetPlacement: { kind: "insertCells", shift: "down" },
    })).toEqual({
      ok: true,
      warnings: [{
        code: "dataValidationWarning",
        message: "This value is not in the allowed list: Allowed, Other",
        sheetId: targetSheetId,
        coord: { row: 5, col: 5 },
        ruleId: "dv-2",
        behavior: "warn",
        conditionKind: "list",
      }],
    });
    expect(engine.getDataValidationRules(targetSheetId)).toEqual(
      expect.arrayContaining([expect.objectContaining({
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: targetSheetId,
            range: { start: { row: 5, col: 4 }, end: { row: 6, col: 4 } },
          },
        },
      })]),
    );
  });

  it("rejects invalid placement, a same-sheet source in the full lane, and a target table split", () => {
    const invalidEngine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const invalidSheetId = invalidEngine.getState().sheetOrder[0]!;
    expect(invalidEngine.setCellInput(invalidSheetId, 0, 0, "source"))
      .toEqual({ ok: true });
    const invalidInput = singleCellInsertMove(
      invalidEngine,
      invalidSheetId,
      invalidSheetId,
      "down",
    );
    expect(invalidEngine.moveRangeBundle({
      ...invalidInput,
      targetPlacement: { kind: "insertCells", shift: "up" },
    } as unknown as WorkbookRangeMoveBundleInput)).toMatchObject({
      ok: false,
      error: { code: "invalidMoveInput" },
    });

    const overlapEngine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const overlapSheetId = overlapEngine.getState().sheetOrder[0]!;
    expect(overlapEngine.setCellInput(overlapSheetId, 6, 4, "source"))
      .toEqual({ ok: true });
    const overlapTarget = { row: 2, col: 4 };
    expect(overlapEngine.moveRangeBundle({
      sourceRuntimeIdentity: overlapEngine.getRuntimeIdentity(),
      sourceRuntimeRevision: overlapEngine.getRuntimeRevision(),
      sourceSheetId: overlapSheetId,
      targetSheetId: overlapSheetId,
      sourceRange: { start: { row: 6, col: 4 }, end: { row: 6, col: 4 } },
      targetStart: overlapTarget,
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId: overlapSheetId, ...overlapTarget },
        captureWorkbookCellTransferPayload(overlapEngine.getCellData(overlapSheetId, 6, 4)!),
      )],
      targetMetadataPlan: emptyMetadataPlan(),
      targetPlacement: { kind: "insertCells", shift: "down" },
    })).toMatchObject({
      ok: false,
      error: { code: "sourceIntersectsInsertLane" },
    });

    const tableEngine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const tableSheetId = tableEngine.getState().sheetOrder[0]!;
    expect(tableEngine.setCellInput(tableSheetId, 0, 0, "source")).toEqual({ ok: true });
    expect(tableEngine.setCellInput(tableSheetId, 2, 4, "Header")).toEqual({ ok: true });
    expect(tableEngine.setCellInput(tableSheetId, 3, 4, "1")).toEqual({ ok: true });
    expect(tableEngine.createTableFromRange(tableSheetId, {
      topLeft: { row: 2, col: 4 },
      bottomRight: { row: 3, col: 4 },
    })).not.toBeNull();
    expect(tableEngine.moveRangeBundle(singleCellInsertMove(
      tableEngine,
      tableSheetId,
      tableSheetId,
      "right",
      { row: 2, col: 4 },
    ))).toMatchObject({
      ok: false,
      error: { code: "insertShiftConflict" },
    });
  });

  it("publishes and persists exactly once, and restores the shifted lane on persistence failure", () => {
    let saves = 0;
    let fail = false;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => {
        saves += 1;
        if (fail) throw new Error("disk unavailable");
      },
    };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, 4, "lane")).toEqual({ ok: true });
    let input = singleCellInsertMove(engine, sheetId, sheetId, "down");
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    saves = 0;

    expect(engine.moveRangeBundle(input)).toEqual({ ok: true });
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(saves).toBe(1);

    expect(engine.setCellInput(sheetId, 0, 0, "second")).toEqual({ ok: true });
    input = singleCellInsertMove(engine, sheetId, sheetId, "right", { row: 2, col: 2 });
    const before = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    listener.mockClear();
    fail = true;
    expect(() => engine.moveRangeBundle(input)).toThrow("disk unavailable");
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(listener).not.toHaveBeenCalled();
  });

  it("restores Pivot runtime and its shifted source exactly when persistence fails", () => {
    let fail = false;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => {
        if (fail) throw new Error("disk unavailable");
      },
    };
    const engine = new SpreadsheetEngine({ cols: 12, persistence, rows: 20 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "new-a")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 1, "new-b")).toEqual({ ok: true });
    const values = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sheetId, 4 + rowIndex, 4 + colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceId = "insert-cut-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } },
      refreshPolicy: "onSourceChange",
    }))).not.toBeNull();
    const pivot = engine.createPivotTable({
      anchor: { row: 12, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId,
      sourceId,
    });
    expect(pivot.ok).toBe(true);
    if (!pivot.ok) return;
    const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 5 } };
    const input: WorkbookRangeMoveBundleInput = {
      sourceRuntimeIdentity: engine.getRuntimeIdentity(),
      sourceRuntimeRevision: engine.getRuntimeRevision(),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
      targetStart: targetRange.start,
      targetWrites: [0, 1].map((col) => createWorkbookCellTransferWrite(
        { sheetId, row: 4, col: 4 + col },
        captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, col)!),
      )),
      targetMetadataPlan: { ...emptyMetadataPlan(), targetRanges: [targetRange] },
      targetPlacement: { kind: "insertCells", shift: "down" },
    };
    const documentBefore = engine.createDocumentSnapshot();
    const pivotBefore = engine.getPivotTableResultState(pivot.pivotTable.id);
    const revisionBefore = engine.getRuntimeRevision();
    fail = true;

    expect(() => engine.moveRangeBundle(input)).toThrow("disk unavailable");
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getPivotTableResultState(pivot.pivotTable.id)).toEqual(pivotBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
  });
});
