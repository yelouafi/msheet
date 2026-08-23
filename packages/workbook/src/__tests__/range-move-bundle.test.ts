import { describe, expect, it, vi } from "vitest";
import {
  captureWorkbookCellTransferPayload,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeFillMetadataPlan,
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

function sourcePrecondition(engine: SpreadsheetEngine) {
  return {
    sourceRuntimeIdentity: engine.getRuntimeIdentity(),
    sourceRuntimeRevision: engine.getRuntimeRevision(),
  };
}

function seedMoveSource(engine: SpreadsheetEngine, sheetId: string): void {
  for (let row = 0; row < 2; row += 1) {
    for (let col = 0; col < 2; col += 1) {
      expect(engine.setCellInput(sheetId, row, col, `${row},${col}`))
        .toEqual({ ok: true });
    }
  }
}

function moveSeededSource(
  engine: SpreadsheetEngine,
  sheetId: string,
  targetStart: { row: number; col: number },
) {
  const targetRange = {
    start: { ...targetStart },
    end: { row: targetStart.row + 1, col: targetStart.col + 1 },
  };
  const writes = [];
  for (let row = 0; row < 2; row += 1) {
    for (let col = 0; col < 2; col += 1) {
      writes.push(createWorkbookCellTransferWrite(
        {
          sheetId,
          row: targetStart.row + row,
          col: targetStart.col + col,
        },
        captureWorkbookCellTransferPayload(engine.getCellData(sheetId, row, col)!),
      ));
    }
  }
  return engine.moveRangeBundle({
    ...sourcePrecondition(engine),
    sourceSheetId: sheetId,
    targetSheetId: sheetId,
    sourceRange: {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    },
    targetStart,
    targetWrites: writes,
    targetMetadataPlan: {
      ...emptyMetadataPlan(),
      targetRanges: [targetRange],
    },
  });
}

describe("Workbook contiguous range-move bundle", () => {
  it.each(["same-sheet", "cross-sheet"] as const)(
    "%s rewrites differently-cased qualified cell and range references",
    (scope) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
      const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
      if (scope === "cross-sheet") {
        expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      }
      seedMoveSource(engine, sourceSheetId);
      expect(engine.setCellInput(sourceSheetId, 1, 1, "=inputs!A1"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(
        sourceSheetId,
        2,
        7,
        "=inputs!A1+SUM('INPUTS'!A1:'inputs'!B2)",
      )).toEqual({ ok: true });
      const targetStart = { row: 3, col: 3 };
      const writes = [];
      for (let row = 0; row < 2; row += 1) {
        for (let col = 0; col < 2; col += 1) {
          writes.push(createWorkbookCellTransferWrite(
            {
              sheetId: targetSheetId,
              row: targetStart.row + row,
              col: targetStart.col + col,
            },
            captureWorkbookCellTransferPayload(
              engine.getCellData(sourceSheetId, row, col)!,
            ),
          ));
        }
      }

      expect(engine.moveRangeBundle({
        ...sourcePrecondition(engine),
        sourceSheetId,
        targetSheetId,
        sourceRange: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        },
        targetStart,
        targetWrites: writes,
        targetMetadataPlan: emptyMetadataPlan(),
      })).toEqual({ ok: true });

      expect(engine.getCellData(targetSheetId, 4, 4)?.input).toBe("=D4");
      const targetQualifier = scope === "same-sheet" ? "" : "Report!";
      expect(engine.getCellData(sourceSheetId, 2, 7)?.input)
        .toBe(`=${targetQualifier}D4+SUM(${targetQualifier}D4:E5)`);
    },
  );

  it.each(["same-sheet", "cross-sheet"] as const)(
    "%s preserves worksheet-scoped names in moved cell, CF, and DV formulas",
    (scope) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);
      const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
      if (scope === "cross-sheet") {
        expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      }
      expect(engine.setCellInput(sourceSheetId, 8, 8, "7")).toEqual({ ok: true });
      expect(engine.defineNamedRange("LocalRate", {
        sheetId: sourceSheetId,
        start: { row: 8, col: 8 },
        scope: { kind: "worksheet", sheetId: sourceSheetId },
      })).toBe(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "=LocalRate"))
        .toEqual({ ok: true });
      const cfId = engine.addConditionalFormatRule(sourceSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        condition: { type: "formula", formula: "=LocalRate>0" },
        format: { bold: true },
      });
      const dvId = engine.addCustomFormulaDataValidationRule(sourceSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        formula: "=LocalRate>0",
      });
      const sourceCf = engine.createDocumentSnapshot().sheets[sourceSheetId]?.conditionalFormats
        ?.find((rule) => rule.id === cfId)!;
      const sourceDv = engine.getDataValidationRules(sourceSheetId)
        .find((rule) => rule.id === dvId)!;
      const target = { row: 3, col: 3 };
      const targetRange = { start: target, end: target };

      expect(engine.moveRangeBundle({
        ...sourcePrecondition(engine),
        sourceSheetId,
        targetSheetId,
        sourceRange: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
        targetStart: target,
        targetWrites: [createWorkbookCellTransferWrite(
          { sheetId: targetSheetId, ...target },
          captureWorkbookCellTransferPayload(
            engine.getCellData(sourceSheetId, 0, 0)!,
          ),
        )],
        targetMetadataPlan: {
          ...emptyMetadataPlan(),
          conditionalFormats: [{ ...sourceCf, ranges: [targetRange] }],
          dataValidationRules: [{ ...sourceDv, ranges: [targetRange] }],
          targetRanges: [targetRange],
        },
      })).toEqual({ ok: true });

      const qualifier = scope === "cross-sheet" ? "'Input Data'!" : "";
      expect(engine.getCellData(targetSheetId, target.row, target.col)).toMatchObject({
        input: `=${qualifier}LocalRate`,
        value: { kind: "number", value: 7 },
      });
      expect(engine.getSheet(targetSheetId)?.conditionalFormats)
        .toEqual(expect.arrayContaining([
          expect.objectContaining({
            condition: {
              type: "formula",
              formula: `=${qualifier}LocalRate>0`,
            },
            ranges: [targetRange],
          }),
        ]));
      expect(engine.getDataValidationRules(targetSheetId))
        .toEqual(expect.arrayContaining([
          expect.objectContaining({
            condition: expect.objectContaining({
              kind: "customFormula",
              formula: `=${qualifier}LocalRate>0`,
            }),
            ranges: [targetRange],
          }),
        ]));
    },
  );

  it("qualifies workbook names captured by a target-local shadow in moved cell, CF, and DV formulas", () => {
    const engine = new SpreadsheetEngine({
      cols: 12,
      persistence: null,
      rows: 12,
      workbookName: "Planning Book",
    });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
    expect(engine.setCellInput(sourceSheetId, 8, 0, "7")).toEqual({ ok: true });
    expect(engine.defineNamedRange("Rate", {
      sheetId: sourceSheetId,
      start: { row: 8, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.setCellInput(targetSheetId, 8, 0, "99")).toEqual({ ok: true });
    expect(engine.defineNamedRange("Rate", {
      sheetId: targetSheetId,
      start: { row: 8, col: 0 },
      scope: { kind: "worksheet", sheetId: targetSheetId },
    })).toBe(true);
    expect(engine.setCellInput(sourceSheetId, 0, 0, "=Rate"))
      .toEqual({ ok: true });
    const cfId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "formula", formula: "=Rate>0" },
      format: { bold: true },
    });
    const dvId = engine.addCustomFormulaDataValidationRule(sourceSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      formula: "=Rate>0",
    });
    const sourceCf = engine.createDocumentSnapshot().sheets[sourceSheetId]?.conditionalFormats
      ?.find((rule) => rule.id === cfId)!;
    const sourceDv = engine.getDataValidationRules(sourceSheetId)
      .find((rule) => rule.id === dvId)!;
    const target = { row: 3, col: 3 };
    const targetRange = { start: target, end: target };

    expect(engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId,
      targetSheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: target,
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId: targetSheetId, ...target },
        captureWorkbookCellTransferPayload(
          engine.getCellData(sourceSheetId, 0, 0)!,
        ),
      )],
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{ ...sourceCf, ranges: [targetRange] }],
        dataValidationRules: [{ ...sourceDv, ranges: [targetRange] }],
        targetRanges: [targetRange],
      },
    })).toEqual({ ok: true });

    expect(engine.getCellData(targetSheetId, target.row, target.col)).toMatchObject({
      input: "='Planning Book'!Rate",
      value: { kind: "number", value: 7 },
    });
    expect(engine.getSheet(targetSheetId)?.conditionalFormats).toEqual(
      expect.arrayContaining([expect.objectContaining({
        condition: { type: "formula", formula: "='Planning Book'!Rate>0" },
        ranges: [targetRange],
      })]),
    );
    expect(engine.getDataValidationRules(targetSheetId)).toEqual(
      expect.arrayContaining([expect.objectContaining({
        condition: expect.objectContaining({
          kind: "customFormula",
          formula: "='Planning Book'!Rate>0",
        }),
        ranges: [targetRange],
      })]),
    );
  });

  it.each(["same-sheet", "cross-sheet"] as const)(
    "%s ignores partial references owned by destination cells that are overwritten",
    (scope) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
      const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
      if (scope === "cross-sheet") {
        expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      }
      for (let row = 0; row < 2; row += 1) {
        for (let col = 0; col < 2; col += 1) {
          expect(engine.setCellInput(sourceSheetId, row, col, `${row},${col}`))
            .toEqual({ ok: true });
        }
      }
      expect(engine.setCellInput(
        targetSheetId,
        3,
        3,
        scope === "same-sheet"
          ? "=SUM(A1:C2)"
          : "=SUM(Inputs!A1:C2)",
      )).toEqual({ ok: true });
      const writes = [];
      for (let row = 0; row < 2; row += 1) {
        for (let col = 0; col < 2; col += 1) {
          writes.push(createWorkbookCellTransferWrite(
            { sheetId: targetSheetId, row: row + 3, col: col + 3 },
            captureWorkbookCellTransferPayload(
              engine.getCellData(sourceSheetId, row, col)!,
            ),
          ));
        }
      }

      expect(engine.moveRangeBundle({
        ...sourcePrecondition(engine),
        sourceSheetId,
        targetSheetId,
        sourceRange: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 1 },
        },
        targetStart: { row: 3, col: 3 },
        targetWrites: writes,
        targetMetadataPlan: emptyMetadataPlan(),
      })).toEqual({ ok: true });
      expect(engine.getCellData(targetSheetId, 3, 3)?.input).toBe("0,0");
    },
  );

  it.each(["conditional-format", "data-validation"] as const)(
    "ignores a partial reference in a fully overwritten destination %s owner",
    (ownerKind) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sheetId = engine.getState().sheetOrder[0]!;
      seedMoveSource(engine, sheetId);
      const targetRange = {
        start: { row: 3, col: 3 },
        end: { row: 4, col: 4 },
      };
      const ownerId = ownerKind === "conditional-format"
        ? engine.addConditionalFormatRule(sheetId, {
            ranges: [targetRange],
            condition: { type: "formula", formula: "=SUM(A1:C2)>0" },
            format: { bold: true },
          })
        : engine.addCustomFormulaDataValidationRule(sheetId, {
            ranges: [targetRange],
            formula: "=SUM(A1:C2)>0",
          });
      expect(ownerId).not.toBeNull();

      expect(moveSeededSource(engine, sheetId, targetRange.start))
        .toEqual({ ok: true });
      expect(engine.getSheet(sheetId)?.conditionalFormats
        ?.some((rule) => rule.id === ownerId) ?? false).toBe(false);
      expect(engine.getDataValidationRules(sheetId)
        .some((rule) => rule.id === ownerId)).toBe(false);
    },
  );

  it.each([
    {
      name: "multi-range owner with an outside survivor",
      ranges: [
        { start: { row: 3, col: 3 }, end: { row: 3, col: 3 } },
        { start: { row: 7, col: 7 }, end: { row: 7, col: 7 } },
      ],
      targetStart: { row: 3, col: 3 },
    },
    {
      name: "partially covered destination owner",
      ranges: [
        { start: { row: 3, col: 3 }, end: { row: 3, col: 5 } },
      ],
      targetStart: { row: 3, col: 3 },
    },
    {
      name: "destination owner that overlaps the source",
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
      ],
      targetStart: { row: 0, col: 1 },
    },
  ].flatMap((fixture) => (
    ["conditional-format", "data-validation"] as const
  ).map((ownerKind) => ({ ...fixture, ownerKind }))))(
    "keeps the partial guard for a $ownerKind $name",
    ({ ownerKind, ranges, targetStart }) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sheetId = engine.getState().sheetOrder[0]!;
      seedMoveSource(engine, sheetId);
      const ownerId = ownerKind === "conditional-format"
        ? engine.addConditionalFormatRule(sheetId, {
            ranges,
            condition: { type: "formula", formula: "=SUM(A1:C2)>0" },
            format: { bold: true },
          })
        : engine.addCustomFormulaDataValidationRule(sheetId, {
            ranges,
            formula: "=SUM(A1:C2)>0",
          });
      expect(ownerId).not.toBeNull();
      const before = engine.createDocumentSnapshot();
      const revisionBefore = engine.getRuntimeRevision();

      expect(moveSeededSource(engine, sheetId, targetStart)).toMatchObject({
        ok: false,
        error: {
          code: "partialReferenceIntersection",
          owner: { id: ownerId },
        },
      });
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    },
  );

  it("rejects a repeated-qualified partial reference range atomically", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Input Data")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
    const referenceSheetId = engine.addSheet();
    expect(engine.renameSheet(referenceSheetId, "Refs")).toBe(true);
    for (let row = 0; row < 2; row += 1) {
      for (let col = 0; col < 3; col += 1) {
        expect(engine.setCellInput(sourceSheetId, row, col, `${row},${col}`))
          .toEqual({ ok: true });
      }
    }
    expect(engine.setCellInput(
      referenceSheetId,
      0,
      0,
      "='Input Data'!A1:'Input Data'!C2",
    )).toEqual({ ok: true });
    const writes = [];
    for (let row = 0; row < 2; row += 1) {
      for (let col = 0; col < 2; col += 1) {
        writes.push(createWorkbookCellTransferWrite(
          { sheetId: targetSheetId, row: row + 3, col: col + 3 },
          captureWorkbookCellTransferPayload(
            engine.getCellData(sourceSheetId, row, col)!,
          ),
        ));
      }
    }
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    expect(engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId,
      targetSheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      targetStart: { row: 3, col: 3 },
      targetWrites: writes,
      targetMetadataPlan: emptyMetadataPlan(),
    })).toMatchObject({
      ok: false,
      error: { code: "partialReferenceIntersection" },
    });

    unsubscribe();
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(engine.getCellData(referenceSheetId, 0, 0)?.input)
      .toBe("='Input Data'!A1:'Input Data'!C2");
    expect(listener).not.toHaveBeenCalled();
  });

  it("does not exempt a destination-overlap cell whose source payload survives", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "1")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 1, "=SUM(A1:C1)"))
      .toEqual({ ok: true });
    const before = engine.createDocumentSnapshot();

    expect(engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      targetStart: { row: 0, col: 1 },
      targetWrites: [
        createWorkbookCellTransferWrite(
          { sheetId, row: 0, col: 1 },
          captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, 0)!),
        ),
        createWorkbookCellTransferWrite(
          { sheetId, row: 0, col: 2 },
          captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, 1)!),
        ),
      ],
      targetMetadataPlan: emptyMetadataPlan(),
    })).toMatchObject({
      ok: false,
      error: { code: "partialReferenceIntersection" },
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
  });

  it("publishes source clear, target write, and reference rewrite exactly once", () => {
    let saves = 0;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({ persistence });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "=A1+1")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 3, 3, "=A1")).toEqual({ ok: true });
    const payload = captureWorkbookCellTransferPayload(
      engine.getCellData(sheetId, 0, 0)!,
    );
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);
    const revision = engine.getRuntimeRevision();
    saves = 0;

    expect(engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 0, col: 1 },
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId, row: 0, col: 1 },
        payload,
      )],
      targetMetadataPlan: emptyMetadataPlan(),
    })).toEqual({ ok: true });

    unsubscribe();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=B1+1");
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("=B1");
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(saves).toBe(1);
  });

  it("rolls back state, counters, revision, subscribers, and persistence when prospective validation rejects", () => {
    let saves = 0;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({ persistence });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "blocked")).toEqual({ ok: true });
    const sourceRuleId = engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["allowed"],
      invalidBehavior: "reject",
    });
    expect(sourceRuleId).not.toBeNull();
    const sourceRule = engine.getDataValidationRules(sheetId)
      .find((rule) => rule.id === sourceRuleId)!;
    const payload = captureWorkbookCellTransferPayload(
      engine.getCellData(sheetId, 0, 0)!,
    );
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);
    saves = 0;

    const result = engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 0, col: 1 },
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId, row: 0, col: 1 },
        payload,
      )],
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        dataValidationRules: [{
          ...sourceRule,
          ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
        }],
        targetCoords: [{ row: 0, col: 1 }],
        targetRanges: [{
          start: { row: 0, col: 1 },
          end: { row: 0, col: 1 },
        }],
      },
    });

    unsubscribe();
    expect(result).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(saves).toBe(0);
  });

  it("moves a range hyperlink exactly once across a same-sheet overlap", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (let row = 0; row < 2; row += 1) {
      for (let col = 0; col < 2; col += 1) {
        expect(engine.setCellInput(sheetId, row, col, `${row},${col}`))
          .toEqual({ ok: true });
      }
    }
    expect(engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "range",
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
    })).toBe(true);
    const writes = [];
    for (let row = 0; row < 2; row += 1) {
      for (let col = 0; col < 2; col += 1) {
        writes.push(createWorkbookCellTransferWrite(
          { sheetId, row: row + 1, col: col + 1 },
          captureWorkbookCellTransferPayload(engine.getCellData(sheetId, row, col)!),
        ));
      }
    }

    expect(engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      targetStart: { row: 1, col: 1 },
      targetWrites: writes,
      targetMetadataPlan: emptyMetadataPlan(),
    })).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 1, 1)?.hyperlink).toEqual({
      kind: "range",
      sheetId,
      range: {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      },
    });
  });

  it("rejects destination writes outside the declared target before publication", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "source");
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    const result = engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 1, col: 1 },
      targetWrites: [{
        kind: "delete",
        sheetId,
        row: 9,
        col: 9,
      }],
      targetMetadataPlan: emptyMetadataPlan(),
    });

    unsubscribe();
    expect(result).toMatchObject({ ok: false, error: { code: "invalidTargetWrite" } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
  });

  it("rejects destination metadata outside the declared target before publication", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "source");
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    const result = engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 1, col: 1 },
      targetWrites: [{
        kind: "delete",
        sheetId,
        row: 1,
        col: 1,
      }],
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        targetRanges: [{
          start: { row: 9, col: 9 },
          end: { row: 9, col: 9 },
        }],
      },
    });

    unsubscribe();
    expect(result).toMatchObject({
      ok: false,
      error: { code: "invalidTargetMetadata" },
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
  });

  it("rejects guarded reference owners before any publication", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Header");
    engine.setCellInput(sheetId, 1, 0, "1");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    })).not.toBeNull();
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    const result = engine.moveRangeBundle({
      ...sourcePrecondition(engine),
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 3, col: 3 },
      targetWrites: [{
        kind: "delete",
        sheetId,
        row: 3,
        col: 3,
      }],
      targetMetadataPlan: emptyMetadataPlan(),
    });

    unsubscribe();
    expect(result).toMatchObject({ ok: false, error: { code: "tableIntersection" } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
  });
});
