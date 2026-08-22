import { describe, expect, expectTypeOf, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS as FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  captureWorkbookCellTransferPayload,
  createPivotRangeSource,
  createWorkbookCellTransferWrite,
  isWorkbookRangeMoveDestinationWrite,
  SpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeFillMetadataPlan,
  type WorkbookRangeMoveDestinationWrite,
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

function singleCellMove(
  engine: SpreadsheetEngine,
  sheetId: string,
  target = { row: 2, col: 2 },
): WorkbookRangeMoveBundleInput {
  return {
    sourceRuntimeIdentity: engine.getRuntimeIdentity(),
    sourceRuntimeRevision: engine.getRuntimeRevision(),
    sourceSheetId: sheetId,
    targetSheetId: sheetId,
    sourceRange: {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    },
    targetStart: target,
    targetWrites: [createWorkbookCellTransferWrite(
      { sheetId, ...target },
      captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, 0)!),
    )],
    targetMetadataPlan: emptyMetadataPlan(),
  };
}

function validCommentThread() {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {
    persons: [{ id: personId, displayName: "Ada" }],
    comments: [{
      id: "22222222-2222-4222-8222-222222222222",
      personId,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Review",
      mentions: [{
        id: "33333333-3333-4333-8333-333333333333",
        personId,
        startIndex: 0,
        length: 3,
      }],
    }],
  };
}

function withTransferWrite(
  base: WorkbookRangeMoveBundleInput,
  payload: unknown,
  extras: Record<string, unknown> = {},
): unknown {
  return {
    ...base,
    targetWrites: [{
      kind: "transfer",
      sheetId: base.targetSheetId,
      row: base.targetStart.row,
      col: base.targetStart.col,
      payload,
      ...extras,
    }],
  };
}

function expectAtomicRejection(
  engine: SpreadsheetEngine,
  invoke: () => unknown,
): unknown {
  const documentBefore = engine.createDocumentSnapshot();
  const revisionBefore = engine.getRuntimeRevision();
  const listener = vi.fn();
  const unsubscribe = engine.subscribe(listener);
  const result = invoke();
  unsubscribe();
  expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
  expect(engine.getRuntimeRevision()).toBe(revisionBefore);
  expect(listener).not.toHaveBeenCalled();
  return result;
}

describe("Workbook range-move atomic contract", () => {
  it("exposes only transfer/delete destinations and rewrites a transferred formula", () => {
    expectTypeOf<WorkbookRangeMoveBundleInput["targetWrites"][number]>()
      .toEqualTypeOf<WorkbookRangeMoveDestinationWrite>();
    expectTypeOf<Extract<
      WorkbookRangeMoveBundleInput["targetWrites"][number],
      { kind: "input" }
    >>().toEqualTypeOf<never>();

    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "=A1+1")).toEqual({ ok: true });
    const input = singleCellMove(engine, sheetId, { row: 0, col: 1 });

    expect(engine.moveRangeBundle(input)).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=B1+1");
  });

  it("accepts a canonical rich transfer write at the direct Workbook boundary", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const commentThread = validCommentThread();
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "source",
      format: {
        align: "center",
        bold: true,
        dataBar: {
          color: "#123456",
          ratio: 0.5,
          axisRatio: 0.25,
          axisColor: "#000000",
          direction: "positive",
          showValue: true,
        },
      },
      hyperlink: { kind: "external", target: "https://example.test" },
      note: { author: "Ada", text: "Review" },
      commentThread,
    }])).toEqual({ ok: true });
    const input = singleCellMove(engine, sheetId);

    expect(input.targetWrites.every(isWorkbookRangeMoveDestinationWrite)).toBe(true);
    expect(engine.moveRangeBundle(input)).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 2, 2)).toMatchObject({
      input: "source",
      format: { align: "center", bold: true },
      hyperlink: { kind: "external", target: "https://example.test" },
      note: { author: "Ada", text: "Review" },
      commentThread,
    });
  });

  it.each(["input", "format"] as const)(
    "runtime-rejects an unsupported %s destination write atomically",
    (kind) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
      const base = singleCellMove(engine, sheetId);
      const unsupportedWrite = kind === "input"
        ? { kind, sheetId, row: 2, col: 2, input: "replacement" }
        : { kind, sheetId, row: 2, col: 2 };
      const malformed = {
        ...base,
        targetWrites: [unsupportedWrite],
      } as unknown as WorkbookRangeMoveBundleInput;

      expect(expectAtomicRejection(
        engine,
        () => engine.moveRangeBundle(malformed),
      )).toMatchObject({ ok: false, error: { code: "invalidTargetWrite" } });
    },
  );

  it.each([
    ["null input", () => null, "invalidMoveInput"],
    ["revoked outer proxy", (base: WorkbookRangeMoveBundleInput) => {
      const hostile = Proxy.revocable(base, {});
      hostile.revoke();
      return hostile.proxy;
    }, "invalidMoveInput"],
    ["null source range", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      sourceRange: null,
    }), "invalidSourceRange"],
    ["null destination writes", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetWrites: null,
    }), "invalidTargetWrite"],
    ["null metadata", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetMetadataPlan: null,
    }), "invalidTargetMetadata"],
    ["malformed nested metadata range", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "bad-cf",
          priority: 0,
          ranges: null,
          condition: { type: "formula", formula: "=TRUE" },
          format: { bold: true },
        }],
      },
    }), "invalidTargetMetadata"],
    ["null nested transfer payload", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetWrites: [{
        kind: "transfer",
        sheetId: base.targetSheetId,
        row: base.targetStart.row,
        col: base.targetStart.col,
        payload: null,
      }],
    }), "invalidTargetWrite"],
    ["malformed nested transfer hyperlink", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetWrites: [{
        kind: "transfer",
        sheetId: base.targetSheetId,
        row: base.targetStart.row,
        col: base.targetStart.col,
        payload: {
          input: "source",
          hyperlink: {
            kind: "range",
            sheetId: base.sourceSheetId,
            range: null,
          },
        },
      }],
    }), "invalidTargetWrite"],
    ["non-boolean transfer format flag", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, { input: "source", format: { bold: "yes" } })
    ), "invalidTargetWrite"],
    ["invalid transfer format union", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, { input: "source", format: { align: "diagonal" } })
    ), "invalidTargetWrite"],
    ["malformed nested transfer data bar", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, {
        input: "source",
        format: {
          dataBar: {
            color: "#123456",
            ratio: Number.NaN,
            axisRatio: 0.5,
            axisColor: "#000000",
            direction: "positive",
            showValue: true,
          },
        },
      })
    ), "invalidTargetWrite"],
    ["malformed nested transfer icon set", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, {
        input: "source",
        format: { iconSet: { iconSet: "3Arrows", iconIndex: 4, showValue: true } },
      })
    ), "invalidTargetWrite"],
    ["malformed transfer note", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, { input: "source", note: { author: 42, text: "Review" } })
    ), "invalidTargetWrite"],
    ["string-array transfer comment thread", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, {
        input: "source",
        commentThread: { persons: ["bad-person"], comments: ["bad-comment"] },
      })
    ), "invalidTargetWrite"],
    ["malformed transfer comment person", (base: WorkbookRangeMoveBundleInput) => {
      const commentThread = validCommentThread();
      commentThread.persons[0]!.displayName = "";
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["malformed transfer comment timestamp", (base: WorkbookRangeMoveBundleInput) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.createdAt = "not-a-time";
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["malformed transfer comment status", (base: WorkbookRangeMoveBundleInput) => {
      const commentThread = validCommentThread();
      return withTransferWrite(base, {
        input: "source",
        commentThread: {
          ...commentThread,
          comments: [{ ...commentThread.comments[0], done: "yes" }],
        },
      });
    }, "invalidTargetWrite"],
    ["malformed transfer comment mention", (base: WorkbookRangeMoveBundleInput) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.mentions[0]!.startIndex = -1;
      return withTransferWrite(base, { input: "source", commentThread });
    }, "invalidTargetWrite"],
    ["non-finite transfer materialization", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(
        base,
        { input: "source" },
        { materialization: { value: { kind: "number", value: Number.NaN } } },
      )
    ), "invalidTargetWrite"],
    ["formula transfer materialization source", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(
        base,
        { input: "source" },
        { materialization: { value: "source", source: { kind: "formula" } } },
      )
    ), "invalidTargetWrite"],
    ["unexpected transfer payload field", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, {
        input: "source",
        spill: { kind: "anchor", width: 1, height: 1 },
      })
    ), "invalidTargetWrite"],
    ["throwing transfer payload getter", (base: WorkbookRangeMoveBundleInput) => (
      withTransferWrite(base, Object.defineProperty({}, "input", {
        enumerable: true,
        get: () => { throw new Error("hostile getter"); },
      }))
    ), "invalidTargetWrite"],
    ["malformed delete destination", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetWrites: [{
        kind: "delete",
        row: base.targetStart.row,
        col: base.targetStart.col,
      }],
    }), "invalidTargetWrite"],
    ["malformed nested metadata condition", (base: WorkbookRangeMoveBundleInput) => ({
      ...base,
      targetMetadataPlan: {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "bad-cf",
          priority: 0,
          ranges: [{ start: base.targetStart, end: base.targetStart }],
          condition: {},
          format: { bold: true },
        }],
      },
    }), "invalidTargetMetadata"],
  ] as const)("runtime-rejects %s without throwing or publishing", (
    _label,
    createMalformed,
    code,
  ) => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const base = singleCellMove(engine, sheetId);
    const malformed = createMalformed(base) as unknown as WorkbookRangeMoveBundleInput;

    expect(expectAtomicRejection(
      engine,
      () => engine.moveRangeBundle(malformed),
    )).toMatchObject({ ok: false, error: { code } });
  });

  it("rejects foreign and stale source preconditions before mutation", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const foreign = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });

    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle({
      ...singleCellMove(engine, sheetId),
      sourceRuntimeIdentity: foreign.getRuntimeIdentity(),
    }))).toMatchObject({ ok: false, error: { code: "foreignSource" } });
    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle({
      ...singleCellMove(engine, sheetId),
      sourceRuntimeRevision: engine.getRuntimeRevision() - 1,
    }))).toMatchObject({ ok: false, error: { code: "staleSource" } });
  });

  it.each([
    [
      "negative source",
      (input: WorkbookRangeMoveBundleInput) => ({
        ...input,
        sourceRange: {
          start: { row: -1, col: 0 },
          end: { row: -1, col: 0 },
        },
      }),
      "invalidSourceRange",
    ],
    [
      "source outside the current grid",
      (input: WorkbookRangeMoveBundleInput) => ({
        ...input,
        sourceRange: {
          start: { row: 6, col: 0 },
          end: { row: 6, col: 0 },
        },
      }),
      "invalidSourceRange",
    ],
    [
      "negative target",
      (input: WorkbookRangeMoveBundleInput) => ({
        ...input,
        targetStart: { row: -1, col: 0 },
        targetWrites: [{
          kind: "delete" as const,
          sheetId: input.targetSheetId,
          row: -1,
          col: 0,
        }],
      }),
      "invalidTargetRange",
    ],
    [
      "non-finite target",
      (input: WorkbookRangeMoveBundleInput) => ({
        ...input,
        targetStart: { row: Number.POSITIVE_INFINITY, col: 0 },
        targetWrites: [{
          kind: "delete" as const,
          sheetId: input.targetSheetId,
          row: Number.POSITIVE_INFINITY,
          col: 0,
        }],
      }),
      "invalidTargetRange",
    ],
  ])("rejects a %s coordinate", (_label, mutate, code) => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle(
      mutate(singleCellMove(engine, sheetId)),
    ))).toMatchObject({ ok: false, error: { code } });
  });

  it("requires one unique destination write for every target cell", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "a")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 1, "b")).toEqual({ ok: true });
    const base = {
      ...singleCellMove(engine, sheetId),
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      targetStart: { row: 2, col: 2 },
    };
    const oneWrite: WorkbookRangeMoveDestinationWrite = {
      kind: "delete",
      sheetId,
      row: 2,
      col: 2,
    };

    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle({
      ...base,
      targetWrites: [oneWrite],
    }))).toMatchObject({ ok: false, error: { code: "invalidTargetWrite" } });
    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle({
      ...base,
      targetWrites: [oneWrite, oneWrite],
    }))).toMatchObject({ ok: false, error: { code: "invalidTargetWrite" } });
  });

  it("rolls back before notifying when synchronous persistence fails", () => {
    let fail = false;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => {
        if (fail) throw new Error("disk unavailable");
      },
    };
    const engine = new SpreadsheetEngine({ cols: 6, persistence, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const input = singleCellMove(engine, sheetId);
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    fail = true;

    expect(() => engine.moveRangeBundle(input)).toThrow("disk unavailable");
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(listener).not.toHaveBeenCalled();
  });

  it("restores snapshotted volatile values exactly when persistence fails", () => {
    let fail = false;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => {
        if (fail) throw new Error("disk unavailable");
      },
    };
    let randomCall = 0;
    vi.spyOn(Math, "random").mockImplementation(() => {
      randomCall += 1;
      return randomCall / 10;
    });
    const engine = new SpreadsheetEngine({
      cols: 6,
      formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
      includeDefaultFormulaFunctionPacks: false,
      persistence,
      rows: 6,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, 3, "1")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, 4, "=D5+1")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 5, 5, "=RAND()")).toEqual({ ok: true });
    const input = singleCellMove(engine, sheetId);
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    fail = true;

    expect(() => engine.moveRangeBundle(input)).toThrow("disk unavailable");
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(listener).not.toHaveBeenCalled();

    fail = false;
    expect(engine.setCellInput(sheetId, 4, 3, "2")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 4, 4)?.value).toEqual({
      kind: "number",
      value: 3,
    });
  });

  it("reports listener failures while completing every subscriber", () => {
    let saves = 0;
    const onListenerError = vi.fn();
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({
      cols: 6,
      onListenerError,
      persistence,
      rows: 6,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const input = singleCellMove(engine, sheetId);
    const revisionBefore = engine.getRuntimeRevision();
    saves = 0;
    const firstListener = vi.fn(() => { throw new Error("listener failed"); });
    const secondListener = vi.fn();
    engine.subscribe(firstListener);
    engine.subscribe(secondListener);

    expect(engine.moveRangeBundle(input)).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("source");
    expect(engine.getRuntimeRevision()).toBe(revisionBefore + 1);
    expect(saves).toBe(1);
    expect(firstListener).toHaveBeenCalledTimes(1);
    expect(secondListener).toHaveBeenCalledTimes(1);
    expect(onListenerError).toHaveBeenCalledTimes(1);
    expect(onListenerError.mock.calls[0]?.[0]).toEqual(new Error("listener failed"));
  });

  it("rebinds an unchanged moved Pivot range without hidden publications", async () => {
    let saves = 0;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({ cols: 12, persistence, rows: 24 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const values = [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sheetId, rowIndex, colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceId = "atomic-moved-pivot";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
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
    const targetStart = { row: 4, col: 3 };
    const writes: WorkbookRangeMoveDestinationWrite[] = [];
    for (let row = 0; row < 3; row += 1) {
      for (let col = 0; col < 2; col += 1) {
        writes.push(createWorkbookCellTransferWrite(
          { sheetId, row: targetStart.row + row, col: targetStart.col + col },
          captureWorkbookCellTransferPayload(engine.getCellData(sheetId, row, col)!),
        ));
      }
    }
    const revisionBefore = engine.getRuntimeRevision();
    const resultRevisionBefore = pivot.pivotTable.resultRevision;
    const listener = vi.fn();
    engine.subscribe(listener);
    saves = 0;

    expect(engine.moveRangeBundle({
      sourceRuntimeIdentity: engine.getRuntimeIdentity(),
      sourceRuntimeRevision: revisionBefore,
      sourceSheetId: sheetId,
      targetSheetId: sheetId,
      sourceRange: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      targetStart,
      targetWrites: writes,
      targetMetadataPlan: emptyMetadataPlan(),
    })).toEqual({ ok: true });
    await Promise.resolve();
    await Promise.resolve();

    expect(engine.getRuntimeRevision()).toBe(revisionBefore + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(saves).toBe(1);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      sheetId,
      range: { start: targetStart, end: { row: 6, col: 4 } },
    });
    expect(engine.getCachedResolvedPivotSource(sourceId)).toMatchObject({
      sheetId,
      sourceRows: [5, 6],
    });
    expect(engine.getPivotTable(pivot.pivotTable.id)?.resultRevision)
      .toBe(resultRevisionBefore);
  });

  it("rejects a transitive automatic Pivot source change atomically", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 24 });
    const sheetId = engine.getState().sheetOrder[0]!;
    [
      [0, 0, "Region"],
      [0, 1, "Computed"],
      [1, 0, "East"],
      [1, 1, "=D1"],
      [0, 3, "10"],
      [0, 4, "20"],
    ].forEach(([row, col, value]) => {
      expect(engine.setCellInput(sheetId, row as number, col as number, value as string))
        .toEqual({ ok: true });
    });
    const sourceId = "atomic-transitive-pivot";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      refreshPolicy: "onSourceChange",
    }))).not.toBeNull();
    expect(engine.createPivotTable({
      anchor: { row: 12, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum",
          id: "sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId,
      sourceId,
    }).ok).toBe(true);
    const input = {
      ...singleCellMove(engine, sheetId, { row: 0, col: 3 }),
      sourceRange: { start: { row: 0, col: 4 }, end: { row: 0, col: 4 } },
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId, row: 0, col: 3 },
        captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, 4)!),
      )],
    };

    expect(expectAtomicRejection(engine, () => engine.moveRangeBundle(input)))
      .toMatchObject({ ok: false, error: { code: "pivotRefreshRequired" } });
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("10");
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("20");
    expect(engine.getCellData(sheetId, 1, 1)?.value).toMatchObject({
      kind: "number",
      value: 10,
    });
  });
});
