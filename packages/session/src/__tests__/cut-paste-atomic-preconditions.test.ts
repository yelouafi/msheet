import { createBorderEdgeKey } from "@msheet/core/borders";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  isSpreadsheetClipboardPayload,
  type SpreadsheetClipboardPayload,
} from "../clipboard";

function createSession() {
  const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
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

function withClipboardCell(
  payload: SpreadsheetClipboardPayload,
  cell: unknown,
): unknown {
  return {
    ...payload,
    clipboard: {
      ...payload.clipboard,
      cells: { "0,0": cell },
    },
  };
}

describe("Cut -> Paste All atomic source preconditions", () => {
  it("rejects a stale cut without deleting newer source content or history", () => {
    const { engine, session, sheetId } = createSession();
    expect(engine.setCellInput(sheetId, 0, 0, "old")).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    expect(engine.setCellInput(sheetId, 0, 0, "new")).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 2, col: 2 });
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const historyBefore = session.getState().undoStack;
    const clipboardBefore = session.clipboard.getPayload();
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    expect(session.clipboard.paste()).toMatchObject({
      ok: false,
      error: { code: "staleSource" },
    });

    unsubscribe();
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();
    expect(session.getState().undoStack).toBe(historyBefore);
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(listener).not.toHaveBeenCalled();
  });

  it.each([
    ["another workbook", (payload: SpreadsheetClipboardPayload) => payload],
    ["a structured clone", (payload: SpreadsheetClipboardPayload) => (
      structuredClone(payload) as SpreadsheetClipboardPayload
    )],
    ["missing provenance", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: { ...payload.clipboard, cutSource: undefined },
    })],
  ])("rejects a cut payload from %s without touching the target workbook", (
    _label,
    preparePayload,
  ) => {
    const source = createSession();
    expect(source.engine.setCellInput(source.sheetId, 0, 0, "from-source"))
      .toEqual({ ok: true });
    source.session.selection.setActiveCell({ row: 0, col: 0 });
    source.session.clipboard.cut();
    const payload = preparePayload(source.session.clipboard.getPayload()!);

    const target = createSession();
    expect(target.engine.setCellInput(target.sheetId, 0, 0, "valuable-target"))
      .toEqual({ ok: true });
    target.session.selection.setActiveCell({ row: 2, col: 2 });
    const documentBefore = target.engine.createDocumentSnapshot();
    const revisionBefore = target.engine.getRuntimeRevision();
    const historyBefore = target.session.getState().undoStack;

    expect(target.session.clipboard.pastePayload(payload)).toMatchObject({
      ok: false,
      error: { code: "foreignSource" },
    });

    expect(target.engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(target.engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(target.engine.getCellData(target.sheetId, 0, 0)?.input)
      .toBe("valuable-target");
    expect(target.engine.getCellData(target.sheetId, 2, 2)).toBeUndefined();
    expect(target.session.getState().undoStack).toBe(historyBefore);
    expect(source.engine.getCellData(source.sheetId, 0, 0)?.input).toBe("from-source");
  });

  it.each([
    ["null payload", () => null],
    ["array payload", () => []],
    ["invalid clipboard mode", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboardMode: "move",
    })],
    ["null clipboard", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: null,
    })],
    ["inverted bounds", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        bounds: {
          topLeft: { row: 2, col: 2 },
          bottomRight: { row: 1, col: 1 },
        },
      },
    })],
    ["null cells", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: { ...payload.clipboard, cells: null },
    })],
    ["out-of-range cell key", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cells: { "4,4": null },
      },
    })],
    ["malformed transfer input", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cells: { "0,0": { input: 42 } },
      },
    })],
    ["non-boolean cell format flag", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, { input: "source", format: { bold: "yes" } })
    )],
    ["invalid cell format union", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, { input: "source", format: { align: "diagonal" } })
    )],
    ["malformed nested data-bar format", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        format: {
          dataBar: {
            color: "#123456",
            ratio: "wide",
            axisRatio: 0.5,
            axisColor: "#000000",
            direction: "positive",
            showValue: true,
          },
        },
      })
    )],
    ["malformed nested icon-set format", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        format: { iconSet: { iconSet: "3Arrows", iconIndex: 9, showValue: true } },
      })
    )],
    ["malformed external hyperlink", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        hyperlink: { kind: "external", target: 42 },
      })
    )],
    ["malformed note author", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        note: { author: 42, text: "Review" },
      })
    )],
    ["string-array comment thread", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        commentThread: { persons: ["bad-person"], comments: ["bad-comment"] },
      })
    )],
    ["malformed comment person", (payload: SpreadsheetClipboardPayload) => {
      const commentThread = validCommentThread();
      commentThread.persons[0]!.id = "not-a-uuid";
      return withClipboardCell(payload, { input: "source", commentThread });
    }],
    ["malformed comment timestamp", (payload: SpreadsheetClipboardPayload) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.createdAt = "yesterday";
      return withClipboardCell(payload, { input: "source", commentThread });
    }],
    ["malformed comment status", (payload: SpreadsheetClipboardPayload) => {
      const commentThread = validCommentThread();
      return withClipboardCell(payload, {
        input: "source",
        commentThread: {
          ...commentThread,
          comments: [{ ...commentThread.comments[0], done: "yes" }],
        },
      });
    }],
    ["malformed comment mention", (payload: SpreadsheetClipboardPayload) => {
      const commentThread = validCommentThread();
      commentThread.comments[0]!.mentions[0]!.length = 99;
      return withClipboardCell(payload, { input: "source", commentThread });
    }],
    ["non-finite calculated value", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        calculatedValue: { kind: "number", value: Number.NaN },
      })
    )],
    ["non-finite materialized value", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        materializedValue: { value: { kind: "number", value: Number.NaN } },
      })
    )],
    ["formula materialization source", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        materializedValue: { value: "source", source: { kind: "formula" } },
      })
    )],
    ["unexpected transfer field", (payload: SpreadsheetClipboardPayload) => (
      withClipboardCell(payload, {
        input: "source",
        spill: { kind: "anchor", width: 1, height: 1 },
      })
    )],
    ["malformed nested hyperlink", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cells: {
          "0,0": {
            input: "source",
            hyperlink: {
              kind: "range",
              sheetId: payload.clipboard.sourceSheetId,
              range: null,
            },
          },
        },
      },
    })],
    ["primitive runtime provenance", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cutSource: {
          runtimeIdentity: "forged",
          runtimeRevision: 0,
        },
      },
    })],
    ["fractional runtime revision", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cutSource: {
          runtimeIdentity: {},
          runtimeRevision: 1.5,
        },
      },
    })],
    ["malformed nested range store", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        conditionalFormats: [{
          id: "hostile",
          priority: 0,
          ranges: null,
          condition: { type: "formula", formula: "=TRUE" },
          format: {},
        }],
      },
    })],
    ["non-string conditional-format formula", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        conditionalFormats: [{
          id: "hostile-cf-formula",
          priority: 0,
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: { type: "formula", formula: 42 },
          format: { bold: true },
        }],
      },
    })],
    ["malformed conditional-format formula operand", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        conditionalFormats: [{
          id: "hostile-cf-operand",
          priority: 0,
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: {
            type: "cellValue",
            operator: "greaterThan",
            value: { kind: "formula", formula: 42 },
          },
          format: { bold: true },
        }],
      },
    })],
    ["malformed conditional-format icon thresholds", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        conditionalFormats: [{
          id: "hostile-cf-icon",
          priority: 0,
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: {
            type: "iconSet",
            iconSet: "3Arrows",
            thresholds: null,
          },
          format: {},
        }],
      },
    })],
    ["non-string data-validation custom formula", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        dataValidationRules: [{
          id: "hostile-dv-formula",
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: {
            kind: "customFormula",
            formula: 42,
            formulaAnchor: { row: 0, col: 0 },
          },
          invalidBehavior: "reject",
          allowBlank: true,
        }],
      },
    })],
    ["malformed data-validation formula operand", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        dataValidationRules: [{
          id: "hostile-dv-operand",
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: {
            kind: "number",
            mode: "decimal",
            operator: "greaterThan",
            operand: { kind: "formula", formula: 42 },
            formulaAnchor: { row: 0, col: 0 },
          },
          invalidBehavior: "reject",
          allowBlank: true,
        }],
      },
    })],
    ["malformed data-validation literal list", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        dataValidationRules: [{
          id: "hostile-dv-list",
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          condition: {
            kind: "list",
            source: { kind: "literal", values: ["valid", 42] },
          },
          invalidBehavior: "reject",
          allowBlank: true,
        }],
      },
    })],
    ["non-canonical border edge key", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        borderEdges: {
          "h:0:0:trailing": {
            end: {
              style: { color: "#123456", lineStyle: "solid", width: 1 },
              order: 0,
            },
          },
        },
      },
    })],
    ["malformed nested border style", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        borderEdges: {
          "h:0:0": {
            end: {
              style: { color: "#123456", lineStyle: "solid", width: "wide" },
              order: 0,
            },
          },
        },
      },
    })],
    ["out-of-footprint rule range", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        conditionalFormats: [{
          id: "hostile-cf-range",
          priority: 0,
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
          condition: { type: "formula", formula: "=TRUE" },
          format: { bold: true },
        }],
      },
    })],
    ["non-finite column width", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        columnWidths: { 0: Number.NaN },
      },
    })],
    ["malformed materialized temporal source", (payload: SpreadsheetClipboardPayload) => ({
      ...payload,
      clipboard: {
        ...payload.clipboard,
        cells: {
          "0,0": {
            input: "current-clipboard",
            materializedValue: {
              value: "current-clipboard",
              source: { kind: "temporal", temporalKind: "century" },
            },
          },
        },
      },
    })],
  ] as const)("runtime-rejects a %s without touching Session or Workbook state", (
    _label,
    createMalformed,
  ) => {
    const { engine, session, sheetId } = createSession();
    expect(engine.setCellInput(sheetId, 0, 0, "current-clipboard"))
      .toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    const validPayload = session.clipboard.getPayload()!;
    const malformed = createMalformed(validPayload) as unknown as SpreadsheetClipboardPayload;
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const stateBefore = session.getState();
    const clipboardBefore = session.clipboard.getPayload();
    const workbookListener = vi.fn();
    const sessionListener = vi.fn();
    const unsubscribeWorkbook = engine.subscribe(workbookListener);
    const unsubscribeSession = session.subscribe(sessionListener);

    expect(session.clipboard.pastePayload(malformed)).toMatchObject({
      ok: false,
      error: { code: "invalidMoveInput" },
    });

    unsubscribeWorkbook();
    unsubscribeSession();
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(session.getState()).toBe(stateBefore);
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(workbookListener).not.toHaveBeenCalled();
    expect(sessionListener).not.toHaveBeenCalled();
  });

  it("accepts and clones a valid exported rich clipboard payload", () => {
    const { engine, session, sheetId } = createSession();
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
        iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
      },
      hyperlink: {
        kind: "range",
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
      },
      note: { author: "Ada", text: "Review" },
      commentThread,
    }])).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    const payload = session.clipboard.getPayload()!;

    expect(isSpreadsheetClipboardPayload(payload)).toBe(true);
    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.clipboard.pastePayload(payload)).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)).toMatchObject({
      input: "source",
      format: {
        align: "center",
        bold: true,
        iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
      },
      hyperlink: { kind: "range", sheetId },
      note: { author: "Ada", text: "Review" },
      commentThread,
    });
  });

  it("completes an exact same-range cut without document or history churn", () => {
    const { engine, session, sheetId } = createSession();
    expect(engine.setCellInput(sheetId, 0, 0, "kept")).toEqual({ ok: true });
    expect(engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#123456", lineStyle: "solid", width: 1 },
    }])).toEqual({ ok: true });
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "text", operator: "contains", value: "kept" },
      format: { bgColor: "#abcdef" },
    })).toBe("cf-1");
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["kept"],
    })).toBe("dv-1");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const historyBefore = session.getState().undoStack;
    const listener = vi.fn();
    const unsubscribe = engine.subscribe(listener);

    expect(session.clipboard.paste()).toEqual({ ok: true, changed: false });

    unsubscribe();
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(session.getState().undoStack).toBe(historyBefore);
    expect(session.clipboard.getPayload()).toBeNull();
    expect(listener).not.toHaveBeenCalled();
  });

  it("finalizes history and clipboard state when a workbook subscriber throws", () => {
    const onListenerError = vi.fn();
    const engine = new SpreadsheetEngine({
      cols: 10,
      onListenerError,
      persistence: null,
      rows: 10,
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 2, col: 2 });
    const throwingListener = vi.fn(() => { throw new Error("listener failed"); });
    const laterListener = vi.fn();
    engine.subscribe(throwingListener);
    engine.subscribe(laterListener);

    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("source");
    expect(session.getState().undoStack).toHaveLength(1);
    expect(session.clipboard.getPayload()).toBeNull();
    expect(throwingListener).toHaveBeenCalledTimes(1);
    expect(laterListener).toHaveBeenCalledTimes(1);
    expect(onListenerError).toHaveBeenCalledTimes(1);

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("source");
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();
  });

  it("isolates session subscriber failures while finalizing cut history and clipboard state", () => {
    const onListenerError = vi.fn();
    const engine = new SpreadsheetEngine({
      cols: 10,
      persistence: null,
      rows: 10,
    });
    const session = new SpreadsheetSession(engine, { onListenerError });
    const sheetId = session.getState().activeSheetId;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 2, col: 2 });
    const throwingListener = vi.fn(() => {
      throw new Error("session listener failed");
    });
    const laterListener = vi.fn();
    session.subscribe(throwingListener);
    session.subscribe(laterListener);

    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("source");
    expect(session.getState().undoStack).toHaveLength(1);
    expect(session.getState().redoStack).toHaveLength(0);
    expect(session.clipboard.getPayload()).toBeNull();
    expect(session.getState().clipboardMode).toBeNull();
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(throwingListener).toHaveBeenCalled();
    expect(laterListener).toHaveBeenCalledTimes(throwingListener.mock.calls.length);
    expect(onListenerError).toHaveBeenCalledTimes(throwingListener.mock.calls.length);
    expect(onListenerError.mock.calls.every(
      ([error]) => error instanceof Error && error.message === "session listener failed",
    )).toBe(true);

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("source");
    expect(engine.getCellData(sheetId, 2, 2)).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(0);
    expect(session.getState().redoStack).toHaveLength(1);

    session.redo();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("source");
    expect(session.getState().undoStack).toHaveLength(1);
    expect(session.getState().redoStack).toHaveLength(0);
  });
});
