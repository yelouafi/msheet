import { describe, expect, it } from "vitest";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import type { CellCommentThread } from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

const THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T00:00:00.000Z",
    text: "Autofill copy",
  }],
};

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 4 });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

describe("selection autofill cell-transfer contract", () => {
  it("copies the complete source bundle through the Workbook transfer write", () => {
    const { engine, session, sheetId } = createHarness();
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "label",
      format: { bold: true, locked: false, hiddenFormula: true },
      hyperlink: { kind: "external", target: "https://example.test/source" },
      note: { author: "Ada", text: "Source note" },
      commentThread: THREAD,
    }])).toEqual({ ok: true });
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#ef4444", width: 2, lineStyle: "solid" },
    }, {
      key: createBorderEdgeKey("vertical", 1, 1),
      owner: "start",
      style: { color: "#2563eb", width: 1, lineStyle: "dashed" },
    }]);
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "formula", formula: '=A1="label"' },
      format: { bold: true },
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=FALSE" },
      format: { italic: true },
    });
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 1,
      col: 0,
      input: "destination",
      note: { author: "Destination", text: "Replace me" },
    }])).toEqual({ ok: true });

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.selection.autofillTo({ row: 1, col: 0 });

    const source = engine.getCellData(sheetId, 0, 0)!;
    const target = engine.getCellData(sheetId, 1, 0)!;
    expect(target).toMatchObject({
      input: "label",
      format: { bold: true, locked: false, hiddenFormula: true },
      hyperlink: { kind: "external", target: "https://example.test/source" },
      note: { author: "Ada", text: "Source note" },
      commentThread: THREAD,
    });
    expect(target.format).not.toBe(source.format);
    expect(target.hyperlink).not.toBe(source.hyperlink);
    expect(target.note).not.toBe(source.note);
    expect(target.commentThread).not.toBe(source.commentThread);
    expect(target.commentThread?.persons[0]).not.toBe(source.commentThread?.persons[0]);
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "top"))
      .toMatchObject({ color: "#ef4444", width: 2, lineStyle: "solid" });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "right"))
      .toBeUndefined();
    expect(engine.getState().sheets[sheetId]!.conditionalFormats
      ?.filter((rule) => rule.ranges.some((range) => range.start.row === 1)))
      .toMatchObject([{
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: "formula", formula: '=A2="label"' },
        format: { bold: true },
      }]);
  });

  it("keeps destination annotations for generated series writes", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#16a34a", width: 2, lineStyle: "solid" },
    }]);
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=A1>0" },
      format: { bgColor: "#dcfce7" },
    });
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 2,
      col: 0,
      input: "destination",
      hyperlink: { kind: "external", target: "https://example.test/destination" },
      note: { author: "Destination", text: "Keep me" },
      commentThread: THREAD,
    }])).toEqual({ ok: true });

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.selection.autofillTo({ row: 2, col: 0 });

    expect(engine.getCellData(sheetId, 2, 0)).toMatchObject({
      input: "3",
      hyperlink: { kind: "external", target: "https://example.test/destination" },
      note: { author: "Destination", text: "Keep me" },
      commentThread: THREAD,
    });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 2, 0, "top"))
      .toMatchObject({ color: "#16a34a", width: 2, lineStyle: "solid" });
    expect(engine.getState().sheets[sheetId]!.conditionalFormats
      ?.find((rule) => rule.ranges.some((range) => range.start.row === 2))?.condition)
      .toEqual({ type: "formula", formula: "=A3>0" });
  });
});
