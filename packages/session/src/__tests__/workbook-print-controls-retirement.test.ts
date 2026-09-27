import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Print contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Print contracts must use the current session");});
import type {CellCoord} from "@msheet/core/types";
import {createWorkbookSession, createWorkbookPrintSettingsCommand, getWorkbookPrintSettings,
  getWorkbookPrintReadModel, getWorkbookPageLayoutReadModel, getWorkbookPrintControlsReadModel,
  type WorkbookPrintSettingsIntent, type WorkbookSession} from "../runtime";

describe("current print control retirement contracts", () => {
  let session: WorkbookSession;
  const sheetId = "sheet-1";
  const select = (start: CellCoord, end: CellCoord) => session.select(sheetId, {activeCell: start, ranges: [{start, end}]});
  const readModel = () => getWorkbookPrintReadModel(session.snapshot());
  const controls = () => getWorkbookPrintControlsReadModel(session.snapshot());
  const settings = () => getWorkbookPrintSettings(session.snapshot());
  const run = async (intent: WorkbookPrintSettingsIntent) => {
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    const outcome = await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), intent));
    expect(outcome.status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    return outcome.status === "committed";
  };
  beforeEach(async () => {
    session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Heading"}, {row: 3, col: 2, input: "25"},
    ]})).status).toBe("committed");
    await session.clearHistory();
  });
  afterEach(() => session.dispose());

  it("builds semantic read models for selection, active-sheet, and workbook scopes", async () => {
    select({ row: 2, col: 1 }, { row: 4, col: 3 });
    session.setPrintScope("selection");
    expect(readModel()).toMatchObject({
      scope: "selection",
      sheets: [{
        sheetId,
        regions: [{ topLeft: { row: 2, col: 1 }, bottomRight: { row: 4, col: 3 } }],
        cells: [{ row: 3, col: 2, text: "25", textAlign: "right" }],
      }],
    });
    expect(getWorkbookPageLayoutReadModel(session.snapshot())).toMatchObject({
      sheetId,
      regions: [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 3, col: 2 } }],
    });

    session.setPrintScope("active-sheet");
    expect(readModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);

    await session.createSheet("Second");
    const secondSheetId = session.snapshot().activeSheetId;
    expect((await session.execute({kind: "cells.write", sheetId: secondSheetId, writes: [{row: 1, col: 1, input: "Second"}]})).status).toBe("committed");
    session.setPrintScope("workbook");
    expect(readModel().sheets.map((sheet) => sheet.sheetId)).toEqual([
      sheetId,
      secondSheetId,
    ]);
    expect(getWorkbookPageLayoutReadModel(session.snapshot())?.sheetId).toBe(secondSheetId);
  });

  it("keeps hyperlink display semantics in print cells without activation metadata", async () => {
    expect((await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0,
      hyperlink: {kind: "external", target: "https://example.com"}}]})).status).toBe("committed");
    const cell = readModel().sheets[0]?.cells.find(
      (candidate) => candidate.row === 0 && candidate.col === 0,
    );
    expect(cell).toMatchObject({ text: "Heading", hyperlink: true });
    expect(cell).not.toHaveProperty("target");
  });

  it("updates durable settings through one undoable session command", async () => {
    expect(await run({
      kind: "setActiveSheetPrintSettings",
      settings: {
        orientation: "landscape",
        scaling: { kind: "fit-page" },
        printHeadings: true,
      },
    })).toBe(true);
    expect(settings()).toMatchObject({
      orientation: "landscape",
      scaling: { kind: "fit-page" },
      printHeadings: true,
    });
    await session.undo();
    expect(settings()).toMatchObject({
      orientation: "portrait",
      scaling: { kind: "actual" },
      printHeadings: false,
    });
  });

  it("sets, applies, clears, and restores a durable print area", async () => {
    select({ row: 1, col: 1 }, { row: 4, col: 3 });
    expect(await run({ kind: "setPrintAreaFromSelection" })).toBe(true);
    expect(readModel().activeSheetPrintArea).toMatchObject({
      rangeText: "B2:D5",
      clear: { enabled: true },
    });
    expect(readModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 3 },
    }]);
    expect(readModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);

    select({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.setPrintScope("selection");
    expect(readModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    }]);

    session.setPrintScope("active-sheet");
    expect(await run({ kind: "clearPrintArea" })).toBe(true);
    expect(readModel().activeSheetPrintArea.rangeText).toBe("");
    expect(readModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);
    await session.undo();
    expect(settings()?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 4, col: 3 } },
    ]);
  });

  it("inserts, moves, removes, clears, and restores manual page breaks", async () => {
    select({ row: 4, col: 3 }, { row: 4, col: 3 });
    expect(controls().activeSheetPageBreaks).toMatchObject({
      insertRowAtActiveCell: {
        enabled: true,
        command: { kind: "addManualPageBreak", axis: "row", index: 4 },
      },
      insertColumnAtActiveCell: {
        enabled: true,
        command: { kind: "addManualPageBreak", axis: "column", index: 3 },
      },
      clearAll: { enabled: false },
    });

    expect(await run({
      kind: "addManualPageBreak",
      axis: "row",
      index: 4,
    })).toBe(true);
    expect(await run({
      kind: "addManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(settings()).toMatchObject({
      manualRowBreaks: [4],
      manualColumnBreaks: [3],
    });
    expect(controls().activeSheetPageBreaks).toMatchObject({
      rowBreaks: [{ label: "5", index: 4 }],
      columnBreaks: [{ label: "D", index: 3 }],
      clearAll: { enabled: true },
    });

    expect(await run({
      kind: "moveManualPageBreak",
      axis: "row",
      fromIndex: 4,
      toIndex: 6,
    })).toBe(true);
    expect(await run({
      kind: "removeManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(await run({
      kind: "addManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(await run({ kind: "clearManualPageBreaks" })).toBe(true);
    expect(settings()?.manualRowBreaks).toBeUndefined();
    expect(settings()?.manualColumnBreaks).toBeUndefined();
    await session.undo();
    expect(settings()).toMatchObject({
      manualRowBreaks: [6],
      manualColumnBreaks: [3],
    });
    const beforeRejected = session.snapshot();
    for (const [axis, index] of [["row", 0], ["column", 12]] as const) {
      expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "addManualPageBreak", axis, index}))).status).toBe("rejected");
      expect(session.snapshot()).toBe(beforeRejected);
    }
  });

  it("sets, applies, clears, and restores repeating title rows and columns", async () => {
    select({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(await run({ kind: "setRepeatTitleRowsFromSelection" })).toBe(true);
    expect(await run({ kind: "setRepeatTitleColumnsFromSelection" })).toBe(true);
    expect(controls().activeSheetRepeatTitles).toMatchObject({
      rows: { range: { start: 0, end: 1 }, rangeText: "1:2", clear: { enabled: true } },
      columns: { range: { start: 0, end: 1 }, rangeText: "A:B", clear: { enabled: true } },
      clearAll: { enabled: true },
    });

    expect(await run({kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }],
    }})).toBe(true);
    expect(readModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 0, col: 0, text: "Heading" }),
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);

    expect(await run({ kind: "clearRepeatTitles" })).toBe(true);
    expect(controls().activeSheetRepeatTitles).toMatchObject({
      rows: { rangeText: "", clear: { enabled: false } },
      columns: { rangeText: "", clear: { enabled: false } },
      clearAll: { enabled: false },
    });
    expect(readModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);
    await session.undo();
    expect(settings()).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 1 },
    });
  });

  it("sets, clears, and restores header and footer fields", async () => {
    expect(controls().activeSheetHeaderFooter).toMatchObject({
      header: { left: { clear: { enabled: false } } },
      footer: { center: { clear: { enabled: false } } },
      clearAll: { enabled: false },
    });
    expect(await run({
      kind: "setHeaderFooterField",
      location: "header",
      alignment: "left",
      field: { kind: "text", text: "Quarterly report" },
    })).toBe(true);
    expect(await run({
      kind: "setHeaderFooterField",
      location: "footer",
      alignment: "center",
      field: { kind: "page-number" },
    })).toBe(true);
    expect(controls().activeSheetHeaderFooter).toMatchObject({
      header: {
        left: {
          field: { kind: "text", text: "Quarterly report" },
          clear: { enabled: true },
        },
      },
      footer: {
        center: { field: { kind: "page-number" }, clear: { enabled: true } },
      },
      clearAll: { enabled: true },
    });
    expect(settings()?.headerFooter).toEqual({
      header: { left: { kind: "text", text: "Quarterly report" } },
      footer: { center: { kind: "page-number" } },
    });

    expect(await run({
      kind: "clearHeaderFooterField",
      location: "header",
      alignment: "left",
    })).toBe(true);
    expect(settings()?.headerFooter).toEqual({
      footer: { center: { kind: "page-number" } },
    });
    expect(await run({ kind: "clearHeaderFooter" })).toBe(true);
    expect(settings()?.headerFooter).toBeUndefined();
    await session.undo();
    expect(settings()?.headerFooter).toEqual({
      footer: { center: { kind: "page-number" } },
    });
  });

});
