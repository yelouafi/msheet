import type { CellRange } from "@msheet/core/types";
import {
  SpreadsheetEngine,
  type DocumentSnapshot,
  type WorkbookDocument,
  type WorkbookRangeMoveBundleResult,
} from "@msheet/workbook";
import { expect } from "vitest";
import { SpreadsheetSession } from "../../SpreadsheetSession";

export type CutPasteMoveScope = "same-sheet" | "cross-sheet";

export const CUT_PASTE_MOVE_SCOPES = ["same-sheet", "cross-sheet"] as const;

export const CUT_SOURCE_RANGE: CellRange = {
  start: { row: 0, col: 0 },
  end: { row: 1, col: 1 },
};

export const CUT_TARGET_RANGE: CellRange = {
  start: { row: 3, col: 3 },
  end: { row: 4, col: 4 },
};

export interface CutPasteReferenceHarness {
  baselineDocument: DocumentSnapshot;
  engine: SpreadsheetEngine;
  move(): WorkbookRangeMoveBundleResult;
  session: SpreadsheetSession;
  sourceSheetId: string;
  targetSheetId: string;
}

export function createCutPasteReferenceHarness(
  scope: CutPasteMoveScope,
  setup?: (harness: {
    engine: SpreadsheetEngine;
    sourceSheetId: string;
    targetSheetId: string;
  }) => WorkbookDocument | void,
): CutPasteReferenceHarness {
  let engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
  const targetSheetId = scope === "same-sheet"
    ? sourceSheetId
    : engine.addSheet();
  if (scope === "cross-sheet") {
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
  }
  seedSourceBlock(engine, sourceSheetId);
  const setupDocument = setup?.({ engine, sourceSheetId, targetSheetId });
  if (setupDocument) {
    engine = SpreadsheetEngine.fromDocument(setupDocument, {
      cols: 12,
      persistence: null,
      rows: 12,
    });
  }
  const session = new SpreadsheetSession(engine);
  const baselineDocument = engine.createDocumentSnapshot();

  return {
    baselineDocument,
    engine,
    session,
    sourceSheetId,
    targetSheetId,
    move: () => {
      session.sheets.setActiveSheet(sourceSheetId);
      session.selection.setRange(CUT_SOURCE_RANGE.start, CUT_SOURCE_RANGE.end);
      session.clipboard.cut();
      expect(session.clipboard.getPayload()?.clipboardMode).toBe("cut");
      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(CUT_TARGET_RANGE.start);
      return session.clipboard.paste();
    },
  };
}

export function expectMovedOwner<T>(
  _harness: CutPasteReferenceHarness,
  result: WorkbookRangeMoveBundleResult,
  readOwner: () => T,
  expectedOwner: T,
): void {
  expect(result).toEqual({ ok: true });
  expect(readOwner()).toEqual(expectedOwner);
}

export function expectedMovedReference(scope: CutPasteMoveScope, reference: string): string {
  return scope === "same-sheet"
    ? reference
    : `Report!${reference}`;
}

function seedSourceBlock(engine: SpreadsheetEngine, sheetId: string): void {
  expect(engine.setCellInput(sheetId, 0, 0, "10")).toEqual({ ok: true });
  expect(engine.setCellInput(sheetId, 0, 1, "20")).toEqual({ ok: true });
  expect(engine.setCellInput(sheetId, 1, 0, "30")).toEqual({ ok: true });
  expect(engine.setCellInput(sheetId, 1, 1, "40")).toEqual({ ok: true });
}
