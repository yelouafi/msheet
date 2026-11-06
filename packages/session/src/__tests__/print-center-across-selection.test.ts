import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPrintReadModel} from "../workbook-print-read-model";
import {createWorkbookPrintSettingsCommand} from "../workbook-print-settings";

const lookup = vi.hoisted(() => ({visits: 0}));
vi.mock("../print-center-across-index", async importOriginal => {
  const original = await importOriginal<typeof import("../print-center-across-index")>();
  return {createPrintCenterAcrossIndex: (coordinates: Iterable<{row: number; col: number}>) =>
    original.createPrintCenterAcrossIndex(coordinates, () => {lookup.visits++;})};
});

const sheetId = "sheet-1";
it("publishes effective centre-across facts for formatted blanks inside and on both sides of the area", async () => {
  const session = createWorkbookSession({rows: 2, cols: 12}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "left owner"}, {row: 1, col: 6, input: "right owner"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [0, 1].flatMap(row =>
      Array.from({length: 9}, (_, col) => ({row, col, format: {align: "centerAcrossSelection" as const}})))})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 3}, end: {row: 1, col: 4}}],
    }}))).status).toBe("committed");
    const captured = session.snapshot(), sheet = getWorkbookPrintReadModel(captured).sheets[0];
    expect(sheet.cells.map(cell => [cell.row, cell.col, cell.text, cell.centerAcrossSelection, cell.hasContent])).toEqual([
      [0, 3, "", true, false], [0, 4, "", true, false], [1, 3, "", true, false], [1, 4, "", true, false],
    ]);
    expect(sheet.contextCells.map(cell => [cell.row, cell.col, cell.centerAcrossSelection])).toEqual([
      [0, 0, true], [0, 1, true], [0, 2, true], [0, 5, true], [0, 6, true], [0, 7, true], [0, 8, true],
      [1, 5, true], [1, 6, true], [1, 7, true], [1, 8, true],
    ]);
    expect(() => getWorkbookPrintReadModel(captured, {maxContextCells: 10})).toThrow("Print preview exceeds 10 context cells. Choose a smaller print area.");
    expect(session.snapshot()).toBe(captured);
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}], condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"},
    }})).status).toBe("committed");
    const changed = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(changed.contextCells.map(cell => [cell.row, cell.col, cell.centerAcrossSelection ?? false])).toEqual([
      [0, 0, false], [0, 5, true], [0, 6, true], [0, 7, true], [0, 8, true],
      [1, 5, true], [1, 6, true], [1, 7, true], [1, 8, true],
    ]);
    expect(getWorkbookPrintReadModel(captured).sheets[0]).toEqual(sheet);
  } finally {session.dispose();}
});

it("keeps only 256 right context cells for an ownerless row and requires a centre-across boundary", async () => {
  const session = createWorkbookSession({rows: 2, cols: 520}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      ...Array.from({length: 520}, (_, col) => ({row: 0, col, format: {align: "centerAcrossSelection" as const}})),
      ...[258, 260].map(col => ({row: 1, col, format: {align: "centerAcrossSelection" as const}})),
    ]})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 257}, end: {row: 1, col: 257}}],
    }}))).status).toBe("committed");
    const sheet = getWorkbookPrintReadModel(session.snapshot(), {maxContextCells: 256}).sheets[0];
    expect(sheet.cells.map(cell => [cell.row, cell.col])).toEqual([[0, 257]]);
    expect(sheet.contextCells).toHaveLength(256);
    // No left owner: retain only 256 right context columns. Row 1's last
    // visible area cell is not centre-across, so its right walk never starts.
    expect(sheet.contextCells[0]).toMatchObject({row: 0, col: 258, centerAcrossSelection: true});
    expect(sheet.contextCells[255]).toMatchObject({row: 0, col: 513, centerAcrossSelection: true});
    expect(() => getWorkbookPrintReadModel(session.snapshot(), {maxContextCells: 255})).toThrow("Print preview exceeds 255 context cells. Choose a smaller print area.");
  } finally {session.dispose();}
});

it("carries B:F from the preceding A:F owner past content G into area H:I", async () => {
  const session = createWorkbookSession({rows: 1, cols: 9}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "owner"}, {row: 0, col: 6, input: "right text"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: Array.from({length: 6}, (_, col) =>
      ({row: 0, col, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 7}, end: {row: 0, col: 8}}],
    }}))).status).toBe("committed");
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.cells).toEqual([]);
    expect(sheet.contextCells.map(cell => [cell.col, cell.text, cell.centerAcrossSelection ?? false])).toEqual([
      [0, "owner", true], [1, "", true], [2, "", true], [3, "", true], [4, "", true], [5, "", true], [6, "right text", false],
    ]);
  } finally {session.dispose();}
});

it("left owner context stops at an effective gap or content instead of retaining disconnected formatting", async () => {
  const session = createWorkbookSession({rows: 2, cols: 9}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "owner"}, {row: 1, col: 0, input: "owner"}, {row: 1, col: 3, input: "stop"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [0, 1].flatMap(row =>
      Array.from({length: 7}, (_, col) => ({row, col, format: {align: "centerAcrossSelection" as const}})))})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 3, format: {align: "left"}}, {row: 1, col: 3, format: {align: "left"}},
    ]})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 7}, end: {row: 1, col: 8}}],
    }}))).status).toBe("committed");
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.cells).toEqual([]);
    expect(sheet.contextCells.map(cell => [cell.row, cell.col])).toEqual([[0, 0], [0, 1], [0, 2], [1, 0], [1, 1], [1, 2], [1, 3]]);
  } finally {session.dispose();}
});

it("bounds follower lookup for 100 singleton areas independently of 50,000 unrelated formatted rows", async () => {
  const session = createWorkbookSession({rows: 50_001, cols: 1200}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: Array.from({length: 50_000}, (_, i) =>
      ({row: i + 1, col: 1000, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: Array.from({length: 100}, (_, i) => ({start: {row: 0, col: i * 2}, end: {row: 0, col: i * 2}})),
    }}))).status).toBe("committed");
    lookup.visits = 0;
    const read = getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1, maxContextCells: 1});
    expect(read.sheets).toHaveLength(1);
    expect(read.sheets[0].cells).toEqual([]);
    expect(read.sheets[0].contextCells).toEqual([]);
    // Count actual row/column index inspections, including binary searches.
    expect(lookup.visits).toBeGreaterThan(0);
    expect(lookup.visits).toBeLessThanOrEqual(3600);
  } finally {session.dispose();}
});

it("bounds the left follower walk independently of distant formatting on the same row", async () => {
  const session = createWorkbookSession({rows: 1, cols: 16_384}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "owner"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      ...Array.from({length: 6}, (_, col) => ({row: 0, col, format: {align: "centerAcrossSelection" as const}})),
      ...Array.from({length: 10_000}, (_, i) => ({row: 0, col: i + 1000, format: {align: "centerAcrossSelection" as const}})),
    ]})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 7}, end: {row: 0, col: 8}}],
    }}))).status).toBe("committed");
    lookup.visits = 0;
    const read = getWorkbookPrintReadModel(session.snapshot(), {maxCells: 1, maxContextCells: 6});
    expect(read.sheets).toHaveLength(1);
    expect(read.sheets[0].cells).toEqual([]);
    expect(read.sheets[0].contextCells.map(cell => cell.col)).toEqual([0, 1, 2, 3, 4, 5]);
    expect(lookup.visits).toBeGreaterThan(0);
    expect(lookup.visits).toBeLessThanOrEqual(120);
  } finally {session.dispose();}
});

it("right boundary context stops at a gap and does not start after a CF alignment override", async () => {
  const session = createWorkbookSession({rows: 2, cols: 6}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [0, 1].flatMap(row =>
      [1, 2, 4].map(col => ({row, col, format: {align: "centerAcrossSelection" as const}})))})).status).toBe("committed");
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"},
    }})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
      printArea: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}],
    }}))).status).toBe("committed");
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.cells.map(cell => [cell.row, cell.col, cell.centerAcrossSelection ?? false])).toEqual([[0, 1, true], [1, 1, false]]);
    expect(sheet.contextCells.map(cell => [cell.row, cell.col, cell.centerAcrossSelection])).toEqual([[0, 2, true]]);
  } finally {session.dispose();}
});
