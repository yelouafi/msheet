import { cellKey } from "@msheet/core/cell-address";
import type {
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import type { SpreadsheetDocumentState } from "../../document-state";
import { preflightPivotPlacement } from "../placement";
import type {
  PivotGeneratedRegion,
  PivotTableResultState,
} from "../index";

const sheetId = "sheet-1";
const sourceId = "source-1";
const targetPivotTableId = "pivot-table-target";
const activePivotTableId = "pivot-table-active";
const proposedPivotTableId = "pivot-table-proposed";

function targetRegion(): PivotGeneratedRegion {
  return {
    sheetId,
    anchor: { row: 10, col: 0 },
    range: {
      start: { row: 10, col: 0 },
      end: { row: 11, col: 1 },
    },
    width: 2,
    height: 2,
  };
}

function createSheet(): Worksheet {
  return {
    id: sheetId,
    name: "Sheet1",
    cells: {
      [cellKey(10, 0)]: {
        input: "=SEQUENCE(2,2)",
        value: null,
        spill: { kind: "anchor", width: 2, height: 2 },
      },
    },
    borderEdges: {},
    merges: {
      [cellKey(10, 0)]: {
        start: { row: 10, col: 0 },
        end: { row: 10, col: 1 },
      },
    },
    columnWidths: {},
    rowHeights: {},
  };
}

function createTable(): SpreadsheetTable {
  return {
    id: "table-1",
    name: "Table1",
    sheetId,
    range: {
      start: { row: 10, col: 0 },
      end: { row: 11, col: 1 },
    },
    hasHeaders: true,
    columns: [
      { id: "table-1-column-1", name: "A", index: 0 },
      { id: "table-1-column-2", name: "B", index: 1 },
    ],
  };
}

function createDocument(): SpreadsheetDocumentState {
  const table = createTable();
  return {
    sheets: { [sheetId]: createSheet() },
    sheetOrder: [sheetId],
    namedRanges: {},
    tables: { [table.id]: table },
    pivotSources: {
      [sourceId]: {
        id: sourceId,
        kind: "range",
        revision: 1,
        sheetId,
        range: {
          start: { row: 10, col: 0 },
          end: { row: 11, col: 1 },
        },
        fieldIds: ["field-1", "field-2"],
      },
    },
    pivotTables: {},
    sheetObjects: {},
    config: { rows: 100, cols: 20 },
  };
}

function createResultState(
  pivotTableId: string,
  region: PivotGeneratedRegion,
): PivotTableResultState {
  return {
    pivotTableId,
    sourceRevision: 1,
    resultRevision: 1,
    sourceFields: null,
    result: null,
    semanticIndex: null,
    layout: null,
    region,
  };
}

describe("PivotTable placement preflight", () => {
  it("allows results to grow beyond the grid when their anchor is inside it", () => {
    const document = createDocument();
    document.sheets[sheetId]!.cells = {};
    document.sheets[sheetId]!.merges = {};
    document.tables = {};
    const source = document.pivotSources[sourceId]!;
    if (source.kind !== "range") throw new Error("Expected a range source");
    source.range = {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    };
    const region: PivotGeneratedRegion = {
      sheetId,
      anchor: { row: 99, col: 19 },
      range: {
        start: { row: 99, col: 19 },
        end: { row: 102, col: 21 },
      },
      width: 3,
      height: 4,
    };

    expect(preflightPivotPlacement({
      document,
      resultStates: new Map(),
      pivotTableId: undefined,
      sourceId,
      region,
    })).toBeNull();

    region.anchor = { row: 100, col: 19 };
    region.range.start = { ...region.anchor };
    expect(preflightPivotPlacement({
      document,
      resultStates: new Map(),
      pivotTableId: undefined,
      sourceId,
      region,
    })).toMatchObject({ code: "destinationOutOfBounds" });
  });

  it("reports overlapping blockers in deterministic precedence order", () => {
    const region = targetRegion();
    const document = createDocument();
    const resultStates = new Map([
      [
        activePivotTableId,
        createResultState(activePivotTableId, region),
      ],
    ]);
    const proposedRegions = [{
      pivotTableId: proposedPivotTableId,
      region,
    }];
    const preflight = (
      options: Parameters<typeof preflightPivotPlacement>[0]["options"] = {
        proposedRegions,
      },
    ) => preflightPivotPlacement({
      document,
      resultStates,
      pivotTableId: targetPivotTableId,
      sourceId,
      region,
      options,
    });

    expect(preflight()).toMatchObject({
      code: "collision",
      blockingRegion: { kind: "source", objectId: sourceId },
    });

    const source = document.pivotSources[sourceId]!;
    if (source.kind !== "range") {
      throw new Error("Expected a range-backed PivotTable source.");
    }
    source.range = {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    };
    expect(preflight()).toMatchObject({
      code: "collision",
      blockingRegion: { kind: "merge" },
    });

    document.sheets[sheetId]!.merges = {};
    expect(preflight()).toMatchObject({
      code: "collision",
      blockingRegion: { kind: "table", objectId: "table-1" },
    });

    document.tables = {};
    expect(preflight()).toMatchObject({
      code: "collision",
      blockingRegion: {
        kind: "pivotTable",
        objectId: activePivotTableId,
      },
    });

    expect(preflight({
      excludePivotTableIds: new Set([activePivotTableId]),
      proposedRegions,
    })).toMatchObject({
      code: "collision",
      blockingRegion: {
        kind: "pivotTable",
        objectId: proposedPivotTableId,
      },
    });

    expect(preflight({
      excludePivotTableIds: new Set([activePivotTableId]),
    })).toMatchObject({
      code: "collision",
      blockingRegion: { kind: "spill" },
    });

    document.sheets[sheetId]!.cells[cellKey(10, 0)] = {
      input: "Blocked",
      value: "Blocked",
    };
    expect(preflight({
      excludePivotTableIds: new Set([activePivotTableId]),
    })).toMatchObject({
      code: "collision",
      blockingRegion: { kind: "cell" },
    });

    document.sheets[sheetId]!.cells = {};
    expect(preflight({
      excludePivotTableIds: new Set([activePivotTableId]),
    })).toBeNull();
  });
});
