import { describe, expect, it } from "vitest";
import type { SpreadsheetDocumentState } from "../../document-state";
import { createPivotRangeSource } from "../source";
import { normalizePivotDefinition } from "../definition";
import {
  getDirtyAutomaticPivotRefreshSourceIds,
  getRefreshOrderedPivotTables,
  preparePivotRefreshSourcePlan,
} from "../refresh-planner";
import { createPivotTableSourceSnapshot } from "../source-snapshot";
import type { PivotTableResultState, SpreadsheetPivotTable } from "../report";
import type { ResolvedPivotSource } from "../source";

function pivotTable(
  id: string,
  sourceId: string,
  sheetId: string,
  row: number,
  col: number,
): SpreadsheetPivotTable {
  return {
    id,
    name: id,
    sourceId,
    sheetId,
    anchor: { row, col },
    definition: normalizePivotDefinition({
      rowFieldIds: [],
      columnFieldIds: [],
      filters: [],
      measures: [],
    }),
    resultRevision: 1,
  };
}

function documentState(): SpreadsheetDocumentState {
  const source = createPivotRangeSource({
    id: "source-1",
    sheetId: "sheet-a",
    range: {
      start: { row: 0, col: 0 },
      end: { row: 4, col: 2 },
    },
    refreshPolicy: "onSourceChange",
  });
  return {
    sheets: {},
    sheetOrder: ["sheet-b", "sheet-a"],
    namedRanges: {},
    tables: {},
    pivotSources: { [source.id]: source },
    pivotTables: {
      last: pivotTable("last", source.id, "sheet-a", 5, 1),
      first: pivotTable("first", source.id, "sheet-b", 8, 2),
      second: pivotTable("second", source.id, "sheet-b", 8, 4),
    },
    sheetObjects: {},
    config: { rows: 20, cols: 10 },
  };
}

function resolvedSource(
  document: SpreadsheetDocumentState,
  value = "North",
): ResolvedPivotSource {
  const source = document.pivotSources["source-1"]!;
  return {
    source,
    sheetId: "sheet-a",
    fields: [{
      id: `${source.id}:field:1`,
      name: "Region",
      kind: "text",
      sourceColumn: 0,
    }],
    records: [{ [`${source.id}:field:1`]: value }],
    sourceRows: [1],
    headerRow: 0,
    dataRange: {
      start: { row: 1, col: 0 },
      end: { row: 1, col: 0 },
    },
  };
}

describe("Pivot refresh planner", () => {
  it("orders reports deterministically by sheet and anchor", () => {
    expect(getRefreshOrderedPivotTables(documentState()).map(({ id }) => id))
      .toEqual(["first", "second", "last"]);
  });

  it("selects automatic range sources from semantic dirtiness", () => {
    const document = documentState();
    expect(getDirtyAutomaticPivotRefreshSourceIds(document, {
      ranges: [{
        sheetId: "sheet-a",
        range: {
          start: { row: 3, col: 1 },
          end: { row: 3, col: 1 },
        },
      }],
    })).toEqual(new Set(["source-1"]));
    expect(getDirtyAutomaticPivotRefreshSourceIds(document, {
      cellKeys: new Set(["sheet-a!10,10"]),
    })).toEqual(new Set());
  });

  it("skips unchanged snapshots and plans changed sources atomically", () => {
    const document = documentState();
    const current = resolvedSource(document);
    const sourceSnapshots = new Map([
      ["first", createPivotTableSourceSnapshot(current)],
      ["second", createPivotTableSourceSnapshot(current)],
      ["last", createPivotTableSourceSnapshot(current)],
    ]);
    const resultStates = new Map<string, PivotTableResultState>(
      Object.values(document.pivotTables).map((table) => [table.id, {
        pivotTableId: table.id,
        sourceRevision: document.pivotSources[table.sourceId]!.revision,
        resultRevision: table.resultRevision,
        sourceFields: null,
        result: null,
        semanticIndex: null,
        layout: null,
        region: null,
      }]),
    );
    const unchanged = preparePivotRefreshSourcePlan({
      document,
      resultStates,
      sourceSnapshots,
      resolveSource: (source) => ({ ...current, source }),
    }, new Set(["source-1"]), true);
    expect(unchanged.ok && unchanged.plan.nextSources.size).toBe(0);

    const changed = preparePivotRefreshSourcePlan({
      document,
      resultStates,
      sourceSnapshots,
      resolveSource: (source) => ({
        ...resolvedSource(document, "South"),
        source,
      }),
    }, new Set(["source-1"]), true);
    expect(changed.ok).toBe(true);
    if (!changed.ok) return;
    expect(changed.plan.nextSources.get("source-1")?.revision).toBe(2);
    expect(changed.plan.pivotTables.map(({ id }) => id))
      .toEqual(["first", "second", "last"]);
  });
});
