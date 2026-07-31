import { sheetCellKey } from "@msheet/core/cell-address";
import { describe, expect, it } from "vitest";
import { preflightPivotDependencyCycle } from "../dependency-cycle";
import type {
  PivotGeneratedRegion,
  PivotTableResultState,
  ResolvedPivotSource,
} from "../index";

const sheetId = "sheet-1";
const sourceId = "source-1";
const pivotTableId = "pivot-table-1";

function generatedRegion(): PivotGeneratedRegion {
  return {
    sheetId,
    anchor: { row: 0, col: 1 },
    range: {
      start: { row: 0, col: 1 },
      end: { row: 0, col: 1 },
    },
    width: 1,
    height: 1,
  };
}

function resolvedSource(): ResolvedPivotSource {
  return {
    source: {
      id: sourceId,
      kind: "range",
      revision: 1,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      fieldIds: ["field-1"],
    },
    sheetId,
    fields: [{
      id: "field-1",
      kind: "number",
      name: "Value",
      sourceColumn: 0,
    }],
    records: [],
    sourceRows: [0],
    headerRow: null,
    dataRange: {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    },
  };
}

function resultState(region: PivotGeneratedRegion): PivotTableResultState {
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

describe("PivotTable dependency-cycle preflight", () => {
  it("excludes only the selected active region, not proposed regions", () => {
    const region = generatedRegion();
    const input = {
      resolvedSource: resolvedSource(),
      regions: [],
      context: { sourceId },
      resultStates: new Map([[pivotTableId, resultState(region)]]),
      formulaGraph: new Map([
        [
          sheetCellKey(sheetId, 0, 0),
          new Set([sheetCellKey(sheetId, 0, 1)]),
        ],
      ]),
    };

    expect(preflightPivotDependencyCycle(input)).toMatchObject({
      code: "dependencyCycle",
      sourceId,
    });
    expect(preflightPivotDependencyCycle({
      ...input,
      options: {
        excludeActivePivotTableIds: new Set([pivotTableId]),
      },
    })).toBeNull();
    expect(preflightPivotDependencyCycle({
      ...input,
      regions: [region],
      options: {
        excludeActivePivotTableIds: new Set([pivotTableId]),
      },
    })).toMatchObject({
      code: "dependencyCycle",
      sourceId,
    });
  });
});
