import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotSourceCacheState,
  isPivotSourceCacheCurrent,
} from "../cache";
import {
  createPivotRangeSource,
  type PivotRangeSource,
  type ResolvedPivotSource,
} from "../source";

function resolvedSource(): ResolvedPivotSource & { source: PivotRangeSource } {
  const source = createPivotRangeSource({
    id: "shared-source",
    sheetId: "sheet-1",
    range: {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    },
  });
  return {
    source,
    sheetId: source.sheetId,
    fields: [{
      id: source.fieldIds[0]!,
      name: "Region",
      kind: "text",
      sourceColumn: 0,
    }],
    records: [{ [source.fieldIds[0]!]: "North" }],
    sourceRows: [1],
    headerRow: 0,
    dataRange: {
      start: { row: 1, col: 0 },
      end: { row: 2, col: 1 },
    },
  };
}

describe("PivotSource runtime cache", () => {
  it("clones one immutable raw source revision", () => {
    const resolved = resolvedSource();
    const cache = createPivotSourceCacheState(resolved);

    resolved.fields[0]!.name = "Mutated";
    (resolved.records[0] as Record<string, CellValue | undefined>)[
      resolved.source.fieldIds[0]!
    ] = "South";
    resolved.source.range.end.row = 9;

    expect(cache).toMatchObject({
      sourceId: "shared-source",
      sourceRevision: 1,
      resolvedSource: {
        fields: [{ name: "Region" }],
        records: [{ "shared-source:field:1": "North" }],
        source: { range: { end: { row: 2, col: 1 } } },
      },
      sourceSnapshot: {
        fields: [{ name: "Region" }],
        records: [{ "shared-source:field:1": "North" }],
      },
    });
  });

  it("tracks source binding and revision independently of refresh policy", () => {
    const resolved = resolvedSource();
    const cache = createPivotSourceCacheState(resolved);

    expect(isPivotSourceCacheCurrent(cache, {
      ...resolved.source,
      refreshPolicy: "onSourceChange",
    })).toBe(true);
    expect(isPivotSourceCacheCurrent(cache, {
      ...resolved.source,
      revision: 2,
    })).toBe(false);
    expect(isPivotSourceCacheCurrent(cache, {
      ...resolved.source,
      range: {
        ...resolved.source.range,
        end: { row: 3, col: 1 },
      },
    })).toBe(false);
  });
});
