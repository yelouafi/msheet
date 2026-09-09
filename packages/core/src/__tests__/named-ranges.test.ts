import { describe, expect, it } from "vitest";
import type { NamedRange, Worksheet } from "../types";
import {
  cloneNamedRanges,
  createNamedRange,
  findNamedRangeForBounds,
  getNamedRangeStorageKey,
  getVisibleNamedRanges,
  getNamedRangeDependencyKeys,
  isValidNamedRangeName,
  normalizeNamedRangeBounds,
  normalizeNamedRangeKey,
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "../named-ranges";

describe("named ranges", () => {
  it("resolves explicit name identities without worksheet fallback", () => {
    const global: NamedRange = {name: "Data", sheetId: "s", start: {row: 0, col: 0}, end: {row: 0, col: 0}};
    const scope = {kind: "worksheet" as const, sheetId: "s"}, local = {...global, scope};
    const names = {DATA: global, [getNamedRangeStorageKey("Data", scope)]: local};
    expect(resolveNamedRange(names, "Data", "s")).toBe(local);
    expect(resolveNamedRange(names, "Data", "s", {kind: "workbook"})).toBe(global);
    expect(resolveNamedRange(names, "Data", "other", scope)).toBe(local);
    expect(resolveNamedRange(names, "Data", "s", {kind: "worksheet", sheetId: "missing"})).toBeUndefined();
  });
  it("normalizes lookup keys", () => {
    expect(normalizeNamedRangeKey("  Revenue.Q1 ")).toBe("REVENUE.Q1");
  });

  it("validates spreadsheet-safe names", () => {
    expect(isValidNamedRangeName("Revenue_2026")).toBe(true);
    expect(isValidNamedRangeName("_local.name")).toBe(true);
    expect(isValidNamedRangeName("Équipe")).toBe(true);
    expect(isValidNamedRangeName("\\Budget")).toBe(true);
    expect(isValidNamedRangeName("Budget\\Plan")).toBe(false);
    expect(isValidNamedRangeName("A1")).toBe(false);
    expect(isValidNamedRangeName("$B$2")).toBe(false);
    expect(isValidNamedRangeName("XFD1048576")).toBe(false);
    expect(isValidNamedRangeName("Global1")).toBe(true);
    expect(isValidNamedRangeName("XFE1")).toBe(true);
    expect(isValidNamedRangeName("XFD1048577")).toBe(true);
    expect(isValidNamedRangeName("TRUE")).toBe(false);
    expect(isValidNamedRangeName("FALSE")).toBe(false);
    expect(isValidNamedRangeName("R1C1")).toBe(false);
    expect(isValidNamedRangeName("R[-1]C[2]")).toBe(false);
    expect(isValidNamedRangeName("RC")).toBe(false);
    expect(isValidNamedRangeName("R1C")).toBe(false);
    expect(isValidNamedRangeName("RC1")).toBe(false);
    expect(isValidNamedRangeName("R[-1]C")).toBe(false);
    expect(isValidNamedRangeName("RC[2]")).toBe(false);
    expect(isValidNamedRangeName("R")).toBe(false);
    expect(isValidNamedRangeName("1Revenue")).toBe(false);
    expect(isValidNamedRangeName("")).toBe(false);
  });

  it("stores worksheet names separately and resolves local names before workbook names", () => {
    const workbook = createNamedRange("Rate", {
      sheetId: "sheet1",
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    });
    const local = createNamedRange("Rate", {
      sheetId: "sheet2",
      start: { row: 1, col: 1 },
      scope: { kind: "worksheet", sheetId: "sheet2" },
    });
    const ranges = {
      [getNamedRangeStorageKey(workbook.name, workbook.scope)]: workbook,
      [getNamedRangeStorageKey(local.name, local.scope)]: local,
    };

    expect(resolveNamedRange(ranges, "rate", "sheet2")).toEqual(local);
    expect(resolveNamedRange(ranges, "rate", "sheet1")).toEqual(workbook);
    expect(getVisibleNamedRanges(ranges, "sheet2")).toEqual([local]);
    expect(getNamedRangeStorageKey("Rate", local.scope)).toBe("worksheet:sheet2:RATE");
  });

  it("validates worksheet and current-workbook qualifiers", () => {
    const workbook = createNamedRange("Rate", {
      sheetId: "sheet1",
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    });
    const local = createNamedRange("Rate", {
      sheetId: "sheet2",
      start: { row: 1, col: 1 },
      scope: { kind: "worksheet", sheetId: "sheet2" },
    });
    const ranges = {
      [getNamedRangeStorageKey(workbook.name, workbook.scope)]: workbook,
      [getNamedRangeStorageKey(local.name, local.scope)]: local,
    };
    const sheets = {
      sheet1: { id: "sheet1", name: "Sheet1" } as Worksheet,
      sheet2: { id: "sheet2", name: "Inputs" } as Worksheet,
    };

    expect(resolveQualifiedNamedRange(ranges, "Rate", "[0]", sheets)).toEqual(workbook);
    expect(resolveQualifiedNamedRange(ranges, "Rate", "[1]", sheets)).toBeUndefined();
    expect(resolveQualifiedNamedRange(ranges, "Missing", "[0]", sheets)).toBeUndefined();
    expect(resolveQualifiedNamedRange(ranges, "Rate", "Inputs", sheets, "Budget"))
      .toEqual(local);
    expect(resolveQualifiedNamedRange(ranges, "Rate", "budget", sheets, "Budget"))
      .toEqual(workbook);
    expect(resolveQualifiedNamedRange(ranges, "Rate", "Typo", sheets, "Budget"))
      .toBeUndefined();
    expect(resolveQualifiedNamedRange(ranges, "Rate", "OtherWorkbook", sheets, "Budget"))
      .toBeUndefined();
    expect(resolveQualifiedNamedRange(ranges, "Rate", "Budget", sheets))
      .toBeUndefined();
  });

  it("normalizes bounds and creates trimmed named ranges", () => {
    expect(normalizeNamedRangeBounds({ row: 5, col: 3 }, { row: 2, col: 7 })).toEqual({
      start: { row: 2, col: 3 },
      end: { row: 5, col: 7 },
    });
    expect(createNamedRange("  Total ", {
      sheetId: "sheet1",
      start: { row: 4, col: 4 },
    })).toEqual({
      name: "Total",
      sheetId: "sheet1",
      start: { row: 4, col: 4 },
      end: { row: 4, col: 4 },
    });
  });

  it("clones ranges deeply and finds ranges by normalized bounds", () => {
    const ranges: Record<string, NamedRange> = {
      TOTAL: {
        name: "Total",
        sheetId: "sheet1",
        start: { row: 1, col: 2 },
        end: { row: 3, col: 4 },
        source: {
          kind: "pivotTableResult",
          pivotTableId: "pivot-table-1",
        },
      },
    };

    const cloned = cloneNamedRanges(ranges);
    cloned.TOTAL.start.row = 99;
    cloned.TOTAL.source!.pivotTableId = "pivot-table-2";

    expect(ranges.TOTAL.start.row).toBe(1);
    expect(ranges.TOTAL.source?.pivotTableId).toBe("pivot-table-1");
    expect(findNamedRangeForBounds(
      ranges,
      "sheet1",
      { row: 3, col: 4 },
      { row: 1, col: 2 },
    )).toBe(ranges.TOTAL);
    expect(findNamedRangeForBounds(ranges, "sheet2", { row: 1, col: 2 })).toBeUndefined();
  });

  it("does not reverse-resolve a workbook name shadowed by a local definition", () => {
    const workbook = createNamedRange("Rate", {
      sheetId: "sheet1",
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    });
    const local = createNamedRange("Rate", {
      sheetId: "sheet2",
      start: { row: 1, col: 1 },
      scope: { kind: "worksheet", sheetId: "sheet2" },
    });
    const ranges = {
      [getNamedRangeStorageKey(workbook.name, workbook.scope)]: workbook,
      [getNamedRangeStorageKey(local.name, local.scope)]: local,
    };

    expect(findNamedRangeForBounds(
      ranges,
      "sheet1",
      workbook.start,
      workbook.end,
      "sheet2",
    )).toBeUndefined();
    expect(findNamedRangeForBounds(
      ranges,
      "sheet1",
      workbook.start,
      workbook.end,
      "sheet1",
    )).toBe(workbook);
    expect(findNamedRangeForBounds(
      ranges,
      "sheet2",
      local.start,
      local.end,
      "sheet2",
    )).toBe(local);
  });

  it("expands dependency keys when the owning sheet exists", () => {
    const namedRange: NamedRange = {
      name: "Block",
      sheetId: "sheet1",
      start: { row: 1, col: 2 },
      end: { row: 2, col: 3 },
    };
    const sheets = { sheet1: {} as Worksheet };

    expect(getNamedRangeDependencyKeys(namedRange, sheets)).toEqual([
      "sheet1!1,2",
      "sheet1!1,3",
      "sheet1!2,2",
      "sheet1!2,3",
    ]);
    expect(getNamedRangeDependencyKeys(namedRange, {})).toEqual([]);
    expect(getNamedRangeDependencyKeys(undefined, sheets)).toEqual([]);
  });
});
