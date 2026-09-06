import { expect, it } from "vitest";
import type { BorderEdge, SpreadsheetTable } from "@msheet/core/types";
import { TABLE_TOTAL_ROW_SEPARATOR } from "@msheet/core/table-cell-style";
import { ownData } from "../internal/owned-data";
import { prepareTableTotalBorders } from "../features/table-total-borders";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const table = ownData<SpreadsheetTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 2, col: 1}, end: {row: 5, col: 3}}, columns: [{id: "a", name: "A", index: 0}, {id: "b", name: "B", index: 1}, {id: "c", name: "C", index: 2}]});
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("materializes the complete totals separator with exact restorable allocation and no-op repeats", () => {
  const result = prepareTableTotalBorders(table, {}, 11, "preserve", budget());
  expect(result.nextOrder).toBe(14);
  expect(result.requiredRows).toBe(6); expect(result.requiredCols).toBe(4);
  expect(Object.keys(result.edges)).toEqual(["h:5:1", "h:5:2", "h:5:3"]);
  for (let col = 1; col <= 3; col++) expect(result.edges[`h:5:${col}`]).toEqual({end: {order: 10 + col,
    style: {color: TABLE_TOTAL_ROW_SEPARATOR, width: 1, lineStyle: "double"}}});
  for (const policy of ["preserve", "replace"] as const) {
    const repeated = prepareTableTotalBorders(table, result.edges, result.nextOrder, policy, budget());
    expect(repeated.edges).toBe(result.edges); expect(repeated.nextOrder).toBe(14);
  }
});

it("preserves both authored owners or promotes totals without deleting the neighboring contribution", () => {
  const current = ownData<Record<string, BorderEdge>>({
    "h:5:1": {start: {style: {color: "#ff0000", width: 2, lineStyle: "solid"}, order: 4}},
    "h:5:2": {end: {style: {color: "#00ff00", width: 1, lineStyle: "dotted"}, order: 5}},
    "v:0:0": {start: {style: {color: "#000000", width: 1, lineStyle: "solid"}, order: 6}},
  });
  const kept = prepareTableTotalBorders(table, current, 7, "preserve", budget());
  expect(kept.nextOrder).toBe(8);
  expect(kept.edges["h:5:1"]).toBe(current["h:5:1"]);
  expect(kept.edges["h:5:2"]).toBe(current["h:5:2"]);
  const replaced = prepareTableTotalBorders(table, current, 7, "replace", budget());
  expect(replaced.edges["h:5:1"].start).toBe(current["h:5:1"].start);
  expect(replaced.edges["h:5:1"].end).toMatchObject({order: 7, style: {lineStyle: "double"}});
  expect(replaced.edges["v:0:0"]).toBe(current["v:0:0"]);
  expect(current["h:5:2"].end?.style.lineStyle).toBe("dotted");
});

it("leaves absent separators untouched and discards partial work on budget or allocator failure", () => {
  const current = ownData<Record<string, BorderEdge>>({});
  for (const source of [{...table, showTotals: false}, {...table, hasHeaders: false, range: {start: {row: 5, col: 1}, end: {row: 5, col: 3}}}]) {
    const result = prepareTableTotalBorders(source, current, 7, "replace", budget());
    expect(result.edges).toBe(current); expect(result.nextOrder).toBe(7);
  }
  expect(() => prepareTableTotalBorders(table, current, 7, "replace", createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(() => prepareTableTotalBorders(table, current, Number.MAX_SAFE_INTEGER - 1, "replace", budget())).toThrow("exhausted");
  expect(current).toEqual({});
});
