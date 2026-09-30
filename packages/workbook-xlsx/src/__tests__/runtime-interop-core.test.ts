import {expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {getCellBorderStyle} from "@msheet/core/borders";
import {parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";
import {createInteropCoreWorkbook, INTEROP_CORE_OPTIONS, INTEROP_CORE_RULES} from "./fixtures/runtime-interop-core";
vi.mock("@msheet/workbook", () => {throw Error("Core interoperability fixture must use the current runtime.");});
it("preserves the external core fixture's formulas, table, filters, outlines and formatting", async () => {
  const exported = await createInteropCoreWorkbook();
  expect(exported.warnings.map(warning => warning.code)).toEqual(["dimensions-approximated"]);
  const parsed = await parseXlsxWorkbook(exported.bytes), sheet = parsed.document.sheets["sheet-1"];
  expect(sheet.cells["3,0"]).toMatchObject({input: "=SUM(A2:A3)", value: {kind: "number", value: 20}});
  expect(["8,0", "8,1", "9,0", "9,1"].map(key => sheet.cells[key]?.value)).toEqual([10, 15, 20, 25].map(value => ({kind: "number", value})));
  expect(sheet.cells["1,1"]?.input).toBe("Coffee");
  expect(sheet.cells["2,1"]?.input).toBe("Tea");
  expect(sheet.tabColor).toBe("#7c3aed");
  expect(parsed.document.customColors).toEqual(expect.arrayContaining(["#123456", "#abcdef"]));
  expect(sheet.filters).toMatchObject({range: {start: {row: 0, col: 4}, end: {row: 2, col: 5}}, criteria: {4: {type: "equals", value: "East"}}});
  expect(sheet.rowGroups).toMatchObject([{start: 10, end: 11, collapsed: true}]);
  expect(sheet.columnGroups).toMatchObject([{start: 6, end: 7, collapsed: false}]);
  expect(sheet.conditionalFormats?.map(rule => ({condition: rule.condition, format: rule.format, ranges: rule.ranges})))
    .toEqual(INTEROP_CORE_RULES.map((rule, index) => index === 1
      ? {condition: {type: "colorScale", minColor: "#f8696b", midColor: "#ffeb84", mid: {type: "percentile", value: 50}, maxColor: "#63be7b"}, format: {bgColor: "#f8696b"}, ranges: rule.ranges}
      : {condition: rule.condition, format: rule.format, ranges: rule.ranges}));
  expect(Object.values(parsed.document.tables!)).toContainEqual(expect.objectContaining({name: "CoreSales", showTotals: true,
    range: {start: {row: 0, col: 1}, end: {row: 3, col: 2}},
    columns: [expect.objectContaining({name: "Product"}), expect.objectContaining({name: "Amount", total: {function: "sum"}})],
    filter: expect.objectContaining({criteria: {1: {type: "equals", value: "Tea"}}}),
  }));
  expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({color: "#ff0000", width: 3, lineStyle: "solid"});
  expect(parsed.document.sheets["sheet-2"].visibility).toBe("hidden");
  const imported = await parseRuntimeXlsxWorkbook(exported.bytes, INTEROP_CORE_OPTIONS, {time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, INTEROP_CORE_OPTIONS, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "number", value: 20});
  } finally {loaded.runtime.dispose();}
});
