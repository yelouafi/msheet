import {expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {decodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {createPivotTableImportFixture} from "../../external-tests/xlsx-pivot-import-fixture";
import {parseRuntimeXlsxWorkbook} from "../runtime";
import {createInteropDateGroupedPivot} from "./fixtures/runtime-interop-pivot";
vi.mock("@msheet/workbook", () => {throw Error("External Pivot fixture must use the current runtime.");});
it("exports refreshed date records and year/quarter grouping for external consumers", async () => {
  const input = await writeOoxmlArchive(createPivotTableImportFixture()), original = input.slice();
  const exported = await createInteropDateGroupedPivot(input);
  expect(input).toEqual(original);
  expect(exported.warnings).toEqual([]);
  const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(exported.bytes));
  expect(decoded.workbook.pivotCaches?.[0]?.fields.slice(4)).toMatchObject([
    {name: "Years", databaseField: false, grouping: {baseFieldIndex: 1, range: {groupBy: "years"}}},
    {name: "Quarters", databaseField: false, grouping: {baseFieldIndex: 1, range: {groupBy: "quarters"}}},
  ]);
  const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([]);
  expect(imported.document.pivotTables["xlsx-pivot-table-2-1"].definition).toMatchObject({
    rowFieldIds: ["xlsx-pivot-source-1:field:2"], columnFieldIds: [],
    dateGroupings: [{fieldId: "xlsx-pivot-source-1:field:2", levels: ["year", "quarter"]}],
  });
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
    expect(loaded.runtime.snapshot().pivotReports().find(pivot => pivot.name === "Sales Pivot")?.range).toBeDefined();
  } finally {loaded.runtime.dispose();}
});
