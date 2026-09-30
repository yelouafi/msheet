import fixture1 from "./fixtures/import-pivot-owners.json";
import fixture0 from "./fixtures/import-stale-formula-cache.json";
import {decodeBase64} from "../binary-base64";
import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Runtime XLSX imports must not load the old engine.");});
import {parseRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {parseXlsxWorkbook} from "../index";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const evaluation = {time: 1000, randomSeed: 42};
it("recalculates imported formulas into a strictly reloadable runtime document", async () => {
  const bytes = decodeBase64(fixture0.base64)!;
  const decoded = await parseXlsxWorkbook(bytes);
  expect(decoded.document.sheets[decoded.document.sheetOrder[0]].cells["1,0"].value).toEqual({kind: "number", value: 999});
  const imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  const importedId = imported.document.sheetOrder[0];
  expect(imported.document.sheets[importedId].cells.find(cell => cell.row === 1)?.data.content).toEqual({kind: "formula", formula: "=SUM(A1,2)"});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 1)?.data.value).toEqual({kind: "number", value: 12});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 2)?.data.value).toMatchObject({kind: "error", type: "#DIV/0!"});
  expect(imported.document.results.evaluation).toEqual(evaluation);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it("rebuilds an imported Pivot and preserves its owners in a reloadable document", async () => {
  const bytes = decodeBase64(fixture1.base64)!;
  const decoded = await parseXlsxWorkbook(bytes), imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  expect(Object.keys(imported.document.pivotTables)).toEqual(Object.keys(decoded.document.pivotTables!));
  const pivot = Object.values(imported.document.pivotTables)[0];
  expect(pivot).toMatchObject({name: "Report", anchor: {row: 0, col: 5}});
  expect(imported.document.results.pivots[pivot.id].sourceSnapshot.records).toHaveLength(1);
  expect(Object.values(imported.document.results.pivots[pivot.id].sourceSnapshot.records[0])).toContainEqual({kind: "number", value: 10});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});
