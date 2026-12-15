import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { decodeDocumentSheetHeaders } from "../features/document-sheet-headers";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const header = (id = "s", name = "Sheet") => ({id, name, gridRows: 10, gridCols: 10});

it("reads the exported catalog with the same presentation as the live snapshot", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Second", index: 0});
  await runtime.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 2});
  await runtime.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ABC"});
  const snapshot = runtime.snapshot(), document = snapshot.document();
  const decoded = decodeDocumentSheetHeaders(document.sheets, document.sheetOrder, null, budget());
  expect(decoded.sheetOrder).toEqual(document.sheetOrder);
  for (const id of document.sheetOrder) {
    const live = snapshot.sheet(id);
    const sheet = decoded.sheets[id];
    expect({...sheet, visibility: sheet.visibility ?? "visible", showGridlines: sheet.showGridlines ?? true,
      frozenRows: sheet.frozenRows ?? 0, frozenColumns: sheet.frozenColumns ?? 0}).toMatchObject({name: live.name, gridRows: live.rows, gridCols: live.columns,
      visibility: live.visibility, showGridlines: live.showGridlines, frozenRows: live.frozenRows, frozenColumns: live.frozenColumns});
  }
  expect(decoded.sheets["sheet-1"].tabColor).toBe("#aabbcc");
});

it("preserves absent presentation fields separately from explicit defaults", () => {
  expect(decodeDocumentSheetHeaders({s: header()}, ["s"], null, budget()).sheets.s).toEqual(header());
  const explicit = {...header(), visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0};
  expect(decodeDocumentSheetHeaders({s: explicit}, ["s"], null, budget()).sheets.s).toEqual(explicit);
});

it.each([
  {id: "different"}, {name: ""}, {name: "Bad/Name"}, {gridRows: 0}, {gridCols: 1.5},
  {visibility: "veryHidden"}, {visibility: null}, {showGridlines: null},
  {frozenRows: 10}, {frozenColumns: -1}, {frozenRows: null}, {tabColor: "invalid"},
].map(patch => ({patch})))("rejects malformed worksheet headers: $patch", ({patch}) => {
  expect(() => decodeDocumentSheetHeaders({s: {...header(), ...patch}}, ["s"], null, budget())).toThrow(TypeError);
});

it("rejects duplicate names, workbook qualifier conflicts, hidden-only catalogs and invalid orders", () => {
  expect(() => decodeDocumentSheetHeaders({s: header(), t: header("t", "SHEET")}, ["s", "t"], null, budget())).toThrow("conflict");
  expect(() => decodeDocumentSheetHeaders({s: header()}, ["s"], "Sheet", budget())).toThrow("conflict");
  expect(() => decodeDocumentSheetHeaders({s: {...header(), visibility: "hidden"}}, ["s"], null, budget())).toThrow("visible");
  const sheets = {s: header(), t: header("t", "Other")};
  for (const order of [["s"], ["s", "s"], ["s", "missing"], new Array(2)]) {
    expect(() => decodeDocumentSheetHeaders(sheets, order, null, budget())).toThrow(TypeError);
  }
});

it("owns metadata/order and rejects getters or exhausted allocation before capture", () => {
  const sheets = {s: header()}, order = ["s"];
  const decoded = decodeDocumentSheetHeaders(sheets, order, null, budget());
  sheets.s.name = "Changed"; order[0] = "changed";
  expect(decoded.sheets.s.name).toBe("Sheet"); expect(decoded.sheetOrder).toEqual(["s"]);
  expect(Object.isFrozen(decoded.sheets.s)).toBe(true);
  const getter = vi.fn(() => header()), accessor = {};
  Object.defineProperty(accessor, "s", {get: getter});
  expect(() => decodeDocumentSheetHeaders(accessor, ["s"], null, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentSheetHeaders({s: header()}, ["s"], null, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});


it.each([0, -1, NaN, "17", Infinity, Number.MAX_SAFE_INTEGER + 1, 1, 17.5, MIN_ROW_HEIGHT - 1])("rejects invalid native default row height %j", defaultRowHeight => {
  expect(() => decodeDocumentSheetHeaders({s: {...header(), defaultRowHeight}}, ["s"], null, budget())).toThrow("default row height");
});

it.each([MIN_ROW_HEIGHT, 17, 24, Number.MAX_SAFE_INTEGER])("keeps explicit native default row height %j", defaultRowHeight => {
  expect(decodeDocumentSheetHeaders({s: {...header(), defaultRowHeight}}, ["s"], null, budget()).sheets.s)
    .toEqual({...header(), defaultRowHeight});
});
