import {expect, it, vi} from "vitest";
import {parseXlsxWorkbook} from "../index";
import {createInteropSettingsWorkbook, INTEROP_PRINT_SETTINGS} from "./fixtures/runtime-interop-settings";
vi.mock("@msheet/workbook", () => {throw Error("Settings fixtures must use current runtime commands.");});
it("preserves the external print fixture's full settings and cell extent", async () => {
  const exported = await createInteropSettingsWorkbook("print"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const sheet = parsed.document.sheets[parsed.document.sheetOrder[0]];
  expect(sheet.name).toBe("Print Layout");
  expect(sheet.printSettings).toEqual(INTEROP_PRINT_SETTINGS);
  expect(sheet.cells["0,0"]?.input).toBe("Report");
  expect(sheet.cells["20,7"]?.input).toBe("End");
});
it("preserves the external protection fixture's permissions, open range and cell locks", async () => {
  const exported = await createInteropSettingsWorkbook("protection"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const sheet = parsed.document.sheets[parsed.document.sheetOrder[0]];
  expect(sheet.name).toBe("Protected Inputs");
  expect(sheet.protection).toMatchObject({permissions: {selectLockedCells: false, selectUnlockedCells: true, formatCells: true, sort: true, autoFilter: true},
    editableRanges: [{name: "OpenInputs", ranges: [{start: {row: 0, col: 1}, end: {row: 2, col: 2}}], access: {kind: "open"}}]});
  expect(sheet.cells["0,0"]).toMatchObject({input: "Editable", format: {locked: false}});
  expect(sheet.cells["1,0"]).toMatchObject({input: "=1+1", value: {kind: "number", value: 2}, format: {locked: true, hiddenFormula: true}});
});
