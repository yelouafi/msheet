import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-aggregates";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("keeps canonical calculations, names, validation and reload independent of the host decimal dialect", async () => {
  const NativeNumberFormat = Intl.NumberFormat;
  const spy = vi.spyOn(Intl, "NumberFormat").mockImplementation(function (locale, options) {
    return new NativeNumberFormat(locale === undefined ? "de-DE" : locale, options);
  });
  const sheetId = "sheet-1", point = {row: 0, col: 0};
  const options = {rows: 10, cols: 10, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]};
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","}})).status).not.toBe("rejected");
    expect((await runtime.execute({kind: "name.setFormula", name: "Threshold", sheetId, baseCell: point,
      refersTo: "=SUM(1.5,2)"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...point, input: "=SUM(1.5,2)"}, {row: 1, col: 0, input: "=Threshold+0.5"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 3.5});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().definedNameValue(getNamedRangeStorageKey("Threshold"), sheetId, point))
      .toEqual({kind: "scalar", value: {kind: "number", value: 3.5}});
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=SUM(1.5,2)"}},
    }})).status).toBe("committed");
    const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{row: 0, col: 1, input}]});
    expect((await runtime.execute(write("3.5"))).status).toBe("committed");
    expect((await runtime.execute(write("15"))).status).toBe("rejected");
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), options, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect((await loaded.runtime.execute(write("15"))).status).toBe("rejected");
    loaded.runtime.dispose();
  } finally {runtime.dispose(); spy.mockRestore();}
});
