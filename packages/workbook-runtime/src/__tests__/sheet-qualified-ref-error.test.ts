import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const ref = {kind: "error", type: "#REF!"};

// Excel writes a deleted reference as 'Sheet'!#REF! in cells and defined names.
it("evaluates sheet-qualified #REF! in cells and names and keeps the text through edits and reload", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    for (const command of [
      {kind: "sheet.create" as const, name: "Balance N"},
      {kind: "name.setFormula" as const, name: "Cellule_862", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "='Balance N'!#REF!"},
      {kind: "cells.write" as const, sheetId: "sheet-1", writes: [
        {row: 0, col: 0, input: "=ROUND('Balance N'!#REF!,2)"}, {row: 1, col: 0, input: "=SUM(Sheet1!#REF!)"},
        {row: 2, col: 0, input: "=Cellule_862"},        {row: 4, col: 0, input: "=IFERROR('Balance N'!#REF!,7)"}]},
    ]) {const r = await runtime.execute(command); expect(r, JSON.stringify(r)).toMatchObject({status: "committed"});}
    const value = (row: number) => runtime.snapshot().cell("sheet-1", {row, col: 0})?.value;
    for (const row of [0, 1, 2]) expect(value(row)).toMatchObject(ref);
    expect(value(4)).toEqual({kind: "number", value: 7});

    {const r = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1}); expect(r, JSON.stringify(r)).toMatchObject({status: "committed"});}
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("=ROUND('Balance N'!#REF!,2)");
    expect((await runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "BN"})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.cell("sheet-1", {row: 1, col: 0})?.input).toBe("=ROUND(BN!#REF!,2)");
    expect(Object.values(snapshot.document().namedRanges)[0].refersTo).toBe("=BN!#REF!");
    expect(snapshot.cell("sheet-1", {row: 3, col: 0})?.value).toMatchObject(ref);

    const loaded = loadWorkbookRuntime(snapshot.document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(snapshot.document());
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toMatchObject(ref);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

// Excel collapses these to #REF!; like the unqualified #REF!:B2 they evaluate to #REF!.
it("evaluates a range from a sheet-qualified #REF! endpoint to #REF!", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=Sheet1!#REF!:B2"}, {row: 1, col: 0, input: "=SUM(B2:Sheet1!#REF!)"}]})).status).toBe("committed");
    for (const row of [0, 1]) expect(runtime.snapshot().cell("sheet-1", {row, col: 0})?.value).toMatchObject(ref);
  } finally {runtime.dispose();}
});
