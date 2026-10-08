import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";

it.each(["TOROW", "TOCOL"])("publishes canonical numeric zeros for retained blanks in %s", async fn => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const before = runtime.snapshot();
  const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: `=${fn}(D1:E1)`}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  const snapshot = runtime.snapshot(), child = fn === "TOROW" ? {row: 0, col: 1} : {row: 1, col: 0};
  expect(snapshot.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0});
  expect(snapshot.cell("sheet-1", child)?.value).toEqual({kind: "number", value: 0});
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toEqual(before.cell("sheet-1", {row: 0, col: 0}));
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.snapshot().cell("sheet-1", child)?.value).toEqual({kind: "number", value: 0});
});
