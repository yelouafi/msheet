import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {validateWorkbookDocument} from "@msheet/workbook-runtime/validation";
it("validates and owns the same formula document as loading without returning a runtime", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}, {row: 0, col: 1, input: "=A1*2"}]});
  const input = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const validated = validateWorkbookDocument(input), loaded = loadWorkbookRuntime(input, {}, () => {});
  expect(validated.status).toBe("validated"); expect(loaded.status).toBe("loaded");
  if (validated.status !== "validated" || loaded.status !== "loaded") throw Error("Expected valid document");
  expect(Object.keys(validated).sort()).toEqual(["document", "status"]);
  expect(validated.document).toEqual(loaded.runtime.snapshot().document());
  input.sheets["sheet-1"].cells[0].data.input = "999";
  expect(validated.document).toEqual(runtime.snapshot().document());
  expect(Object.isFrozen(validated.document.sheets["sheet-1"].cells)).toBe(true);
  loaded.runtime.dispose(); runtime.dispose();
});
it("preserves loader rejection and resource limits without invoking document getters", () => {
  const runtime = createWorkbookRuntime({}, () => {}), document = runtime.snapshot().document(), getter = vi.fn();
  const hostile = {...document}; Object.defineProperty(hostile, "sheets", {get: getter});
  expect(validateWorkbookDocument(hostile)).toEqual(loadWorkbookRuntime(hostile, {}, () => {})); expect(getter).not.toHaveBeenCalled();
  const limits = {calculationLimits: {maxMaterializedCells: 1}};
  expect(validateWorkbookDocument(document, limits)).toMatchObject({status: "rejected", code: "calculationLimit"});
  runtime.dispose();
});
