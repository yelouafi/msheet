import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

const fault = vi.hoisted(() => ({stage: "", hits: 0}));
vi.mock("../features/table-cell-formats", async original => {
  const module = await original<typeof import("../features/table-cell-formats")>();
  return {...module, prepareTableCellFormats: (...args: Parameters<typeof module.prepareTableCellFormats>) => {
    const result = module.prepareTableCellFormats(...args);
    if (fault.stage === "formats") {fault.hits++; throw Error("Injected format preparation failure");}
    return result;
  }};
});
vi.mock("../features/table-total-borders", async original => {
  const module = await original<typeof import("../features/table-total-borders")>();
  return {...module, prepareTableTotalBorders: (...args: Parameters<typeof module.prepareTableTotalBorders>) => {
    const result = module.prepareTableTotalBorders(...args);
    if (fault.stage === "borders") {fault.hits++; throw Error("Injected border preparation failure");}
    return result;
  }};
});
vi.mock("../features/sheet-references", async original => {
  const module = await original<typeof import("../features/sheet-references")>();
  return {...module, prepareFormulaRewrite: (...args: Parameters<typeof module.prepareFormulaRewrite>) => {
    const result = module.prepareFormulaRewrite(...args);
    if (fault.stage === "references") {fault.hits++; throw Error("Injected reference preparation failure");}
    return result;
  }};
});

it.each(["formats", "borders", "references"])("discards conversion work after %s preparation fails and permits an exact retry", async stage => {
  fault.stage = ""; fault.hits = 0;
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    for (const command of [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}, {row: 1, col: 1, input: "=T[@Amount]"}]},
      {kind: "table.create", sheetId, name: "T", start: {row: 0, col: 0}, end: {row: 1, col: 0}},
      {kind: "name.setFormula", sheetId, name: "Amount", baseCell: {row: 1, col: 0}, refersTo: "=T[@Amount]"},
    ] satisfies WorkbookCommand[]) expect(await runtime.execute(command)).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), document = before.document(), notices = vi.fn();
    runtime.subscribe(notices);
    fault.stage = stage;
    const command = {kind: "table.convertToRange" as const, tableId: "table-1", hiddenHeaderPolicy: "reveal" as const};
    await expect(runtime.execute(command)).rejects.toThrow("preparation failure");
    expect(fault.hits).toBe(1); expect(notices).not.toHaveBeenCalled();
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document);
    fault.stage = "";
    const retry = await runtime.execute(command);
    if (retry.status !== "committed") throw Error(JSON.stringify(retry));
    expect(notices).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().tables).toEqual({});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 7});
    const converted = runtime.snapshot().document();
    expect(before.document()).toEqual(document);
    await runtime.restore(retry.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(retry.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(converted);
  } finally {fault.stage = ""; runtime.dispose();}
});
