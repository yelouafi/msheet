import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

const fault = vi.hoisted(() => ({stage: "", hits: 0}));
vi.mock("../prepare-workbook-candidate", async original => {
  const module = await original<typeof import("../prepare-workbook-candidate")>();
  return {...module, planWorkbookCandidate: function* (...args: Parameters<typeof module.planWorkbookCandidate>) {
    const result = yield* module.planWorkbookCandidate(...args);
    if (fault.stage === "settlement") {fault.hits++; throw Error("Injected final preparation failure");}
    return result;
  }};
});
vi.mock("../validate-command-writes", async original => {
  const module = await original<typeof import("../validate-command-writes")>();
  return {...module, validateCommandWrites: (...args: Parameters<typeof module.validateCommandWrites>) => {
    const result = module.validateCommandWrites(...args);
    if (fault.stage === "validation") {fault.hits++; throw Error("Injected final preparation failure");}
    return result;
  }};
});

it.each(["settlement", "validation"])("discards a complete batch after final %s failure and permits exact retry/history", async stage => {
  fault.stage = ""; fault.hits = 0;
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"},
      {row: 1, col: 1, input: "=A2*2"},
    ]})).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), document = before.document(), notices = vi.fn();
    runtime.subscribe(notices);
    const command: WorkbookCommand = {kind: "workbook.batch", commands: [
      {kind: "sheet.create", name: "Output"},
      {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1},
      {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "7"}]},
      {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!B3+1"}]},
    ]};
    fault.stage = stage;
    await expect(runtime.execute(command)).rejects.toThrow("Injected final preparation failure");
    expect(fault.hits).toBe(1);
    expect(notices).not.toHaveBeenCalled();
    expect(runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
    fault.stage = "";
    const retry = await runtime.execute(command);
    if (retry.status !== "committed") throw Error(JSON.stringify(retry));
    expect(notices).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().sheetOrder).toEqual([sheetId, "sheet-2"]);
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 15});
    expect(retry.commit.structure).toEqual([{sheetId, axis: "row", operation: "insert", index: 1, count: 1}]);
    const after = runtime.snapshot().document();
    await runtime.restore(retry.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(retry.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    expect(before.document()).toEqual(document);
  } finally {fault.stage = ""; runtime.dispose();}
});
