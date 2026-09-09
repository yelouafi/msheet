import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("changes only name comments while retaining caller programs through history and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=B1+1"});
  await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 1, count: 1});
  const before = runtime.snapshot(), key = getNamedRangeStorageKey("Relative"), original = before.namedRanges[key];
  const outcome = await runtime.execute({kind: "name.setComment", name: "Relative", comment: "History retained"});
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") throw Error(JSON.stringify(outcome));
  const after = runtime.snapshot().document();
  expect(runtime.snapshot().namedRanges[key]).toEqual({...original, comment: "History retained"});
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await runtime.execute({kind: "name.setComment", name: "Relative", comment: "History retained"})).status).toBe("unchanged");
  const retained = runtime.snapshot();
  expect((await runtime.execute({kind: "name.setComment", name: "Relative", comment: "x".repeat(256)})).status).toBe("rejected");
  expect((await runtime.execute({kind: "name.setComment", name: "Missing", comment: "Invalid"})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(retained);
  expect((await runtime.execute({kind: "name.setComment", name: "Relative", comment: ""})).status).toBe("committed");
  expect(runtime.snapshot().namedRanges[key]).toEqual(original);
});
