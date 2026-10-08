import { expect, it } from "vitest";
import { createWorkbookRuntime, type WorkbookCommit } from "../index";

it("publishes owned command and exact restoration provenance to subscribers before resolution", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), commits: WorkbookCommit[] = [];
  runtime.subscribe(commit => commits.push(commit));
  const edit = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "10"}]});
  if (edit.status !== "committed") throw new Error("Expected edit");
  expect(commits[0]).toBe(edit.commit);
  expect(edit.commit.origin).toEqual({kind: "command"});
  const undo = await runtime.restore(edit.commit.history, "undo");
  if (undo.status !== "committed") throw new Error("Expected undo");
  expect(commits[1]).toBe(undo.commit);
  expect(undo.commit.origin).toEqual({kind: "restore", change: edit.commit.history, direction: "undo"});
  expect(Object.isFrozen(undo.commit.origin)).toBe(true);
  expect(Reflect.set(undo.commit.origin, "direction", "redo")).toBe(false);
  const redo = await runtime.restore(edit.commit.history, "redo");
  if (redo.status !== "committed") throw new Error("Expected redo");
  expect(commits[2]).toBe(redo.commit);
  expect(redo.commit.origin).toEqual({kind: "restore", change: edit.commit.history, direction: "redo"});
  expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("rejected");
  expect(commits).toHaveLength(3);
});

it("keeps observer-triggered commands distinct from the restoration that triggered them", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), commits: WorkbookCommit[] = [];
  const edit = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "10"}]});
  if (edit.status !== "committed") throw new Error("Expected edit");
  let followup: ReturnType<typeof runtime.execute> | undefined;
  runtime.subscribe(commit => {
    commits.push(commit);
    if (commit.origin.kind === "restore") followup = runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "20"}]});
  });
  await runtime.restore(edit.commit.history, "undo");
  await followup;
  expect(commits.map(commit => commit.origin.kind)).toEqual(["restore", "command"]);
  expect(commits[0].origin).toMatchObject({direction: "undo"});
});
