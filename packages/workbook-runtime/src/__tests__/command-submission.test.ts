import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommandIdentity, type WorkbookCommit, type WorkbookHistoryChange} from "../index";

it("returns a distinct immutable identity before publication and shares it with observers", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const intents = new Map<WorkbookCommandIdentity, string>(), observed: string[] = [], commits: WorkbookCommit[] = [];
  runtime.subscribe(commit => {
    commits.push(commit);
    if (commit.origin.kind === "command" && commit.origin.identity) observed.push(intents.get(commit.origin.identity)!);
  });
  const first = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});
  intents.set(first.identity, "first");
  const second = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "2"}]});
  intents.set(second.identity, "second");
  expect(observed).toEqual([]);
  expect(first.identity).not.toBe(second.identity);
  expect(Object.isFrozen(first)).toBe(true); expect(Object.isFrozen(first.identity)).toBe(true);
  expect(Object.keys(first.identity)).toEqual([]);
  const results = await Promise.all([first.result, second.result]);
  expect(observed).toEqual(["first", "second"]);
  for (let index = 0; index < results.length; index++) {
    const result = results[index];
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(result.status);
    expect(result.commit).toBe(commits[index]);
    expect(result.commit.origin).toEqual({kind: "command", identity: index === 0 ? first.identity : second.identity});
  }
});

it("does not turn correlation identity into history authority or persist it", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const submission = runtime.submit({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  const result = await submission.result;
  if (result.status !== "committed") throw Error(result.status);
  const before = runtime.snapshot();
  expect(await runtime.restore(submission.identity as unknown as WorkbookHistoryChange, "undo")).toMatchObject({status: "rejected", code: "foreign"});
  expect(runtime.snapshot()).toBe(before);
  expect(before.document()).not.toHaveProperty("origin");
  expect(before.document()).not.toHaveProperty("commandIdentity");
  const restored = await runtime.restore(result.commit.history, "undo");
  if (restored.status !== "committed") throw Error(restored.status);
  expect(restored.commit.origin).toEqual({kind: "restore", change: result.commit.history, direction: "undo"});
});

it("keeps rejected and unchanged submissions out of the publication stream", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), commits: WorkbookCommit[] = [];
  runtime.subscribe(commit => commits.push(commit));
  const invalid = runtime.submit({kind: "sheet.delete", sheetId: "missing"});
  const unchanged = runtime.submit({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: true});
  expect((await invalid.result).status).toBe("rejected");
  expect((await unchanged.result).status).toBe("unchanged");
  expect(commits).toEqual([]); expect(invalid.identity).not.toBe(unchanged.identity);
});
