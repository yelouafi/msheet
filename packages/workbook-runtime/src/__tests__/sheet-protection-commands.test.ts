import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type WorksheetProtectionDefinition } from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const protect = (definition: WorksheetProtectionDefinition = {permissions: {...defaults}}) => ({kind: "sheet.protect" as const, sheetId, definition});
const write = {kind: "cells.write" as const, sheetId, writes: [{row: 0, col: 0, input: "Changed"}]};

it("owns protection policy, enforces it immediately and restores it through exact history", async () => {
  const runtime = create(), definition = {permissions: {...defaults}}, before = runtime.snapshot();
  const pending = runtime.execute(protect(definition)); definition.permissions.formatCells = true;
  const outcome = await pending;
  expect(outcome.status).toBe("committed");
  const doc = runtime.snapshot().document(); expect(doc.sheets[sheetId].protection?.permissions.formatCells).toBe(false);
  expect((await runtime.execute(write)).status).toBe("rejected");
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(doc);
  const loaded = loadWorkbookRuntime(doc, {}, () => {}); if (loaded.status !== "loaded") throw new Error("Expected load");
  expect((await loaded.runtime.execute(write)).status).toBe("rejected");
});

it("requires explicit unprotect before policy changes and supports atomic unprotect/edit/protect", async () => {
  const runtime = create(); await runtime.execute(protect());
  expect((await runtime.execute(protect())).status).toBe("unchanged");
  expect((await runtime.execute(protect({permissions: {...defaults, formatCells: true}}))).status).toBe("rejected");
  expect((await runtime.execute({kind: "workbook.batch", commands: [{kind: "sheet.unprotect", sheetId}, write, protect()]})).status).toBe("committed");
  expect((await runtime.execute(write)).status).toBe("rejected");
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [{kind: "sheet.unprotect", sheetId},
    {kind: "cells.write", sheetId: "missing", writes: []}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("does not discard imported password verifiers through unprotect or policy replacement", async () => {
  for (const verifier of [{kind: "legacy", hash: "ABCD"}, {kind: "modern", algorithm: "SHA-512", hashValue: "AAAA", saltValue: "AAAA", spinCount: 10}]) {
    const blank = create(), doc = JSON.parse(JSON.stringify(blank.snapshot().document()));
    doc.sheets[sheetId].protection = {permissions: {...defaults}, verifier};
    const loaded = loadWorkbookRuntime(doc, {}, () => {}); if (loaded.status !== "loaded") throw new Error("Expected load");
    const runtime = loaded.runtime, before = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.unprotect", sheetId})).toMatchObject({status: "rejected", code: "protectionVerificationRequired"});
    expect((await runtime.execute(protect())).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  }
});

it("rejects malformed protection without weakening it and permits authored open editable ranges", async () => {
  const runtime = create(), before = runtime.snapshot();
  expect((await runtime.execute(protect({permissions: {formatCells: true}} as WorksheetProtectionDefinition))).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute(protect({permissions: {...defaults}, editableRanges: [{name: "Input", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], access: {kind: "open"}}]}));
  expect((await runtime.execute(write)).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.unprotect", sheetId})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.unprotect", sheetId})).status).toBe("unchanged");
});
