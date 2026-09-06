import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import type { WorksheetProtection } from "@msheet/core/types";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const write = (row: number, input = "Changed"): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
async function fixture(protection: WorksheetProtection = {permissions: {...defaults}}) {
  const blank = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await blank.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {locked: false}}]});
  const document = JSON.parse(JSON.stringify(blank.snapshot().document())); document.sheets[sheetId].protection = protection;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected protected document load");
  return loaded.runtime;
}

it("enforces default locking and preserves atomic rollback when a batch touches a locked cell", async () => {
  const runtime = await fixture(), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(1), write(0)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute(write(1))).status).toBe("committed"); expect(publications).toBe(1);
  expect((await runtime.execute(write(2, ""))).status).toBe("rejected");
});

it("permits open editable ranges but does not treat password ranges as open", async () => {
  const runtime = await fixture({permissions: {...defaults}, editableRanges: [
    {name: "Open", ranges: [{start: {row: 3, col: 0}, end: {row: 2, col: 0}}], access: {kind: "open"}},
    {name: "Password", ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}], access: {kind: "password", verifier: {kind: "legacy", hash: "ABCD"}}},
  ]});
  expect((await runtime.execute(write(2))).status).toBe("committed");
  expect((await runtime.execute(write(3))).status).toBe("committed");
  expect((await runtime.execute(write(4))).status).toBe("rejected");
});

it("honors formatting permission without allowing protected cell policy to be rewritten", async () => {
  const runtime = await fixture({permissions: {...defaults, formatCells: true}});
  expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {locked: false}}]}, write(0),
  ]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  const denied = await fixture();
  expect((await denied.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bold: true}}]})).status).toBe("rejected");
});

it("requires object-edit permission for notes and hyperlink permission plus an editable target", async () => {
  const denied = await fixture();
  expect((await denied.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, note: {author: "", text: "N"}}]})).status).toBe("rejected");
  const runtime = await fixture({permissions: {...defaults, editObjects: true, insertHyperlinks: true}});
  expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "", text: "N"}}]})).status).toBe("committed");
  const link = {kind: "external" as const, target: "https://example.com"};
  expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: link}]})).status).toBe("rejected");
  expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, hyperlink: link}]})).status).toBe("committed");
});
