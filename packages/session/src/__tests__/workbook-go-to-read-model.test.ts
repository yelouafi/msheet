import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookGoToReadModel } from "../workbook-go-to-read-model";
const sheetId = "sheet-1";

it("owns twelve canonical recent targets outside document/history and ignores failures", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  const initial = getWorkbookGoToReadModel(session.snapshot());
  expect(initial.recentTargets).toEqual([]);
  for (let row = 1; row <= 14; row++) expect(session.goTo(`$a$${row}`).ok).toBe(true);
  expect(session.snapshot().recentGoToTargets).toEqual(Array.from({length: 12}, (_, index) => `A${14 - index}`));
  const before = session.snapshot(), model = getWorkbookGoToReadModel(before);
  expect(session.goTo("a13").ok).toBe(true);
  expect(session.snapshot().recentGoToTargets.slice(0, 3)).toEqual(["A13", "A14", "A12"]);
  expect(model.recentTargets[0]).toBe("A14"); expect(initial.recentTargets).toEqual([]);
  expect(Object.isFrozen(model.recentTargets)).toBe(true);
  const repeated = session.snapshot();
  session.goTo("$A$13"); expect(session.snapshot()).toBe(repeated);
  session.goTo("Missing!A1"); expect(session.snapshot()).toBe(repeated);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "history"}]});
  session.goTo("B:B"); const recent = session.snapshot().recentGoToTargets;
  expect(recent[0]).toBe("B:B");
  await session.undo(); expect(session.snapshot().recentGoToTargets).toBe(recent);
  await session.redo(); expect(session.snapshot().recentGoToTargets).toBe(recent);
  expect(session.snapshot().workbook.document()).not.toHaveProperty("recentGoToTargets");
  session.dispose();
});

it("lists names by scope and preserves named/quoted-sheet recent labels", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "name.setRange", sheetId, name: "Shared", start: {row: 0, col: 0}});
  await session.execute({kind: "name.setRange", sheetId, name: "LocalOne", start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId}});
  const original = getWorkbookGoToReadModel(session.snapshot());
  expect(original.namedRangeNames).toEqual(["LocalOne", "Shared"]);
  await session.createSheet("Bob's Data"); const other = session.snapshot().activeSheetId;
  await session.execute({kind: "name.setRange", sheetId: other, name: "shared", start: {row: 2, col: 0}, scope: {kind: "worksheet", sheetId: other}});
  expect(getWorkbookGoToReadModel(session.snapshot()).namedRangeNames).toEqual(["shared"]);
  expect(session.goTo("SHARED")).toMatchObject({ok: true, sheetId: other});
  expect(session.snapshot().recentGoToTargets[0]).toBe("shared");
  expect(session.goTo("'Bob''s Data'!$B$2").ok).toBe(true);
  expect(session.snapshot().recentGoToTargets[0]).toBe("'Bob''s Data'!B2");
  expect(original.namedRangeNames).toEqual(["LocalOne", "Shared"]);
  session.dispose();
});
