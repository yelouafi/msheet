import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
const hooks = vi.hoisted(() => ({enabled: false, first: undefined as (() => void) | undefined, later: undefined as (() => void) | undefined}));
// Inject real workbook subscribers at creation without exposing runtime mutation
// authority through the production session API.
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  return {...actual, createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => {
    const runtime = actual.createWorkbookRuntime(...args);
    runtime.subscribe(() => {if (hooks.enabled) hooks.first?.();});
    runtime.subscribe(() => {if (hooks.enabled) hooks.later?.();});
    return runtime;
  }};
});
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
it.each(["up", "left"] as const)("saves delete shift %s once despite an earlier workbook listener failure", async shift => {
  let saved: string | null = null;
  const report = vi.fn(), backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError: report, onState: () => {}}), s = owner.session, sheetId = "sheet-1";
  try {
    const source = shift === "up" ? {row: 3, col: 2} : {row: 2, col: 3};
    await s.execute({kind: "cells.write", sheetId, writes: [{...source, input: "shifted"}]});
    await s.clearHistory(); s.selectCell(sheetId, source); s.copySelection(); s.selectCell(sheetId, {row: 2, col: 2});
    await owner.flush(); backend.save.mockClear(); const before = s.snapshot().workbook.document();
    const first = vi.fn(() => {throw Error("listener failed");}), later = vi.fn(); hooks.first = first; hooks.later = later; hooks.enabled = true;
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
    await owner.flush(); const after = s.snapshot().workbook.document();
    expect(first).toHaveBeenCalledOnce(); expect(later).toHaveBeenCalledOnce(); expect(report).toHaveBeenCalledOnce(); expect(backend.save).toHaveBeenCalledOnce();
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("shifted");
    hooks.enabled = false;
    const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}});
    try {expect(reopened.session.snapshot().workbook.document()).toEqual(after);} finally {reopened.dispose(); await reopened.flush();}
    await s.undo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(after);
    expect(backend.save).toHaveBeenCalledTimes(3);
  } finally {hooks.enabled = false; hooks.first = undefined; hooks.later = undefined; owner.dispose(); await owner.flush();}
});
