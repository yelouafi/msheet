import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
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
import {createWorkbookSession} from "../runtime";
const create = (report: (error: unknown) => void = error => {throw error;}) => createWorkbookSession({rows: 10, cols: 10}, report);
it.each(["another workbook", "structured clone", "missing provenance"] as const)("rejects imported cut authority from %s while allowing detached content copy", async variant => {
  const source = create(), target = create();
  try {
    await source.pasteText("from-source"); source.goTo("A1"); source.cutSelection();
    const documents = source.exportClipboardDocuments()!;
    const envelope = {mode: "cut", documents, ...(variant === "missing provenance" ? {} : {cutSource: source.snapshot().clipboard})};
    const input = variant === "structured clone" ? structuredClone(envelope) : envelope;
    await target.pasteText("valuable-target"); target.goTo("C3"); const before = target.snapshot(), sourceBefore = source.snapshot();
    expect(await target.pasteClipboardDocuments(input)).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
    expect(target.snapshot()).toBe(before); expect(source.snapshot()).toBe(sourceBefore);
    expect(target.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("valuable-target");
    expect(target.snapshot().workbook.cell("sheet-1", {row: 2, col: 2})).toBeUndefined();
    expect(await target.pasteClipboardDocuments(documents)).toMatchObject({status: "committed"});
    expect(target.snapshot().workbook.cell("sheet-1", {row: 2, col: 2})?.input).toBe("from-source");
    expect(source.snapshot()).toBe(sourceBefore);
    const after = target.snapshot().workbook.document();
    await target.undo(); expect(target.snapshot().workbook.document()).toEqual(before.workbook.document());
    await target.redo(); expect(target.snapshot().workbook.document()).toEqual(after);
  } finally {source.dispose(); target.dispose();}
});
it("finalizes the original cut when an earlier real workbook subscriber throws", async () => {
  const report = vi.fn(), s = create(report);
  try {
    await s.pasteText("source"); await s.clearHistory(); s.goTo("A1"); s.cutSelection(); s.goTo("C3");
    const before = s.snapshot();
    const first = vi.fn(() => {throw Error("listener failed");}), later = vi.fn();
    hooks.first = first; hooks.later = later; hooks.enabled = true;
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    expect(after.workbook.cell("sheet-1", {row: 2, col: 2})?.input).toBe("source");
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0}); expect(after.clipboard).toBeNull();
    expect(first).toHaveBeenCalledTimes(1); expect(later).toHaveBeenCalledTimes(1); expect(report).toHaveBeenCalledTimes(1);
    expect(report.mock.calls[0][0]).toMatchObject({message: "listener failed"});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(first).toHaveBeenCalledTimes(3); expect(later).toHaveBeenCalledTimes(3); expect(report).toHaveBeenCalledTimes(3);
  } finally {hooks.enabled = false; hooks.first = undefined; hooks.later = undefined; s.dispose();}
});
