import {expect, it, vi} from "vitest";
import {captureWorkbookDocument, createWorkbookRuntime, isCommittedWorkbookDocument} from "../index";

it("proves complete snapshot exports while ownership capture and copies grant no proof", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const before = runtime.snapshot(), first = before.document();
    expect(isCommittedWorkbookDocument(first)).toBe(true);
    expect(isCommittedWorkbookDocument(captureWorkbookDocument(first))).toBe(true);
    expect(isCommittedWorkbookDocument(captureWorkbookDocument(JSON.parse(JSON.stringify(first))))).toBe(false);
    expect(isCommittedWorkbookDocument(Object.freeze({...first}))).toBe(false);
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).status).toBe("committed");
    expect(isCommittedWorkbookDocument(await runtime.snapshot().documentAsync(async () => {}))).toBe(true);
    expect(first.sheets["sheet-1"].cells).toHaveLength(0);
    expect(isCommittedWorkbookDocument(before.document())).toBe(true);
  } finally {runtime.dispose();}
});

it("does not grant committed provenance to a canceled row-measurement candidate", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  let candidate: ReturnType<typeof runtime.snapshot> | undefined;
  let release!: () => void;
  runtime.attachRowHeightResolver(request => {
    candidate = request.candidate;
    expect(isCommittedWorkbookDocument(request.before.document())).toBe(true);
    return new Promise(resolve => {release = () => resolve({updates: [], automaticRows: []});});
  });
  try {
    const ticket = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "unpublished"}]});
    await vi.waitFor(() => expect(candidate).toBeDefined());
    expect(isCommittedWorkbookDocument(candidate!.document())).toBe(false);
    expect(isCommittedWorkbookDocument(await candidate!.documentAsync(async () => {}))).toBe(false);
    expect(ticket.cancel()).toBe(true);
    expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
    release();
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  } finally {runtime.dispose();}
});
