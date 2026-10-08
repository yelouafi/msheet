import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";

it("hides the copy outline on editor entry without losing its capture", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    session.copySelection(); const before = session.snapshot();
    session.beginEdit("draft");
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(before.clipboard);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("keeps a fresh copy outline created by a clear completion listener", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("value"); session.copySelection();
    const before = session.snapshot().workbook;
    let copied = false;
    const unsubscribe = session.subscribe(snapshot => {
      if (copied || snapshot.workbook === before) return;
      copied = true; session.copySelection();
    });
    await session.clearSelection("content"); unsubscribe();
    expect(copied).toBe(true);
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {session.dispose();}
});
