import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";

it("rejects a paused paste on disposal and never publishes it after the scheduler resumes", async () => {
  let release!: () => void;
  const schedule = vi.fn(() => new Promise<void>(resolve => {release = resolve;}));
  const report = vi.fn();
  const session = createWorkbookSession({rows: 500, cols: 2, preparationScheduler: schedule}, report);
  const before = session.snapshot(), publish = vi.fn();
  session.subscribe(publish);
  try {
    const pending = session.pasteText(Array.from({length: 400}, (_, row) => `${row}\t=A${row + 1}+1`).join("\n"));
    await vi.waitFor(() => expect(schedule).toHaveBeenCalledOnce());
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history.undoDepth).toBe(0);
    session.dispose();
    await expect(pending).resolves.toMatchObject({status: "rejected", code: "disposed"});
    const notifications = publish.mock.calls.length;
    release();
    await new Promise(resolve => setTimeout(resolve, 0));
    expect(publish).toHaveBeenCalledTimes(notifications);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toEqual([]);
    expect(session.snapshot().history.undoDepth).toBe(0);
    expect(report).not.toHaveBeenCalled();
  } finally {session.dispose(); release?.();}
});
