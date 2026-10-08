// @vitest-environment jsdom
import { cleanup, fireEvent, render } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "@msheet/interaction";
import { handleWorkbookTextCopyEvent } from "../workbook-text-copy-event";
afterEach(cleanup);
it("writes formatted grid text to a browser copy event while retaining session rich content", async () => {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText('one\t"two\nlines"');
  const before = session.snapshot(), setData = vi.fn();
  const view = render(<div data-testid="grid" onCopy={event => {handleWorkbookTextCopyEvent(event, controller, "grid");}} />);
  expect(fireEvent.copy(view.getByTestId("grid"), {clipboardData: {setData}})).toBe(false);
  expect(setData).toHaveBeenCalledWith("text/plain", 'one\t"two\nlines"');
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
  expect(session.snapshot().clipboard).not.toBeNull();
  controller.dispose(); session.dispose();
});
it("does not consume native editor copy or unavailable grid copy", async () => {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const event = {defaultPrevented: false, clipboardData: {setData: vi.fn()}, preventDefault: vi.fn()};
  expect(handleWorkbookTextCopyEvent(event, controller, "cell")).toBeNull();
  await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  expect(handleWorkbookTextCopyEvent(event, controller, "grid")).toMatchObject({status: "rejected", code: "clipboardSelection"});
  expect(event.clipboardData.setData).not.toHaveBeenCalled();
  expect(event.preventDefault).not.toHaveBeenCalled();
  controller.dispose(); session.dispose();
});
