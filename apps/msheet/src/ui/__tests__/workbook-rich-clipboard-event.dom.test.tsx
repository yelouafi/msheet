// @vitest-environment jsdom
import {afterEach, expect, it} from "vitest";
import {cleanup, fireEvent, render} from "@testing-library/react";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {handleWorkbookTextCopyEvent, handleWorkbookTextCutEvent} from "../workbook-text-copy-event";
import {handleWorkbookTextPasteEvent} from "../workbook-text-paste-event";
import {WORKBOOK_CAPTURE_MIME} from "../workbook-clipboard-transfer";
import {WORKBOOK_DOCUMENT_CLIPBOARD_MIME} from "@msheet/msheet-format/clipboard";
afterEach(cleanup);
it("round-trips captured formulas through browser events and uses plain text for unmatched or stale markers", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("3\t=A1*2");
  const values = new Map<string, string>();
  const clipboardData = {setData: (type: string, value: string) => {values.set(type, value);}, getData: (type: string) => values.get(type) ?? "",
    get types() {return [...values.keys()];}};
  let pending: ReturnType<typeof handleWorkbookTextPasteEvent>;
  const view = render(<div data-testid="grid" onCopy={event => {handleWorkbookTextCopyEvent(event, controller, "grid");}}
    onPaste={event => {pending = handleWorkbookTextPasteEvent(event, controller, "grid");}} />);
  expect(fireEvent.copy(view.getByTestId("grid"), {clipboardData})).toBe(false);
  expect(values.get("text/plain")).toBe("3\t6"); expect(values.get(WORKBOOK_CAPTURE_MIME)).toBeTruthy();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "99"}]});
  await session.selectCell("sheet-1", {row: 3, col: 0});
  expect(fireEvent.paste(view.getByTestId("grid"), {clipboardData})).toBe(false); await pending!;
  expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 1})).toMatchObject({input: "=A4*2", value: {kind: "number", value: 6}});
  const marker = values.get(WORKBOOK_CAPTURE_MIME)!;
  // Portable rich flavors are independent sources even when the local
  // marker is foreign. Remove both to exercise the text-only fallback here.
  values.delete(WORKBOOK_DOCUMENT_CLIPBOARD_MIME);
  values.delete("application/x-msheet");
  values.set(WORKBOOK_CAPTURE_MIME, "external");
  await session.selectCell("sheet-1", {row: 5, col: 0});
  fireEvent.paste(view.getByTestId("grid"), {clipboardData}); await pending!;
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 1})).toMatchObject({input: "6", value: {kind: "number", value: 6}});
  values.set(WORKBOOK_CAPTURE_MIME, marker); session.clearClipboard();
  await session.selectCell("sheet-1", {row: 7, col: 0});
  fireEvent.paste(view.getByTestId("grid"), {clipboardData}); await pending!;
  expect(session.snapshot().workbook.cell("sheet-1", {row: 7, col: 1})?.input).toBe("6");
  controller.dispose(); session.dispose();
});


it("moves through cut/paste events and rejects stale cuts without falling back to text", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("3\t=A1*2"); await session.selectCell("sheet-1", {row: 0, col: 0});
  const values = new Map<string, string>();
  const clipboardData = {setData: (type: string, value: string) => {values.set(type, value);}, getData: (type: string) => values.get(type) ?? "",
    get types() {return [...values.keys()];}};
  let pending: ReturnType<typeof handleWorkbookTextPasteEvent>;
  const view = render(<div data-testid="grid" onCut={event => {handleWorkbookTextCutEvent(event, controller, "grid");}}
    onPaste={event => {pending = handleWorkbookTextPasteEvent(event, controller, "grid");}} />);
  expect(fireEvent.cut(view.getByTestId("grid"), {clipboardData})).toBe(false);
  expect(values.get("text/plain")).toBe("3"); expect(session.snapshot().clipboard?.mode).toBe("cut");
  await session.selectCell("sheet-1", {row: 3, col: 0});
  fireEvent.paste(view.getByTestId("grid"), {clipboardData}); expect((await pending!)?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("=A4*2");
  expect(session.snapshot().clipboard).toBeNull();
  fireEvent.cut(view.getByTestId("grid"), {clipboardData});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 0, input: "9"}]});
  await session.selectCell("sheet-1", {row: 5, col: 0});
  fireEvent.paste(view.getByTestId("grid"), {clipboardData});
  expect(await pending!).toMatchObject({status: "rejected", code: "staleCutSource"});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 0})).toBeUndefined();
  controller.dispose(); session.dispose();
});
