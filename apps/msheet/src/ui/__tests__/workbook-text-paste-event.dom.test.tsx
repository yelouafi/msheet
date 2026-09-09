// @vitest-environment jsdom
import { cleanup, fireEvent, render } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { WorkbookInteractionController } from "@msheet/interaction";
import { handleWorkbookTextPasteEvent } from "../workbook-text-paste-event";
afterEach(cleanup);
it("consumes a grid browser paste and routes its text to the replacement runtime", async () => {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const pending: {operation: ReturnType<typeof handleWorkbookTextPasteEvent>} = {operation: null};
  const view = render(<div data-testid="grid" onPaste={event => {pending.operation = handleWorkbookTextPasteEvent(event, controller, "grid");}} />);
  const getData = vi.fn(() => "one\ttwo");
  expect(fireEvent.paste(view.getByTestId("grid"), {clipboardData: {types: ["text/plain"], getData}})).toBe(false);
  expect(pending.operation).not.toBeNull();
  expect((await pending.operation)?.status).toBe("committed");
  expect(getData).toHaveBeenCalledWith("text/plain");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("two");
  controller.dispose(); session.dispose();
});
it("preserves native paste when text is absent or the surface cannot accept it", () => {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const event = {defaultPrevented: false, clipboardData: {types: ["image/png"], getData: vi.fn()}, preventDefault: vi.fn()};
  expect(handleWorkbookTextPasteEvent(event, controller, "grid")).toBeNull();
  expect(event.clipboardData.getData).not.toHaveBeenCalled();
  event.clipboardData.types = ["text/plain"]; event.clipboardData.getData.mockReturnValue("text");
  expect(handleWorkbookTextPasteEvent(event, controller, "cell")).toBeNull();
  expect(event.preventDefault).not.toHaveBeenCalled();
  event.defaultPrevented = true;
  expect(handleWorkbookTextPasteEvent(event, controller, "grid")).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(0);
  controller.dispose(); session.dispose();
});
it("uses captured formulas only when both clipboard marker and copied text match", async () => {
  const {handleWorkbookTextCopyEvent, handleWorkbookTextCutEvent} = await import("../workbook-text-copy-event");
  const {WORKBOOK_CAPTURE_MIME} = await import("../workbook-clipboard-transfer");
  for (const mode of ["copy", "cut"] as const) {
    const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
    await session.pasteText("=1+2");
    const data = new Map<string, string>();
    const copy = {defaultPrevented: false, clipboardData: {setData: (type: string, value: string) => {data.set(type, value);}}, preventDefault: vi.fn()};
    (mode === "copy" ? handleWorkbookTextCopyEvent : handleWorkbookTextCutEvent)(copy, controller, "grid");
    expect(data.has(WORKBOOK_CAPTURE_MIME)).toBe(true);
    session.selectCell("sheet-1", {row: 1, col: 0});
    const paste = {defaultPrevented: false, clipboardData: {types: [...data.keys()], getData: (type: string) => data.get(type) ?? ""}, preventDefault: vi.fn()};
    if (mode === "copy") {
      expect((await handleWorkbookTextPasteEvent(paste, controller, "grid"))?.status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("=1+2");
      session.selectCell("sheet-1", {row: 2, col: 0});
    }
    data.set("text/plain", "edited elsewhere");
    expect((await handleWorkbookTextPasteEvent(paste, controller, "grid"))?.status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: mode === "copy" ? 2 : 1, col: 0})?.input).toBe("edited elsewhere");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("=1+2");
    controller.dispose(); session.dispose();
  }
});
it("falls back to a compatible rich flavor before text for unsupported native envelopes", async () => {
  const {handleWorkbookTextCopyEvent} = await import("../workbook-text-copy-event");
  const {WORKBOOK_DOCUMENT_CLIPBOARD_MIME} = await import("@msheet/msheet-format/clipboard");
  const source = createWorkbookSession({}, () => {}), sourceController = new WorkbookInteractionController(source, () => {});
  const target = createWorkbookSession({}, () => {}), targetController = new WorkbookInteractionController(target, () => {});
  await source.pasteText("=1+2");
  const data = new Map<string, string>();
  handleWorkbookTextCopyEvent({defaultPrevented: false, clipboardData: {setData: (type, value) => {data.set(type, value);}}, preventDefault() {}}, sourceController, "grid");
  const event = {defaultPrevented: false, clipboardData: {types: [...data.keys()], getData: (type: string) => data.get(type) ?? ""}, preventDefault: vi.fn()};
  expect((await handleWorkbookTextPasteEvent(event, targetController, "grid"))?.status).toBe("committed");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("=1+2");
  expect(target.snapshot().clipboard).toBeNull();
  target.selectCell("sheet-1", {row: 1, col: 0});
  const original = data.get(WORKBOOK_DOCUMENT_CLIPBOARD_MIME)!;
  data.set(WORKBOOK_DOCUMENT_CLIPBOARD_MIME, JSON.stringify({...JSON.parse(original), version: 999}));
  expect((await handleWorkbookTextPasteEvent(event, targetController, "grid"))?.status).toBe("committed");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("=1+2");
  const compatible = data.get("application/x-msheet")!;
  data.delete("application/x-msheet");
  target.selectCell("sheet-1", {row: 3, col: 0});
  await handleWorkbookTextPasteEvent(event, targetController, "grid");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})?.input).toBe("3");
  data.set("application/x-msheet", compatible);
  data.set(WORKBOOK_DOCUMENT_CLIPBOARD_MIME, original); data.set("text/plain", "changed");
  target.selectCell("sheet-1", {row: 2, col: 0});
  await handleWorkbookTextPasteEvent(event, targetController, "grid");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.input).toBe("changed");
  sourceController.dispose(); targetController.dispose(); source.dispose(); target.dispose();
});
it("routes the legacy browser MIME through validated range import", async () => {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const encoded = JSON.stringify({clipboardMode: "copy", clipboard: {sourceSheetId: "legacy", sourceSheetName: "Source",
    bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}, cells: {"0,0": {input: "=1+2", calculatedValue: {kind: "number", value: 3}, valueText: "3"}}}});
  const event = {defaultPrevented: false, clipboardData: {types: ["text/plain", "application/x-msheet"], getData: (type: string) => type === "text/plain" ? "3" : encoded}, preventDefault: vi.fn()};
  expect((await handleWorkbookTextPasteEvent(event, controller, "grid"))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("=1+2");
  expect(event.preventDefault).toHaveBeenCalled(); controller.dispose(); session.dispose();
});
