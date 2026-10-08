// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});
it.each([
  {language: "en" as const, undo: "Undo", message: "The operation failed. Please try again."},
  {language: "fr" as const, undo: "Annuler", message: "L’opération a échoué. Veuillez réessayer."},
].flatMap(locale => ["sync", "async"].map(mode => ({...locale, mode}))))("shows $mode command failures in $language and clears feedback after a successful retry", async ({language, undo, message, mode}) => {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  const failure = Error("Internal preparation failure");
  const onError = vi.fn(() => {throw Error("Host logging failed");});
  try {
    expect(await session.pasteText("retained")).toMatchObject({status: "committed"});
    const before = session.snapshot(), document = before.workbook.document(), history = before.history;
    const dispatch = vi.spyOn(controller, "dispatch");
    if (mode === "sync") dispatch.mockImplementationOnce(() => {throw failure;});
    else dispatch.mockRejectedValueOnce(failure);
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={language} onError={onError}
      viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
    fireEvent.click(within(view.getByTestId("workbook-command-toolbar")).getByRole("button", {name: undo}));
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe(message));
    expect(onError).toHaveBeenCalledExactlyOnceWith(failure);
    expect(session.snapshot().workbook.document()).toEqual(document);
    expect(session.snapshot().history).toEqual(history);
    fireEvent.click(within(view.getByTestId("workbook-command-toolbar")).getByRole("button", {name: undo}));
    await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(0));
    await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBeUndefined();
  } finally {cleanup(); controller.dispose(); session.dispose();}
});
