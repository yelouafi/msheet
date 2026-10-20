// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {parseRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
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

it.each(["filter", "formula"] as const)("shows the exact %s recovery through the DOM cut/paste controller route", async restriction => {
  mockGridLayout();
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const {readFile} = await vi.importActual<{readFile(path: string): Promise<Uint8Array>}>("node:fs/promises");
  const parsed = await parseRuntimeXlsxWorkbook(await readFile(
    "../../docs/fixtures/practical-workflows/operations.xlsx"), options);
  const loaded = loadWorkbookSession(parsed.document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  const controller = new WorkbookInteractionController(session, error => {throw error;});
  const clipboard = new Map<string, string>();
  const clipboardData = {get types() {return [...clipboard.keys()];},
    getData: (type: string) => clipboard.get(type) ?? "", setData: (type: string, value: string) => clipboard.set(type, value)};
  try {
    const sheets = session.snapshot().workbook.sheets.filter(sheet => sheet.name === "Orders");
    expect(sheets).toHaveLength(1);
    const sheetId = sheets[0].id;
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 5})?.input).toBe("=LET(g,C2*D2,g*(1-E2))");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 7})?.value).toEqual({kind: "number", value: 10.2});
    session.activateSheet(sheetId);
    session.goTo(restriction === "filter" ? "F2:H2" : "F3:H3");
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={error => {throw error;}}
      viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
    fireEvent.cut(view.getByTestId("workbook-grid"), {clipboardData});
    expect(clipboard.size).toBe(3);
    expect(session.snapshot().clipboard?.mode).toBe("cut");
    // Navigation is setup; the actual mutation attempt enters through the browser event.
    session.goTo(restriction === "filter" ? "F1" : "F5");
    const before = session.snapshot();
    fireEvent.paste(view.getByTestId("workbook-grid"), {clipboardData});
    const message = restriction === "filter"
      ? "Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported."
      : "Cannot safely update a formula range that partially intersects this move or has unproven geometry. Partial references support only non-overlapping same-sheet edge strips whose destination stays inside the remaining reference; other partial, overlapping or unproven ranges are unsupported.";
    await waitFor(() => expect(view.getAllByRole("alert").map(node => node.textContent)).toEqual([message]));
    expect(session.snapshot()).toBe(before);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  } finally {cleanup(); controller.dispose(); session.dispose();}
});
