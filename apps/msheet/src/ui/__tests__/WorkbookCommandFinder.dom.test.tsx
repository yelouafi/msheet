// @vitest-environment jsdom
import {useState} from "react";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, getWorkbookCommandCatalogReadModel} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookCommandFinder, type WorkbookFinderHostCommand} from "../WorkbookCommandFinder";
import {getWorkbookCommandFinderItems, getWorkbookDisabledReasonKey} from "../workbook-command-finder-items";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals();});
function fixture(hostCommands: WorkbookFinderHostCommand[] = [], onClose?: () => void) {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const onError = vi.fn(), onOutcome = vi.fn(), focus = vi.fn();
  function Host() {
    const [open, setOpen] = useState(true);
    return <><button onClick={() => setOpen(true)}>Open finder</button><WorkbookCommandFinder session={session} controller={controller}
      open={open} onClose={() => {setOpen(false); onClose?.();}} hostCommands={hostCommands} displayLanguage="en"
      onError={onError} onOutcome={onOutcome} returnFocusToSheet={focus} /></>;
  }
  const view = render(<Host />);
  const choose = (query: string) => {
    const input = view.getByRole("combobox");
    fireEvent.change(input, {target: {value: query}}); fireEvent.keyDown(input, {key: "Enter"});
  };
  return {session, controller, view, choose, onError, onOutcome, focus,
    reopen: () => fireEvent.click(view.getByText("Open finder")), dispose: () => {view.unmount(); controller.dispose(); session.dispose();}};
}

it("localizes every catalog entry and dispatches formatting, undo, and prepared cell shifts", async () => {
  const f = fixture();
  const catalog = getWorkbookCommandCatalogReadModel(f.session.snapshot());
  const french = getWorkbookCommandFinderItems(catalog.items, "fr");
  expect(french).toHaveLength(catalog.items.length);
  expect(french.find(item => item.id === "fill-down")?.keywords).toContain("autofill down");
  expect(french.find(item => item.id === "format-bold")?.label).toBe("Gras");
  expect(french.find(item => item.id === "format-font-size-18")?.keywords).toContain("18");
  f.choose("format bold");
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBe(true));
  f.reopen(); f.choose("undo");
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBeUndefined());
  await act(async () => {await f.session.pasteText("Keep");});
  f.reopen();
  await waitFor(() => expect(f.session.snapshot().cellShiftAvailability?.status).toBe("ready"));
  f.choose("insert cells shift down");
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("Keep"));
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("requires explicit confirmation before discarding covered merge content", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("Keep\tCovered");});
  f.choose("merge all");
  const dialog = await f.view.findByRole("dialog");
  expect(dialog.textContent).toContain("merge");
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Covered");
  fireEvent.click(f.view.getByRole("button", {name: "Cancel"}));
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Covered");
  f.reopen(); f.choose("merge all");
  fireEvent.click(await f.view.findByRole("button", {name: "Merge and discard contents"}));
  await waitFor(() => expect(f.view.queryByRole("dialog")).toBeNull());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBeUndefined();
  await act(async () => {await f.session.undo();});
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Covered");
  f.dispose();
});

it("finds a semantic cleanup command through its legacy search aliases", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("  Hello   world  ");});
  f.choose("normalize");
  await waitFor(() => expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Hello world"));
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("rechecks semantic availability after the close handler and dispatches host dialogs by ID", async () => {
  const run = vi.fn();
  let close: () => void = () => {};
  const f = fixture([{id: "settings", label: "Settings", categoryLabel: "File", enabled: true, run}], () => close());
  f.choose("Settings"); expect(run).toHaveBeenCalledOnce();
  await act(async () => {});
  f.reopen(); close = () => f.session.beginEdit("draft");
  f.choose("format bold");
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBeUndefined();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("refuses a delayed browser paste after selection changes", async () => {
  let finish!: (text: string) => void;
  const readText = vi.fn(() => new Promise<string>(resolve => {finish = resolve;}));
  Object.defineProperty(navigator, "clipboard", {configurable: true, value: {readText}});
  Object.defineProperty(document, "execCommand", {configurable: true, value: vi.fn(() => false)});
  const f = fixture(); f.choose("paste");
  expect(readText).toHaveBeenCalledOnce();
  act(() => {f.session.selectCell("sheet-1", {row: 3, col: 3});});
  await act(async () => {finish("must not paste");});
  await waitFor(() => expect(f.onError).toHaveBeenCalledOnce());
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 3, col: 3})?.input).toBeUndefined();
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBeUndefined();
  f.dispose();
});

it("opens a suggested formula through the finder without committing the draft", async () => {
  const f = fixture();
  await act(async () => {await f.session.pasteText("2\n3"); f.session.selectCell("sheet-1", {row: 2, col: 0});});
  f.choose("formula function sum");
  await waitFor(() => expect(f.session.snapshot().editing?.input).toBe("=SUM(A1:A2)"));
  expect(f.session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("recaptures format painting through the finder and cancels with Escape", async () => {
  const f = fixture(); f.choose("copy formatting paint style");
  await waitFor(() => expect(f.session.snapshot().formatPainter).not.toBeNull());
  await act(async () => {await f.session.selectCell("sheet-1", {row: 2, col: 2});});
  f.reopen(); f.choose("borders conditional formatting");
  await waitFor(() => expect(f.session.snapshot().formatPainter?.range.start).toEqual({row: 2, col: 2}));
  await act(async () => {await f.controller.handleGridKey({key: "Escape"});});
  expect(f.session.snapshot().formatPainter).toBeNull();
  expect(f.onError).not.toHaveBeenCalled(); f.dispose();
});

it("explains unavailable fill directions and rejects a reason for a command without messages", () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    const fill = () => getWorkbookCommandFinderItems(getWorkbookCommandCatalogReadModel(session.snapshot()).items, "en")
      .filter(item => ["fill-down", "fill-up", "fill-left", "fill-right"].includes(item.id)).map(({id, enabled, disabledReason}) => [id, enabled, disabledReason]);
    const singleCell = "Select the cells to fill, including the source cell.";
    expect(fill()).toEqual([["fill-down", false, singleCell], ["fill-up", false, singleCell], ["fill-left", false, singleCell], ["fill-right", false, singleCell]]);
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}]});
    const singleRow = "Select at least two rows to fill up or down.";
    expect(fill()).toEqual([["fill-down", false, singleRow], ["fill-up", false, singleRow], ["fill-left", true, undefined], ["fill-right", true, undefined]]);
    expect(getWorkbookDisabledReasonKey("workbook-color-themes", "pending")).toBe("colorThemes.pending");
    expect(getWorkbookDisabledReasonKey("fill-series", "singleCell")).toBe("fill.disabled.singleCell");
    expect(() => getWorkbookDisabledReasonKey("format-bold", "editing")).toThrow("Missing disabled-reason messages for command format-bold");
    expect(["paste-special", "paste-special-values", "paste-special-formula", "paste-special-formats", "paste-special-validation", "paste-special-column-width"]
      .map(id => getWorkbookDisabledReasonKey(id, "emptyClipboard"))).toEqual(Array(6).fill("pasteSpecial.disabled.emptyClipboard"));
    expect(() => getWorkbookDisabledReasonKey("paste-special-typo", "editing")).toThrow("Missing disabled-reason messages for command paste-special-typo");
  } finally {session.dispose();}
});

it("shows the exact Fill down disabled message in the rendered finder on a single cell and on merged cells", async () => {
  const f = fixture();
  try {
    const result = (): HTMLButtonElement => {
      fireEvent.change(f.view.getByRole("combobox"), {target: {value: "Fill down"}});
      const options = f.view.getAllByRole("option").filter(option => option.getAttribute("data-command-id") === "fill-down");
      expect(options).toHaveLength(1);
      return options[0] as HTMLButtonElement;
    };
    const singleCell = "Select the cells to fill, including the source cell.";
    expect([result().disabled, result().title, result().textContent]).toEqual([true, singleCell, `Fill down${singleCell}Ctrl+D`]);
    await act(async () => {
      expect((await f.session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
      f.session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 3}}]});
    });
    const merged = "Fill is unavailable on merged cells.";
    await waitFor(() => expect(result().title).toBe(merged));
    expect([result().disabled, result().textContent]).toEqual([true, `Fill down${merged}Ctrl+D`]);
  } finally {f.dispose();}
});
