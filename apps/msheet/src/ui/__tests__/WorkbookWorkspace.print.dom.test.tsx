// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {createWorkbookSession, createWorkbookPrintSettingsCommand, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Print menus must not load the legacy store.");});

describe("current workspace print menus", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {
    const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})},
      {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
    vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
    session = createWorkbookSession({rows: 50, cols: 20}, onError);
    controller = new WorkbookInteractionController(session, onError);
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled();
    vi.restoreAllMocks(); onError.mockClear(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} />);
  const select = (start: {row: number; col: number}, end: {row: number; col: number}) =>
    session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const settings = () => session.snapshot().workbook.sheet("sheet-1").printSettings;
  function openPageSetupSubmenu(container: HTMLElement, name: string) {
    fireEvent.click(within(container).getByRole("menuitem", {name: "File"}));
    fireEvent.click(within(container).getByRole("menuitem", {name: "Page setup"}), {detail: 1});
    fireEvent.click(within(within(document.body).getByRole("menu", {name: "Page setup"})).getByRole("menuitem", {name}), {detail: 1});
    return within(document.body).getByRole("menu", {name});
  }
  it("contains print-preview focus and restores the grid for File > Print and Ctrl+P", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("menuitem", { name: "File" }));
    await user.click(within(container).getByRole("menuitem", { name: /^Print/ }));
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    const closeButton = within(dialog).getByRole("button", { name: "Close print preview" });
    await waitFor(() => expect(document.activeElement).toBe(closeButton));

    const focusable = Array.from(dialog.querySelectorAll<HTMLElement>([
      "button:not([disabled])",
      "input:not([disabled])",
      "select:not([disabled])",
      "textarea:not([disabled])",
    ].join(",")));
    const lastControl = focusable[focusable.length - 1]!;
    lastControl.focus();
    await user.tab();
    expect(document.activeElement).toBe(closeButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(lastControl);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
      expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid"));
    });

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const reopened = within(container).getByRole("dialog", { name: "Print preview" });
    await waitFor(() => {
      expect(document.activeElement).toBe(
        within(reopened).getByRole("button", { name: "Close print preview" }),
      );
    });
  });

  it("restores the current grid when document-level printing has no focused opener", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    act(() => {if (document.activeElement instanceof HTMLElement) document.activeElement.blur();});
    expect(document.activeElement).toBe(document.body);
    fireEvent.keyDown(document, {key: "p", ctrlKey: true});
    const dialog = within(container).getByRole("dialog", {name: "Print preview"});
    await waitFor(() => expect(document.activeElement).toBe(within(dialog).getByRole("button", {name: "Close print preview"})));
    await user.keyboard("{Escape}");
    await waitFor(() => expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid")));
  });

  it("keeps print preview usable without treating frozen panes as repeating titles", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
        {row: 0, col: 0, input: "Frozen header"}, {row: 1, col: 1, input: "Printable body"},
      ]})).status).toBe("committed");
      select({row: 1, col: 1}, {row: 1, col: 1});
      expect((await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1})).status).toBe("committed");
    });
    expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 1, frozenColumns: 1});

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    expect(within(dialog).getAllByText("Frozen header")).toHaveLength(1);
    expect(within(dialog).getAllByText("Printable body")).toHaveLength(1);
    expect(within(dialog).getByTestId("repeat-title-rows-reference").textContent).toBe("None");
    expect(within(dialog).getByTestId("repeat-title-columns-reference").textContent).toBe("None");

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
    });
  });

  it("shares print-area commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => {
      select(
        { row: 1, col: 1 },
        { row: 3, col: 2 },
      );
    });

    let printAreaMenu = openPageSetupSubmenu(container, "Print area");
    const setPrintArea = within(printAreaMenu).getByRole("menuitem", { name: "Set print area" });
    expect(setPrintArea.getAttribute("data-command-id")).toBe("set-print-area-from-selection");
    await user.click(setPrintArea);
    expect(settings()?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 3, col: 2 } },
    ]);

    printAreaMenu = openPageSetupSubmenu(container, "Print area");
    await user.click(within(printAreaMenu).getByRole("menuitem", { name: "Clear print area" }));
    expect(settings()?.printArea).toBeUndefined();
  });

  it("shares manual page-break commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => {
      select(
        { row: 2, col: 2 },
        { row: 2, col: 2 },
      );
    });

    let pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertRowBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert row break",
    });
    expect(insertRowBreak.getAttribute("data-command-id")).toBe("add-row-page-break");
    await user.click(insertRowBreak);

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertColumnBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert column break",
    });
    expect(insertColumnBreak.getAttribute("data-command-id")).toBe("add-column-page-break");
    await user.click(insertColumnBreak);
    expect(settings()).toMatchObject({
      manualRowBreaks: [2],
      manualColumnBreaks: [2],
    });

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const clearPageBreaks = within(pageBreakMenu).getByRole("menuitem", {
      name: "Clear page breaks",
    });
    expect(clearPageBreaks.getAttribute("data-command-id")).toBe("clear-page-breaks");
    await user.click(clearPageBreaks);
    expect(settings()?.manualRowBreaks)
      .toBeUndefined();
    expect(settings()?.manualColumnBreaks)
      .toBeUndefined();
  });

  it("shares repeating-title commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    act(() => {
      select(
        { row: 0, col: 0 },
        { row: 1, col: 2 },
      );
    });

    let titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setRows = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected rows",
    });
    expect(setRows.getAttribute("data-command-id")).toBe("set-repeat-title-rows");
    await user.click(setRows);

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setColumns = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected columns",
    });
    expect(setColumns.getAttribute("data-command-id")).toBe("set-repeat-title-columns");
    await user.click(setColumns);
    expect(settings()).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 2 },
    });

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const clearTitles = within(titlesMenu).getByRole("menuitem", {
      name: "Clear repeating titles",
    });
    expect(clearTitles.getAttribute("data-command-id")).toBe("clear-repeat-titles");
    await user.click(clearTitles);
    expect(settings()?.repeatRows)
      .toBeUndefined();
    expect(settings()?.repeatColumns)
      .toBeUndefined();
  });

  it("shares the clear header/footer command between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {
      expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {
        kind: "setHeaderFooterField", location: "footer", alignment: "center", field: {kind: "page-number"},
      }))).status).toBe("committed");
    });

    const headerFooterMenu = openPageSetupSubmenu(container, "Headers and footers");
    const clear = within(headerFooterMenu).getByRole("menuitem", {
      name: "Clear headers and footers",
    });
    expect(clear.getAttribute("data-command-id")).toBe("clear-headers-footers");
    await user.click(clear);
    expect(settings()?.headerFooter)
      .toBeUndefined();
  });

  it("renders a sheet-wide centre-across text box through a narrower print-area clip", async () => {
    await act(async () => {
      expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "RUN TITLE"}]})).status).toBe("committed");
      expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: Array.from({length: 8}, (_, col) =>
        ({row: 0, col, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
      expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
        margins: {kind: "custom", topMm: 0, leftMm: 0, bottomMm: 0, rightMm: 0}, scaling: {kind: "actual"},
        printGridlines: true, printArea: [{start: {row: 0, col: 0}, end: {row: 0, col: 3}}],
      }}))).status).toBe("committed");
    });
    const {container} = mount();
    fireEvent.keyDown(document, {key: "p", ctrlKey: true});
    const dialog = within(container).getByRole("dialog", {name: "Print preview"});
    const clips = within(dialog).getAllByTestId("print-cell-text-clip");
    expect(clips).toHaveLength(1);
    const texts = within(dialog).getAllByTestId("print-cell-text");
    expect(texts).toHaveLength(1);
    const clip = clips[0] as HTMLElement, text = texts[0] as HTMLElement;
    expect(text.textContent).toBe("RUN TITLE");
    expect(Number(parseFloat(text.style.width).toFixed(6))).toBe(211.666667);
    expect(Number(parseFloat(clip.style.width).toFixed(6))).toBe(105.833333);
    expect(text.style.left).toBe("0mm");
    expect(text.style.justifyContent).toBe("center");
    expect(clip.classList.contains("overflow-hidden")).toBe(true);
  });

});
