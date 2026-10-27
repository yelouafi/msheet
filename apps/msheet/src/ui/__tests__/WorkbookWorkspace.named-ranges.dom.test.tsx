// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, getWorkbookNamedRangeManagerReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord} from "@msheet/core";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current name tests must not load the legacy store.");});
describe("current workspace named range manager", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: "en" | "fr";
  let view: ReturnType<typeof render> | undefined;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); displayLanguage = "en"; view = undefined; session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const element = () => <WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />;
  const mount = () => (view = render(element()));
  const setDisplayLanguage = (language: "en" | "fr") => {displayLanguage = language; view?.rerender(element());};
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveSheet = (sheetId: string) => session.activateSheet(sheetId);
  const getNameBoxInput = (container: HTMLElement) => within(container).getByRole("textbox", {name: "Name box"}) as HTMLInputElement;
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  it("assigns a workbook name from the name box for the current rectangular selection", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const nameBox = getNameBoxInput(container);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      expect(session.copySelection().status).toBe("copied");
    });

    expect(nameBox.value).toBe("A1:B2");

    const before = session.snapshot();
    expect(before.clipboardOverlayVisible).toBe(true);
    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales");
    expect(nameBox.value).toBe("Sales");
    await user.type(nameBox, "{Enter}");

    await waitFor(() => {
      expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("Sales")]).toMatchObject({
        name: "Sales",
        sheetId: session.snapshot().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      });
    });
    expect(nameBox.value).toBe("Sales");
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(before.clipboard);

    act(() => {
      setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });
    expect(nameBox.value).toBe("Sales");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("selects an existing workbook name from the name box on the same sheet", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const nameBox = getNameBoxInput(container);

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales{Enter}");

    await waitFor(() => {
      expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("Sales")]).toMatchObject({
        name: "Sales",
        sheetId: session.snapshot().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      });
    });

    act(() => {
      setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");
    const before = session.snapshot();

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales{Enter}");

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("Sales")]).toMatchObject({
      name: "Sales",
      sheetId: session.snapshot().activeSheetId,
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    });
    expect(nameBox.value).toBe("Sales");
    expect(nameBox.getAttribute("aria-invalid")).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("selects an existing workbook name from the name box across sheets", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const nameBox = getNameBoxInput(container);

    const targetSheetId = "sheet-2";
    await act(async () => {
      await execute({kind: "sheet.create", name: "Input"});
      setActiveSheet(targetSheetId);
      setSelection({row: 1, col: 1}, {row: 2, col: 2});
      await execute({kind: "name.setRange", sheetId: targetSheetId, name: "Budget", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
      setActiveSheet("sheet-1");
      setActiveCell({row: 4, col: 4});
    });
    const before = session.snapshot();

    expect(session.snapshot().activeSheetId).not.toBe(targetSheetId);
    expect(nameBox.value).toBe("E5");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Budget{Enter}");

    await waitFor(() => {
      expect(session.snapshot().activeSheetId).toBe(targetSheetId);
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
      });
    });
    expect(nameBox.value).toBe("Budget");
    expect(nameBox.getAttribute("aria-invalid")).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("goes to a cell reference from the name box without defining a workbook name", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const nameBox = getNameBoxInput(container);

    const before = session.snapshot();
    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "C4{Enter}");

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 3, col: 2 },
        ranges: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }],
      });
    });
    expect(session.snapshot().workbook.namedRanges.C4).toBeUndefined();
    expect(nameBox.value).toBe("C4");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  const openManager = async (container: HTMLElement, user: ReturnType<typeof userEvent.setup>) => {
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Named range manager…" }));
    return within(document.body).findByRole("complementary", { name: "Named range manager" });
  };
  const idle = (panel: HTMLElement) => waitFor(() => expect(within(panel).getByTestId("named-range-panel-form").querySelector("fieldset")?.disabled).toBe(false));

  it("shares the named-range manager across Data, command finder, panel commands, and history", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    act(() => setSelection({ row: 1, col: 1 }, { row: 2, col: 2 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const managerCommand = within(dataMenu).getByRole("menuitem", {
      name: "Named range manager…",
    });
    expect(managerCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(managerCommand);

    const panel = await within(document.body).findByRole("complementary", { name: "Named range manager" });
    expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0);
    const nameInput = within(panel).getByTestId("named-range-name") as HTMLInputElement;
    const referenceInput = within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    const scopeInput = within(panel).getByTestId("named-range-scope") as HTMLSelectElement;
    const commentInput = within(panel).getByTestId("named-range-comment") as HTMLTextAreaElement;
    expect(referenceInput.value).toBe("='Sheet1'!$B$2:$C$3");
    expect(scopeInput.disabled).toBe(false);
    await user.type(nameInput, "LocalBlock");
    await user.type(commentInput, "Planning block");
    await user.selectOptions(scopeInput, `worksheet:${sheetId}`);
    await user.click(within(panel).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0]).toMatchObject({
        name: "LocalBlock",
        reference: "='Sheet1'!$B$2:$C$3",
        scope: { kind: "worksheet", sheetId },
        comment: "Planning block",
      });
      expect(within(panel).getAllByTestId("named-range-row").map(row => row.textContent)).toEqual(["LocalBlock='Sheet1'!$B$2:$C$3Sheet1"]);
      expect((within(panel).getByTestId("named-range-scope") as HTMLSelectElement).disabled).toBe(true);
    });

    const savedReference = within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    await user.clear(savedReference);
    await user.type(savedReference, "='Sheet1'!$D$4");
    await user.click(within(panel).getByTestId("named-range-save"));
    await waitFor(() => {
      expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0]?.reference)
        .toBe("='Sheet1'!$D$4");
    });

    act(() => { session.copySelection(); });
    const copiedBeforeNavigation = session.snapshot().clipboard;
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    await user.click(within(panel).getByTestId("named-range-navigate"));
    await waitFor(() => {
      expect(session.snapshot().clipboardOverlayVisible).toBe(false);
      expect(session.snapshot().clipboard).toBe(copiedBeforeNavigation);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 3, col: 3 });
      expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid"));
    });
    // A panel: Go to keeps it open beside the grid.
    expect(within(document.body).getByRole("complementary", { name: "Named range manager" })).toBe(panel);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "named range manager");
    const finderCommand = within(finder).getByRole("option", { name: /Named range manager/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(finderCommand);
    expect(within(document.body).getByRole("complementary", { name: "Named range manager" })).toBe(panel);
    await user.click(within(panel).getByRole("button", { name: "Delete" }));
    await waitFor(() => expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items).toEqual([]));

    await act(async () => {await session.undo();});
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0]?.name)
      .toBe("LocalBlock");
    await act(async () => {await session.redo();});
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items).toEqual([]);
  });

  it("audits, filters, sorts and deletes defined and table names", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 1, col: 0, input: "East"}]});
      await execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, name: "SalesTable"});
      await execute({kind: "name.setFormula", sheetId, baseCell: {row: 0, col: 0}, name: "TaxRate", refersTo: "=0.2", comment: "FY26 planning rate"});
      await execute({kind: "name.setRange", sheetId, name: "FirstName", start: {row: 0, col: 0}, end: {row: 0, col: 0}});
      await execute({kind: "name.setRange", sheetId, name: "SecondName", start: {row: 1, col: 0}, end: {row: 1, col: 0}});
    });

    const panel = await openManager(container, user);
    const rows = () => within(panel).getAllByTestId("named-range-row").map(row => row.firstElementChild?.textContent);
    expect(rows()).toEqual(["FirstName", "SalesTable", "SecondName", "TaxRate"]);
    const filter = within(panel).getByTestId("named-range-filter");

    await user.selectOptions(filter, "tables");
    expect(rows()).toEqual(["SalesTable"]);
    await user.click(within(panel).getByRole("option", {name: /SalesTable/}));
    expect(within(panel).getByText(
      "You can rename this table here; its range is managed from the table tools.",
    )).toBeTruthy();
    // A range value has no scalar preview: the field is empty with a placeholder, not "{...}".
    expect((within(panel).getByTestId("named-range-value") as HTMLInputElement).value).toBe("");
    expect((within(panel).getByTestId("named-range-value") as HTMLInputElement).placeholder).toBe("Multiple cells");
    expect((within(panel).getByTestId("named-range-name") as HTMLInputElement).disabled).toBe(false);
    expect((within(panel).getByTestId("named-range-reference") as HTMLInputElement).disabled).toBe(true);
    await user.clear(within(panel).getByTestId("named-range-name"));
    await user.type(within(panel).getByTestId("named-range-name"), "RevenueTable");
    await user.click(within(panel).getByTestId("named-range-save"));
    await waitFor(() => expect(Object.values(session.snapshot().workbook.tables).map(table => table.name)).toEqual(["RevenueTable"]));
    await idle(panel);

    await user.selectOptions(filter, "defined");
    expect(rows()).toEqual(["FirstName", "SecondName", "TaxRate"]);
    await user.click(within(panel).getByRole("option", {name: /TaxRate/}));
    expect((within(panel).getByTestId("named-range-value") as HTMLInputElement).value).toBe("0.2");
    expect((within(panel).getByTestId("named-range-comment") as HTMLTextAreaElement).value).toBe("FY26 planning rate");
    // Sorting comes from the session read model: by value, then descending.
    await user.selectOptions(within(panel).getByTestId("named-range-sort"), "value");
    expect(rows()).toEqual(["TaxRate", "SecondName", "FirstName"]);
    await user.click(within(panel).getByRole("button", {name: "Sort descending"}));
    expect(within(panel).getByRole("button", {name: "Sort descending"}).getAttribute("aria-pressed")).toBe("true");
    expect(rows()).toEqual(["FirstName", "SecondName", "TaxRate"]);

    await user.click(within(panel).getByRole("option", {name: /SecondName/}));
    const beforeDelete = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
    await user.click(within(panel).getByRole("button", { name: "Delete" }));
    await waitFor(() => expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("SecondName")]).toBeUndefined());
    expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("FirstName")]).toBeTruthy();
    // The next name in the list is shown.
    await waitFor(() => expect((within(panel).getByTestId("named-range-name") as HTMLInputElement).value).toBe("TaxRate"));
    const afterDelete = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(beforeDelete);
    expect(rows()).toEqual(["FirstName", "SecondName", "TaxRate"]);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(afterDelete);
  });

  it("drafts a cross-sheet named-range reference until Done and restores on Done, Cancel, or Escape", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const originalSheetId = session.snapshot().activeSheetId;
    let sourceSheetId = "";
    await act(async () => {
      await session.createSheet("Sheet2");
      sourceSheetId = session.snapshot().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
    const panel = await openManager(container, user);
    const reference = () => within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    await user.click(within(panel).getByTestId("named-range-reference-pick"));
    expect(reference().getAttribute("data-picking")).toBe("true");

    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => expect(reference().value).toBe("='Sheet2'!$D$4:$E$5"));
    await act(async () => {
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });
    await waitFor(() => expect(reference().value).toBe("='Sheet1'!$B$2:$C$3"));
    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => expect(reference().value).toBe("='Sheet2'!$D$4:$E$5"));
    fireEvent.mouseUp(document.body);
    expect(reference().getAttribute("data-picking")).toBe("true");
    expect(session.snapshot().activeSheetId).toBe(sourceSheetId);

    await user.click(within(panel).getByTestId("named-range-reference-done"));
    await waitFor(() => {
      expect(reference().getAttribute("data-picking")).toBe("false");
      expect(reference().value).toBe("='Sheet2'!$D$4:$E$5");
      expect(session.snapshot().activeSheetId).toBe(originalSheetId);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.click(within(panel).getByTestId("named-range-reference-pick"));
    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 5, col: 5 }, { row: 6, col: 6 });
    });
    await waitFor(() => expect(reference().value).toBe("='Sheet2'!$F$6:$G$7"));
    await user.click(within(panel).getByTestId("named-range-reference-cancel"));
    await waitFor(() => {
      expect(reference().value).toBe("='Sheet2'!$D$4:$E$5");
      expect(session.snapshot().activeSheetId).toBe(originalSheetId);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.click(within(panel).getByTestId("named-range-reference-pick"));
    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 7, col: 7 }, { row: 7, col: 7 });
    });
    await waitFor(() => expect(reference().value).toBe("='Sheet2'!$H$8"));
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(reference().value).toBe("='Sheet2'!$D$4:$E$5");
      expect(session.snapshot().activeSheetId).toBe(originalSheetId);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });
    // The pick's Escape belongs to the pick: the panel and its draft stay.
    expect(within(document.body).getByRole("complementary", { name: "Named range manager" })).toBe(panel);

    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth);
    await user.type(within(panel).getByTestId("named-range-name"), "PickedBlock");
    await user.click(within(panel).getByTestId("named-range-save"));
    await waitFor(() => expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0]).toMatchObject({
      name: "PickedBlock",
      reference: "='Sheet2'!$D$4:$E$5",
    }));
  });

  it("restores the pre-pick selection when the named-range manager unmounts", async () => {
    const user = userEvent.setup();
    const { container, unmount } = mount();
    const originalSheetId = session.snapshot().activeSheetId;
    let sourceSheetId = "";
    await act(async () => {
      await session.createSheet("Sheet2");
      sourceSheetId = session.snapshot().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    const panel = await openManager(container, user);
    await user.click(within(panel).getByTestId("named-range-reference-pick"));
    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 4, col: 4 }, { row: 5, col: 5 });
    });

    unmount();
    // The pick field cancels after a microtask (it ignores StrictMode's synchronous effect replay).
    await act(async () => {});

    expect(session.snapshot()).toMatchObject({
      activeSheetId: originalSheetId,
      selection: {
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
      },
    });
  });

  it("renders named-range validation errors in the active display language", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const panel = await openManager(container, user);

    act(() => setDisplayLanguage("fr"));
    await user.type(within(panel).getByTestId("named-range-name"), "RC");
    await user.click(within(panel).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(within(panel).getByTestId("named-range-error").textContent)
        .toContain("Utilisez un nom commençant par une lettre");
      expect(within(panel).getByTestId("named-range-name").getAttribute("aria-invalid"))
        .toBe("true");
    });
    expect(session.snapshot().workbook.namedRanges).toEqual({});
  });

  it("keeps generated named ranges inspectable while disabling mutation controls", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
        {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "20"},
        {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "30"},
      ]});
      await execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 4},
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
      const range = session.snapshot().workbook.pivotReports()[0].range;
      if (!range) throw Error("Expected a generated report range");
      setSelection(range.start, range.end);
      expect(await session.commitNameBoxValue("PivotReport")).toMatchObject({ok: true, mode: "defineNamedRange"});
    });

    const panel = await openManager(container, user);
    const nameInput = within(panel).getByTestId("named-range-name") as HTMLInputElement;
    const scopeInput = within(panel).getByTestId("named-range-scope") as HTMLSelectElement;
    const referenceInput = within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    const referencePickButton = within(panel).getByTestId("named-range-reference-pick") as HTMLButtonElement;
    const deleteButton = within(panel).getByRole("button", { name: "Delete" }) as HTMLButtonElement;
    const saveButton = within(panel).getByTestId("named-range-save") as HTMLButtonElement;
    const navigateButton = within(panel).getByTestId("named-range-navigate") as HTMLButtonElement;

    expect(nameInput.value).toBe("PivotReport");
    expect(nameInput.disabled).toBe(true);
    expect(scopeInput.disabled).toBe(true);
    expect(referenceInput.disabled).toBe(true);
    expect(referencePickButton.disabled).toBe(true);
    expect(referencePickButton.getAttribute("aria-pressed")).toBe("false");
    expect(referenceInput.parentElement?.className).toContain("bg-surface-muted");
    expect(referenceInput.parentElement?.className).not.toMatch(/\bbg-surface\b(?!-)/);
    expect(deleteButton.disabled).toBe(true);
    expect(saveButton.disabled).toBe(true);
    expect(navigateButton.disabled).toBe(false);
    expect(within(panel).getByText(
      "This name is managed by a generated report and cannot be edited here.",
    )).toBeTruthy();
  });
});
