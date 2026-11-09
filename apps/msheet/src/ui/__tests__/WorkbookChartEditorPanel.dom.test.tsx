// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookChartEditorPanel} from "../WorkbookChartEditorPanel";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

async function fixture(title: string) {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {title}}});
  session.selectSheetObject("object-1");
  return session;
}
it("replaces a workbook with the same chart ID without reading or editing its retired session", async () => {
  const first = await fixture("First"), second = await fixture("Second"), onClose = vi.fn(), returnFocusToGrid = vi.fn();
  const readFirst = vi.fn(first.snapshot), hostFirst = {...first, snapshot: readFirst};
  const view = render(<WorkbookChartEditorPanel session={hostFirst} objectId="object-1" onClose={onClose} returnFocusToGrid={returnFocusToGrid} />);
  await waitFor(() => expect((view.getByTestId("chart-editor-title-input") as HTMLInputElement).value).toBe("First"));
  const original = first.snapshot().workbook.document();
  // Retired hosts may no longer permit reads; cleanup already tolerates disposal.
  readFirst.mockImplementation(() => {throw new Error("Retired workbook");});
  view.rerender(<WorkbookChartEditorPanel session={second} objectId="object-1" onClose={onClose} returnFocusToGrid={returnFocusToGrid} />);
  await waitFor(() => expect((view.getByTestId("chart-editor-title-input") as HTMLInputElement).value).toBe("Second"));
  const title = view.getByTestId("chart-editor-title-input");
  fireEvent.change(title, {target: {value: "Updated second"}}); fireEvent.blur(title);
  await waitFor(() => expect(second.snapshot().workbook.object("object-1")?.chart?.title).toBe("Updated second"));
  readFirst.mockImplementation(first.snapshot);
  expect(first.snapshot().workbook.document()).toEqual(original);
  expect(onClose).not.toHaveBeenCalled();
  view.unmount(); first.dispose(); second.dispose();
});

it("applies a custom series color before remembering it and restores both through history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}}}});
  session.selectSheetObject("object-1");
  const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" onClose={() => {}} returnFocusToGrid={() => {}} />);
  await waitFor(() => expect(view.getByTestId("chart-editor-series-toggle-0")).toBeTruthy());
  fireEvent.click(view.getByTestId("chart-editor-series-toggle-0"));
  fireEvent.click(view.getByRole("button", {name: "Sales fill color"}));
  const before = session.snapshot().workbook.document();
  fireEvent.change(view.getByTestId("chart-series-fill-color-more-input-0"), {target: {value: "#ff8800"}});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.chart?.series?.[0]?.style?.fill?.color).toBe("#ff8800"));
  await waitFor(() => expect(session.snapshot().workbook.document().customColors).toContain("#ff8800"));
  expect(view.queryByRole("alert")).toBeNull();
  const after = session.snapshot().workbook.document();
  await session.undo();
  expect(session.snapshot().workbook.object("object-1")?.chart?.series?.[0]?.style?.fill?.color).toBe("#ff8800");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  view.unmount(); session.dispose();
});

it("keeps a rejected whole chart source draft and shows the localized reason", async () => {
  const session = await fixture("Whole reference");
  const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" displayLanguage="fr" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    // A sourceless chart opens its range picker; return to the text field.
    session.cancelReferencePick();
    const input = await view.findByTestId("chart-editor-source-range-input");
    fireEvent.change(input, {target: {value: "Sheet1!C:C"}});
    fireEvent.keyDown(input, {key: "Enter"});
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Les lignes ou colonnes entières ne sont pas encore prises en charge ici."));
    expect((input as HTMLInputElement).value).toBe("Sheet1!C:C");
    expect(session.snapshot().workbook.object("object-1")?.chart?.source).toBeUndefined();
    expect(session.snapshot().workbook.objects("sheet-1")).toHaveLength(1);
  } finally {view.unmount(); session.dispose();}
});

async function sourceFixture() {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}}}});
  session.selectSheetObject("object-1");
  return session;
}

it.each(["category", "series"])("retains the whole %s reference draft with its localized rejection", async field => {
  const session = await sourceFixture();
  const before = session.snapshot().workbook.document();
  const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" displayLanguage="fr" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    await view.findByTestId("chart-editor-series-toggle-0");
    if (field === "series") fireEvent.click(view.getByTestId("chart-editor-series-toggle-0"));
    const input = view.getByTestId(field === "category" ? "chart-editor-category-range-input" : "chart-editor-series-values-0") as HTMLInputElement;
    fireEvent.change(input, {target: {value: "Sheet1!C:C"}});
    fireEvent.keyDown(input, {key: "Enter"});
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Les lignes ou colonnes entières ne sont pas encore prises en charge ici."));
    expect(input.value).toBe("Sheet1!C:C");
    expect(input.getAttribute("aria-invalid")).toBe("true");
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.objects("sheet-1")).toHaveLength(1);
  } finally {view.unmount(); session.dispose();}
});

it("marks the series name invalid only when it displays an error", async () => {
  const session = await sourceFixture();
  const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    fireEvent.click(await view.findByTestId("chart-editor-series-toggle-0"));
    fireEvent.click(view.getByTestId("chart-editor-series-name-pick-0"));
    act(() => session.goTo("B2:C3"));
    fireEvent.click(view.getByTestId("chart-editor-series-name-pick-0"));
    await waitFor(() => expect(session.snapshot().referencePick).toBeNull());
    const input = view.getByTestId("chart-editor-series-name-0");
    expect(view.queryByTestId("chart-editor-series-name-0-error")).toBeNull();
    expect(input.getAttribute("aria-invalid")).not.toBe("true");
    expect((input as HTMLInputElement).value).toBe("Sales");
    expect(session.snapshot().workbook.object("object-1")?.chart?.series).toBeUndefined();
  } finally {view.unmount(); session.dispose();}
});

it("disables whole named chart choices with the localized reason", async () => {
  const session = await sourceFixture();
  try {
    expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Data", reference: "C:C", scope: {kind: "workbook"}})).toMatchObject({ok: true});
    expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Finite", reference: "A1:B3", scope: {kind: "workbook"}})).toMatchObject({ok: true});
    const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    try {
      const kind = await view.findByTestId("chart-editor-source-kind-select");
      fireEvent.change(kind, {target: {value: "namedRange"}});
      await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.chart?.source).toMatchObject({kind: "namedRange", name: "Finite"}));
      const choices = view.getByTestId("chart-editor-source-named-range-select") as HTMLSelectElement;
      expect(choices.options).toHaveLength(2);
      expect(choices.options[0].textContent).toBe("Data · Sheet1 · Entire rows or columns are not supported here yet.");
      expect(choices.options[0].disabled).toBe(true);
      expect(choices.options[1].value).toBe("Finite");
      expect(choices.options[1].disabled).toBe(false);
      expect(view.queryByRole("alert")).toBeNull();
      expect(session.snapshot().workbook.chartData("object-1")?.series).toHaveLength(1);
    } finally {view.unmount();}
  } finally {session.dispose();}
});
