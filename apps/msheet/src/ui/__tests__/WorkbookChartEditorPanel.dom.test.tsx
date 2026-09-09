// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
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
