// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session/runtime";
import { createWorkbookCheckboxOverlays, createWorkbookGridWindowInput, createWorkbookGridWindow } from "@msheet/renderer";
import {WorkbookCheckboxOverlay} from "../WorkbookCheckboxOverlay";
vi.mock("@msheet/workbook", () => {throw Error("Checkbox overlays must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Checkbox overlays must not load the legacy store.");});
afterEach(() => {cleanup(); vi.clearAllMocks();});
it("renders pane-local controls and dispatches their replacement command without legacy interaction", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", coord = {row: 0, col: 0};
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: coord, end: coord}],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  const input = createWorkbookGridWindowInput(session.snapshot());
  const transaction = createWorkbookGridWindow(session.snapshot(), {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}, {
    splitPane: {preference: {verticalRatio: 0.5}, activePaneId: "right", scrolls: {left: {scrollLeft: 0, scrollTop: 0}, right: {scrollLeft: 0, scrollTop: 0}}}}).renderTransaction;
  const models = () => createWorkbookCheckboxOverlays(session.snapshot(), input.layout, transaction);
  const dispatch = vi.fn((command: ReturnType<typeof models>[number]["readModel"]["toggleCommand"]) => {void session.execute(command);});
  const parentPointer = vi.fn(), parentClick = vi.fn();
  const view = () => <div onPointerDown={parentPointer} onClick={parentClick}><WorkbookCheckboxOverlay models={models()} displayLanguage="en" dispatchCommand={dispatch} /></div>;
  const {container, rerender} = render(view());
  const buttons = within(container).getAllByRole("checkbox");
  expect(buttons).toHaveLength(2);
  expect(buttons[0].getAttribute("aria-checked")).toBe("false");
  expect((buttons[1].parentElement as HTMLElement).style.left).toBe(`${models()[1].paneRect.left}px`);
  const before = session.snapshot();
  fireEvent.pointerDown(buttons[1]); fireEvent.click(buttons[1]);
  await waitFor(() => expect(session.snapshot().workbook.cell(sheetId, coord)?.value).toBe(true));
  expect(dispatch).toHaveBeenCalledWith(models()[0].readModel.toggleCommand);
  expect(parentPointer).not.toHaveBeenCalled(); expect(parentClick).not.toHaveBeenCalled();
  rerender(view());
  expect(within(container).getAllByRole("checkbox").every(button => button.getAttribute("aria-checked") === "true")).toBe(true);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  const after = session.snapshot().workbook.document();
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  rerender(view());
  expect(within(container).getAllByRole("checkbox").every(button => button.getAttribute("aria-checked") === "false")).toBe(true);
  await act(async () => {await session.redo();});
  expect(session.snapshot().workbook.document()).toEqual(after);
  rerender(view());
  expect(within(container).getAllByRole("checkbox").every(button => button.getAttribute("aria-checked") === "true")).toBe(true);
  session.dispose();
});
