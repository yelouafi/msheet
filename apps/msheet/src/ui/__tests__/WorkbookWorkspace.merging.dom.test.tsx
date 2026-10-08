// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {CellCoord} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current merge tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current merge tests must not load the legacy store.");});
describe("current workspace merging", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const getActiveSheet = () => session.snapshot().workbook.sheet("sheet-1");
  const setSelection = (start: CellCoord, end: CellCoord) => session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const merge = () => session.execute({kind: "cells.merge", sheetId: "sheet-1", range: session.snapshot().selection.ranges[0], mode: "all", coveredContent: "discard"});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = within(container).getByTestId("workbook-grid"), event = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 30 + row * 24};
    fireEvent.pointerDown(grid, {...event, buttons: 1}); fireEvent.pointerUp(grid, {...event, buttons: 0});
  };
  const setCellInput = (row: number, col: number, input: string) => session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  it("activates the merge anchor when clicking a covered merged cell", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Merged");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      await merge();
    });

    clickCell(container, 0, 1);

    expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.snapshot().selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("toggles the merge toolbar button between merge and split modes", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    const mergeButton = toolbarTools(container).getByRole("button", { name: "Merge cells" });
    expect((mergeButton as HTMLButtonElement).disabled).toBe(false);
    expect(mergeButton.getAttribute("aria-pressed")).toBe("false");

    await user.click(mergeButton);

    await waitFor(() => {
      expect(getActiveSheet().merges["0,0"]).toBeDefined();
    });

    const splitButton = within(container).getByRole("button", { name: "Split merged cells in selection" });
    expect(splitButton.getAttribute("aria-pressed")).toBe("true");

    await user.click(splitButton);

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({});
    });

    expect((toolbarTools(container).getByRole("button", { name: "Merge cells" }) as HTMLButtonElement).disabled).toBe(false);
  });

  it("merges the selection horizontally from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    const options = toolbarTools(container).getByLabelText("Merge options");
    expect((within(options).getByRole("option", {name: "Merge horizontally"}) as HTMLOptionElement).disabled).toBe(false);
    await user.selectOptions(options, "horizontal");

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({
        "0,0": {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        },
        "1,0": {
          start: { row: 1, col: 0 },
          end: { row: 1, col: 1 },
        },
      });
    });
    expect(session.snapshot().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("merges the selection vertically from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.selectOptions(toolbarTools(container).getByLabelText("Merge options"), "vertical");

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({
        "0,0": {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 0 },
        },
        "0,1": {
          start: { row: 0, col: 1 },
          end: { row: 1, col: 1 },
        },
      });
    });
    expect(session.snapshot().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

});
