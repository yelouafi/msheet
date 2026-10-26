// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookTextToColumnsDialog} from "../WorkbookTextToColumnsDialog";
afterEach(cleanup);

const previewRows = (view: ReturnType<typeof render>) => Array.from(view.getByTestId("text-to-columns-preview").querySelectorAll("tbody tr"))
  .map(row => Array.from(row.querySelectorAll("td")).map(cell => cell.textContent));

it("defaults to the sniffed delimiter and lets the select override it", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1,5;2,5"}, {row: 1, col: 0, input: "3,25;4,75"}]});
  session.goTo("A1:A2");
  const view = render(<WorkbookTextToColumnsDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    const select = view.getByTestId("text-to-columns-delimiter") as HTMLSelectElement;
    expect(select.value).toBe("semicolon");
    expect(previewRows(view)).toEqual([["1,5", "2,5"], ["3,25", "4,75"]]);
    expect(view.getByTestId("text-to-columns-output-range").textContent).toBe("Sheet1!A1:B2");
    fireEvent.change(select, {target: {value: "comma"}});
    expect(previewRows(view)).toEqual([["1", "5;2", "5"], ["3", "25;4", "75"]]);
    expect(view.getByTestId("text-to-columns-output-range").textContent).toBe("Sheet1!A1:C2");
  } finally {view.unmount(); session.dispose();}
});

it("selects the Pipe preset for pipe-separated cells", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "a|b|c"}, {row: 1, col: 0, input: "d|e|f"}]});
  session.goTo("A1:A2");
  const view = render(<WorkbookTextToColumnsDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    await waitFor(() => expect((view.getByTestId("text-to-columns-delimiter") as HTMLSelectElement).value).toBe("pipe"));
    expect(view.queryByTestId("text-to-columns-custom-delimiter")).toBeNull();
    expect(previewRows(view)).toEqual([["a", "b", "c"], ["d", "e", "f"]]);
  } finally {view.unmount(); session.dispose();}
});
