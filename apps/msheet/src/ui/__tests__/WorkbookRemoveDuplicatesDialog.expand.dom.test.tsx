// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookRemoveDuplicatesDialog} from "../WorkbookRemoveDuplicatesDialog";
afterEach(cleanup);

const data = "Name\tQty\tCode\nTea\t2\tA\nCoffee\t3\tB\nTea\t2\tA\nMilk\t1\tA";
const checkboxNames = (dialog: {getAllByRole(role: "checkbox"): HTMLElement[]}) => dialog.getAllByRole("checkbox").map(box => box.closest("label")?.textContent);

it("offers expanding a narrower selection, expanded by default, and resets columns and headers when toggled", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText(data); session.goTo("C2:C5");
    const view = render(<WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    const dialog = within(view.getByRole("dialog")), expand = dialog.getByRole("checkbox", {name: "Expand the selection to A1:C5"}) as HTMLInputElement;
    await waitFor(() => expect(document.activeElement).toBe(expand));
    expect(expand.checked).toBe(true);
    expect(dialog.getByText("Remove duplicate rows from A1:C5. The first matching row is kept.")).toBeTruthy();
    expect(checkboxNames(dialog)).toEqual(["Expand the selection to A1:C5", "My data has headers", "Name", "Qty", "Code"]);
    fireEvent.click(dialog.getByRole("checkbox", {name: "Qty"}));
    fireEvent.click(dialog.getByRole("checkbox", {name: "My data has headers"}));

    fireEvent.click(expand);
    expect(expand.checked).toBe(false);
    expect(dialog.getByText("Remove duplicate rows from C2:C5. The first matching row is kept.")).toBeTruthy();
    // C2:C5 is all text: headers default on again, with its one column checked.
    expect(checkboxNames(dialog)).toEqual(["Expand the selection to A1:C5", "My data has headers", "A"]);
    expect((dialog.getByRole("checkbox", {name: "My data has headers"}) as HTMLInputElement).checked).toBe(true);
    expect((dialog.getByRole("checkbox", {name: "A"}) as HTMLInputElement).checked).toBe(true);

    fireEvent.click(expand);
    expect((dialog.getByRole("checkbox", {name: "Qty"}) as HTMLInputElement).checked).toBe(true);
    fireEvent.click(dialog.getByRole("button", {name: "OK"}));
    await waitFor(() => expect(dialog.getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 3."));
    expect(["Name", "Tea", "Coffee", "Milk", ""].map((_, row) => session.snapshot().workbook.cell("sheet-1", {row, col: 0})?.input ?? ""))
      .toEqual(["Name", "Tea", "Coffee", "Milk", ""]);
  } finally {session.dispose();}
});

it("shows no expand prompt when the selection already is its region, and unchecks headers for a mixed first row", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Name\t2026\nTea\t2\nTea\t2"); session.goTo("A1:B3");
    const view = render(<WorkbookRemoveDuplicatesDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    const dialog = within(view.getByRole("dialog"));
    expect(dialog.queryByTestId("remove-duplicates-expand")).toBeNull();
    const headers = dialog.getByRole("checkbox", {name: "My data has headers"}) as HTMLInputElement;
    await waitFor(() => expect(document.activeElement).toBe(headers));
    expect(headers.checked).toBe(false);
    expect(checkboxNames(dialog)).toEqual(["My data has headers", "Column A", "Column B"]);
  } finally {session.dispose();}
});
