// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookDelimitedTextControls} from "./delimited-text-test-host";

afterEach(cleanup);
const file = (name: string, text: string) => ({name, size: text.length, type: "", text: async () => text}) as File;
// Row 0 holds the column type selects; row n is file record n.
const recordCells = (view: ReturnType<typeof render>, record: number) =>
  within(view.getByRole("table", {name: "Raw file preview"})).getAllByRole("row")[record].querySelectorAll("td");

it("previews with the sniffed delimiter, focuses Import, and re-splits and imports with the chosen override", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<><div data-testid="workbook-grid" tabIndex={0} /><WorkbookDelimitedTextControls session={session} displayLanguage="en" /></>);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("prix.csv", "Prix;Taux\n1,5;2,5\n3,25;4,75\n")]}});
    await waitFor(() => expect(document.activeElement).toBe(view.getByRole("button", {name: "Import"})));
    const select = view.getByTestId("delimited-import-delimiter") as HTMLSelectElement;
    expect(select.value).toBe(";");
    expect(Array.from(select.options).map(option => option.textContent)).toEqual(["Comma", "Semicolon", "Tab", "Pipe"]);
    expect(Array.from(recordCells(view, 2)).map(cell => cell.textContent)).toEqual(["1,5", "2,5"]);
    fireEvent.change(view.getByTestId("delimited-import-column-1"), {target: {value: "text"}});

    fireEvent.change(select, {target: {value: ","}});
    expect(select.value).toBe(",");
    expect(Array.from(recordCells(view, 2)).map(cell => cell.textContent)).toEqual(["1", "5;2", "5"]);
    // Column types belonged to the previous split.
    expect((view.getByTestId("delimited-import-column-1") as HTMLSelectElement).value).toBe("automatic");

    fireEvent.change(select, {target: {value: ";"}});
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    const sheet = session.snapshot().workbook.sheets[1].id;
    expect([0, 1].map(col => session.snapshot().workbook.cell(sheet, {row: 1, col})?.input)).toEqual(["1,5", "2,5"]);
    expect(session.snapshot().workbook.cell(sheet, {row: 1, col: 2})).toBeUndefined();
  } finally {view.unmount(); session.dispose();}
});

it("falls back to the file type's delimiter when nothing splits the sample", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("names.tsv", "Ada\nLinus")]}});
    await waitFor(() => expect((view.getByTestId("delimited-import-delimiter") as HTMLSelectElement).value).toBe("\t"));
    fireEvent.click(view.getByRole("button", {name: "Cancel"}));
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("names.csv", "Ada\nLinus")]}});
    await waitFor(() => expect((view.getByTestId("delimited-import-delimiter") as HTMLSelectElement).value).toBe(","));
  } finally {view.unmount(); session.dispose();}
});

it("keeps the previous split and shows the error when an override cannot parse, then clears it on a valid override", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<><div data-testid="workbook-grid" tabIndex={0} /><WorkbookDelimitedTextControls session={session} displayLanguage="en" /></>);
  try {
    // Valid when split by tab or semicolon (the quote is mid-field), unterminated when split by comma (the quote opens a field).
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("odd.tsv", 'a\tb,"c;x\nd\te;y')]}});
    const select = await waitFor(() => view.getByTestId("delimited-import-delimiter") as HTMLSelectElement);
    expect(select.value).toBe("\t");
    fireEvent.change(select, {target: {value: ","}});
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Invalid delimited text."));
    expect(select.value).toBe("\t");
    expect(Array.from(recordCells(view, 1)).map(cell => cell.textContent)).toEqual(["a", 'b,"c;x']);

    fireEvent.change(select, {target: {value: ";"}});
    expect(select.value).toBe(";");
    expect(view.queryByRole("alert")).toBeNull();
    expect(Array.from(recordCells(view, 1)).map(cell => cell.textContent)).toEqual(['a\tb,"c', "x"]);
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    const sheet = session.snapshot().workbook.sheets[1].id;
    expect([0, 1].map(col => session.snapshot().workbook.cell(sheet, {row: 1, col})?.input)).toEqual(["d\te", "y"]);
  } finally {view.unmount(); session.dispose();}
});

it("previews delimiter-only records with their empty columns", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("blank.csv", ";;\n;;\n")]}});
    await waitFor(() => expect((view.getByTestId("delimited-import-delimiter") as HTMLSelectElement).value).toBe(";"));
    expect(view.getByText("Raw preview · 2 rows · 3 columns · showing up to 10 rows")).toBeTruthy();
    expect(recordCells(view, 1)).toHaveLength(3);
  } finally {view.unmount(); session.dispose();}
});
