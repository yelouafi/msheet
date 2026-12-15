// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookDelimitedTextControls} from "./delimited-text-test-host";
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals();});
const file = (name: string, text: string) => ({name, size: text.length, type: "", text: async () => text}) as File;

it("imports quoted CSV into an expanded new sheet and preserves it on malformed or oversized input", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    const input = view.getByTestId("delimited-text-file-input");
    const extra = Array.from({length: 18}, (_, row) => Array.from({length: 11}, (_, col) => `R${row + 4}C${col + 1}`).join(",")).join("\n");
    fireEvent.change(input, {target: {files: [file("sales.csv", `\uFEFFName,Note\nAda,"hello, ""world"""\nLinus,"line 1\nline 2"\n${extra}`)]}});
    await waitFor(() => expect(view.getByRole("dialog")).toBeTruthy());
    expect(session.snapshot().workbook.sheets).toHaveLength(1);
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().activeSheetId).toBe("sheet-2"));
    const before = session.snapshot().workbook;
    expect(before.sheets[1].name).toBe("sales");
    expect(before.cell("sheet-2", {row: 1, col: 1})?.input).toBe('hello, "world"');
    expect(before.cell("sheet-2", {row: 2, col: 1})?.input).toBe("line 1\nline 2");
    expect(before.cell("sheet-2", {row: 20, col: 10})?.input).toBe("R21C11");
    expect(before.document().defaultGrid).toEqual({rows: 21, cols: 11});
    await waitFor(() => expect((view.getByTestId("delimited-text-menu-button") as HTMLButtonElement).disabled).toBe(false));
    fireEvent.change(input, {target: {files: [file("broken.csv", '"unterminated')]}});
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Invalid delimited text."));
    const large = {...file("large.csv", "small"), size: 8_000_001, text: vi.fn()};
    fireEvent.change(input, {target: {files: [large]}});
    await waitFor(() => expect(view.getByRole("alert").textContent).toContain("size limit"));
    expect(large.text).not.toHaveBeenCalled();
    expect(session.snapshot().workbook).toBe(before);
  } finally {view.unmount(); session.dispose();}
});

it("discards late file reads after session replacement and keeps the new controls usable", async () => {
  const first = createWorkbookSession({}, () => {}), second = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={first} displayLanguage="en" />);
  try {
    let finish!: (text: string) => void;
    const pending = {...file("old.csv", ""), text: () => new Promise<string>(resolve => {finish = resolve;})};
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [pending]}});
    view.rerender(<WorkbookDelimitedTextControls session={second} displayLanguage="en" />);
    await act(async () => {finish("obsolete");});
    expect(first.snapshot().workbook.sheets).toHaveLength(1);
    expect(second.snapshot().workbook.sheets).toHaveLength(1);
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("new.tsv", "10\t=A1*2")]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-formulas")).toBeTruthy());
    fireEvent.click(view.getByTestId("delimited-import-formulas"));
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(second.snapshot().workbook.sheets).toHaveLength(2));
    expect(second.snapshot().workbook.cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 20});
  } finally {view.unmount(); first.dispose(); second.dispose();}
});

it("drops an open import preview when the controls switch to another session", async () => {
  const first = createWorkbookSession({}, () => {}), second = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={first} displayLanguage="en" />);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("old.csv", "1,2")]}});
    await waitFor(() => expect(view.getAllByRole("dialog")).toHaveLength(1));
    view.rerender(<WorkbookDelimitedTextControls session={second} displayLanguage="en" />);
    expect(view.queryAllByRole("dialog")).toHaveLength(0);
    expect((view.getByTestId("delimited-text-menu-button") as HTMLButtonElement).disabled).toBe(false);
    expect(first.snapshot().workbook.sheets).toHaveLength(1);
    expect(second.snapshot().workbook.sheets).toHaveLength(1);
  } finally {view.unmount(); first.dispose(); second.dispose();}
});

it("ignores an import that settles after a session switch while the new session's preview is open", async () => {
  const first = createWorkbookSession({}, () => {}), second = createWorkbookSession({}, () => {});
  let settle!: () => void;
  const held = {...first, importRows: (...args: Parameters<typeof first.importRows>) =>
    new Promise<void>(resolve => {settle = resolve;}).then(() => first.importRows(...args))};
  const view = render(<WorkbookDelimitedTextControls session={held} displayLanguage="en" />);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("a.csv", "1,2")]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-apply")).toBeTruthy());
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    view.rerender(<WorkbookDelimitedTextControls session={second} displayLanguage="en" />);
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("b.csv", "3,4")]}});
    await waitFor(() => expect(view.getByText("b.csv")).toBeTruthy());
    fireEvent.change(view.getByTestId("delimited-import-column-0"), {target: {value: "text"}});
    const before = second.snapshot();
    await act(async () => {settle();});
    await waitFor(() => expect(first.snapshot().workbook.sheets).toHaveLength(2));
    expect(view.getAllByRole("dialog")).toHaveLength(1);
    expect(view.getByText("b.csv")).toBeTruthy();
    expect((view.getByTestId("delimited-import-column-0") as HTMLSelectElement).value).toBe("text");
    expect((view.getByTestId("delimited-import-column-1") as HTMLSelectElement).value).toBe("automatic");
    expect((view.getByTestId("delimited-import-apply") as HTMLButtonElement).disabled).toBe(false);
    expect(view.queryByRole("alert")).toBeNull();
    expect(second.snapshot().workbook).toBe(before.workbook);
    expect(second.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  } finally {view.unmount(); first.dispose(); second.dispose();}
});

it("downloads CSV and TSV displayed values and releases their object URLs", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.importRows("Sales", [["10", "=A1*2"], ['hello, "world"']], {importFormulas: true});
  const blobs: Blob[] = [], downloads: string[] = [];
  const create = vi.fn((blob: Blob) => {blobs.push(blob); return `blob:test-${blobs.length}`;}), revoke = vi.fn();
  vi.stubGlobal("URL", Object.assign(class extends URL {}, {createObjectURL: create, revokeObjectURL: revoke}));
  vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function (this: HTMLAnchorElement) {downloads.push(this.download);});
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    for (const kind of ["csv", "tsv"]) {
      fireEvent.click(view.getByTestId("delimited-text-menu-button"));
      fireEvent.click(view.getByTestId(`delimited-text-export-${kind}`));
    }
    expect(downloads).toEqual(["Sales.csv", "Sales.tsv"]);
    expect(blobs.map(blob => blob.type)).toEqual(["text/csv;charset=utf-8", "text/tab-separated-values;charset=utf-8"]);
    expect(revoke.mock.calls).toEqual([["blob:test-1"], ["blob:test-2"]]);
    expect(document.querySelector('a[download]')).toBeNull();
  } finally {view.unmount(); session.dispose();}
});
