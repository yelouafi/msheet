// @vitest-environment jsdom
import {contactsCsv as contacts, typesXlsx} from "../../../../../docs/fixtures/spreadsheet-readiness/read.mjs";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, loadWorkbookSession, getWorkbookDelimitedTextExportReadModel} from "@msheet/session/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {WorkbookDelimitedTextControls} from "./delimited-text-test-host";

afterEach(cleanup);
const file = (name: string, text: string) => ({name, size: text.length, type: "", text: async () => text}) as File;

it("reaches the labeled raw preview by Tab and Shift-Tab without changing workbook state", async () => {
  const session = createWorkbookSession({}, () => {}), user = userEvent.setup();
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    const before = session.snapshot();
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("wide.csv", "00001,+441234560000,12345678901234500")]}});
    await waitFor(() => expect(document.activeElement).toBe(view.getByRole("button", {name: "Import"})));
    await user.click(view.getByTestId("delimited-import-all-text"));
    // The Delimiter select heads the preview; Tab moves from it into the preview region.
    act(() => view.getByTestId("delimited-import-delimiter").focus());
    await user.tab();
    const table = view.getByRole("table", {name: "Raw file preview"});
    expect(document.activeElement).toBe(table.parentElement);
    expect(view.getAllByRole("region", {name: "Raw file preview"})).toHaveLength(1);
    expect(view.getByRole("region", {name: "Raw file preview"}).contains(table)).toBe(true);
    expect(view.getAllByRole("combobox")).toHaveLength(4);
    await user.tab();
    expect(document.activeElement).toBe(view.getByTestId("delimited-import-column-0"));
    await user.tab({shift: true});
    expect(document.activeElement).toBe(table.parentElement);
    await user.tab({shift: true});
    expect(document.activeElement).toBe(view.getByTestId("delimited-import-delimiter"));
    expect(session.snapshot()).toBe(before);
  } finally {view.unmount(); session.dispose();}
});

it("reimports the retained Types workbook CSV with selected Text columns and Automatic numeric/date columns", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(new Uint8Array(typesXlsx));
  const loaded = loadWorkbookSession(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  const view = render(<WorkbookDelimitedTextControls session={session} />);
  try {
    const exported = getWorkbookDelimitedTextExportReadModel(session.snapshot(), ",");
    expect(exported.status).toBe("available"); if (exported.status !== "available") throw Error("Expected CSV");
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("Types.csv", exported.text)]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-column-5")).toBeTruthy());
    for (const col of [0, 1, 4, 5]) fireEvent.change(view.getByTestId(`delimited-import-column-${col}`), {target: {value: "text"}});
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().workbook.sheets).toHaveLength(2));
    const snapshot = session.snapshot(), id = snapshot.activeSheetId;
    for (const [row, col, value] of [[1, 0, "00123"], [2, 0, "00000"], [3, 0, "12345678901234567"],
      [1, 1, "=1+1"], [2, 1, "TRUE"], [3, 1, "2026-10-19"], [4, 1, "1E10"], [1, 4, "one\ntwo"], [1, 5, "München, 東京"]] as const)
      expect(snapshot.workbook.cell(id, {row, col})).toMatchObject({value, source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 1, col: 2})).toMatchObject({value: {kind: "number", value: 0.125}, source: {kind: "number"}});
    expect(snapshot.workbook.cell(id, {row: 1, col: 3})).toMatchObject({value: {kind: "number", value: 46314}, source: {kind: "temporal"}});
  } finally {view.unmount(); session.dispose();}
});

it("previews raw retained fields without mutation and applies per-column text choices", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} displayLanguage="en" />);
  try {
    const before = session.snapshot();
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("contacts.csv", contacts)]}});
    await waitFor(() => expect(view.getByRole("dialog", {name: "Import CSV/TSV"})).toBeTruthy());
    expect(view.getByText("00123")).toBeTruthy();
    expect(view.getByText("+441234567890")).toBeTruthy();
    expect(view.getByText("=1+1")).toBeTruthy();
    expect((view.getByTestId("delimited-import-formulas") as HTMLInputElement).checked).toBe(false);
    expect(session.snapshot()).toBe(before);
    for (const col of [0, 1, 2]) fireEvent.change(view.getByTestId(`delimited-import-column-${col}`), {target: {value: "text"}});
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().workbook.sheets).toHaveLength(2));
    expect(view.queryByRole("dialog")).toBeNull();
    const snapshot = session.snapshot(), id = snapshot.activeSheetId;
    expect(snapshot.workbook.cell(id, {row: 1, col: 0})).toMatchObject({value: "00123", source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 1, col: 1})).toMatchObject({value: "+441234567890", source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 1, col: 2})).toMatchObject({value: "=1+1", source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 2, col: 2})).toMatchObject({value: "TRUE", source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 1, col: 3})?.value).toBe("one\ntwo");
    expect(snapshot.workbook.cell(id, {row: 2, col: 3})?.value).toBe("München, 東京");
  } finally {view.unmount(); session.dispose();}
});

it("keeps formulas literal by default while explicit opt-in never overrides Text", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} />);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("safe.tsv", "12.5\t=1+1\t+441234567890")]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-apply")).toBeTruthy());
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().workbook.sheets).toHaveLength(2));
    expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 12.5});
    expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 1})?.value).toBe("=1+1");
    expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 2})?.value).toBe("+441234567890");
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("formulas.csv", "=1+1,=1+1")]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-formulas")).toBeTruthy());
    fireEvent.change(view.getByTestId("delimited-import-column-1"), {target: {value: "text"}});
    fireEvent.click(view.getByTestId("delimited-import-formulas"));
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().workbook.sheets).toHaveLength(3));
    expect(session.snapshot().workbook.cell("sheet-3", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
    expect(session.snapshot().workbook.cell("sheet-3", {row: 0, col: 1})?.value).toBe("=1+1");
  } finally {view.unmount(); session.dispose();}
});

it("retains choices across preview pages and all-text covers columns beyond the first page", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookDelimitedTextControls session={session} />);
  try {
    const fields = ["00123", "+441234567890", "12345678901234567", "=1+1", "TRUE", "2026-10-19", "12.5", "plain", "one\r\ntwo", "東京"];
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("wide.tsv", fields.map(field => `"${field}"`).join("\t"))]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-column-0")).toBeTruthy());
    fireEvent.change(view.getByTestId("delimited-import-column-0"), {target: {value: "text"}});
    fireEvent.click(view.getByTestId("delimited-import-next"));
    fireEvent.change(view.getByTestId("delimited-import-column-8"), {target: {value: "text"}});
    fireEvent.click(view.getByTestId("delimited-import-previous"));
    expect((view.getByTestId("delimited-import-column-0") as HTMLSelectElement).value).toBe("text");
    fireEvent.click(view.getByTestId("delimited-import-next"));
    expect((view.getByTestId("delimited-import-column-8") as HTMLSelectElement).value).toBe("text");
    fireEvent.click(view.getByTestId("delimited-import-all-text"));
    expect((view.getByTestId("delimited-import-column-9") as HTMLSelectElement).value).toBe("text");
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await waitFor(() => expect(session.snapshot().workbook.sheets).toHaveLength(2));
    expect(session.snapshot().workbook.document().sheets["sheet-2"].cells).toHaveLength(10);
    for (const [col, value] of fields.entries()) expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col})).toMatchObject({value, source: {kind: "text"}});
  } finally {view.unmount(); session.dispose();}
});

it("cancels without history and ignores obsolete reads or drafts after file replacement", async () => {
  const session = createWorkbookSession({}, () => {}), user = userEvent.setup();
  const view = render(<><div data-testid="workbook-grid" tabIndex={0} /><WorkbookDelimitedTextControls session={session} /></>);
  try {
    const input = view.getByTestId("delimited-text-file-input"), before = session.snapshot();
    let finish!: (text: string) => void;
    fireEvent.change(input, {target: {files: [{...file("old.csv", ""), text: () => new Promise<string>(resolve => {finish = resolve;})}]}});
    fireEvent.change(input, {target: {files: [file("new.csv", "00123")]}});
    await waitFor(() => expect(view.getByText("new.csv")).toBeTruthy());
    await act(async () => {finish("obsolete");});
    expect(view.queryByText("obsolete")).toBeNull();
    fireEvent.click(view.getByTestId("delimited-import-all-text"));
    fireEvent.change(input, {target: {files: [file("replacement.csv", "12.5")]}});
    await waitFor(() => expect(view.getByText("replacement.csv")).toBeTruthy());
    expect((view.getByTestId("delimited-import-column-0") as HTMLSelectElement).value).toBe("automatic");
    await waitFor(() => expect(document.activeElement).toBe(view.getByRole("button", {name: "Import"})));
    await user.keyboard("{Escape}");
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    expect(session.snapshot()).toBe(before);
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  } finally {view.unmount(); session.dispose();}
});

it("freezes import choices and prevents duplicate commit or cancel while the command is pending", async () => {
  let release!: () => void, entered!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;}), started = new Promise<void>(resolve => {entered = resolve;});
  const session = createWorkbookSession({preparationScheduler: async () => {entered(); await gate;}}, () => {});
  const view = render(<><div data-testid="workbook-grid" tabIndex={0} /><WorkbookDelimitedTextControls session={session} /></>);
  try {
    fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file("pending.csv", Array(150).fill("00123").join("\n"))]}});
    await waitFor(() => expect(view.getByTestId("delimited-import-all-text")).toBeTruthy());
    fireEvent.click(view.getByTestId("delimited-import-all-text"));
    fireEvent.click(view.getByTestId("delimited-import-apply"));
    await act(async () => {await started;});
    expect(view.getByRole("dialog").getAttribute("aria-busy")).toBe("true");
    expect((view.getByTestId("delimited-import-column-0").closest("fieldset") as HTMLFieldSetElement).disabled).toBe(true);
    expect((view.getByTestId("delimited-import-apply") as HTMLButtonElement).disabled).toBe(true);
    fireEvent.keyDown(document, {key: "Escape"});
    await act(async () => {await new Promise<void>(resolve => {
      if (window.requestAnimationFrame) window.requestAnimationFrame(() => resolve());
      else window.setTimeout(resolve, 0);
    });});
    expect(view.getByRole("dialog").contains(document.activeElement)).toBe(true);
    expect(session.snapshot().editing).toBeNull();
    expect(session.snapshot().history.undoDepth).toBe(0);
    fireEvent.click(view.getByRole("button", {name: "Cancel"}));
    expect(session.snapshot().workbook.sheets).toHaveLength(1);
    await act(async () => {release();});
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(session.snapshot().workbook.cell("sheet-2", {row: 149, col: 0})?.value).toBe("00123");
  } finally {release(); view.unmount(); session.dispose();}
});
