// @vitest-environment jsdom
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {LIBRARY_STORAGE_KEY, type StoredWorkbook} from "../browser-persistence/workbook-library";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {seedLibrary} from "./workbook-library-test-storage";

const downloads: {bytes: Uint8Array; fileName: string}[] = [];
vi.mock("../workbook-file-download", async importOriginal => ({
  ...await importOriginal<typeof import("../workbook-file-download")>(),
  downloadBytes: (bytes: Uint8Array, fileName: string) => {downloads.push({bytes, fileName});},
}));
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); downloads.length = 0; mockGridLayout();
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); vi.stubGlobal("indexedDB", undefined);
  vi.spyOn(console, "error").mockImplementation(() => {});
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
});
afterEach(async () => {
  await act(async () => {dispose?.();}); dispose = undefined; element?.remove();
  vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();
});
const mount = async () => {
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element), render = root.render.bind(root);
  vi.spyOn(root, "render").mockImplementation(tree => {
    session = (tree as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>).props.children.props.children.props.session;
    render(tree);
  });
  await act(async () => {dispose = await mountWorkbookWorkspace(root);});
  return within(element);
};
const library = () => JSON.parse(localStorage.getItem(LIBRARY_STORAGE_KEY)!) as {activeId: string; workbooks: StoredWorkbook[]};
const BROKEN = '{"format":"msheet","truncated":é€';

it("starts a usable new workbook with a notice, keeping the unopenable stored copy byte-identical across edits", async () => {
  await seedLibrary(BROKEN);
  const storedId = library().activeId;
  const screen = await mount();
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain("could not be opened");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");});
  await vi.waitFor(async () => {
    const current = library();
    expect(current.activeId).not.toBe(storedId);
    expect((await new RuntimeMsheetFormatAdapter({}).import(new TextEncoder().encode(current.workbooks.find(record => record.entry.id === current.activeId)!.document))).document.sheets["sheet-1"].cells).toHaveLength(1);
  });
  const current = library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === storedId)!.document).toBe(BROKEN);
  expect(current.workbooks.find(record => record.entry.id === storedId)!.entry.version).toBe(1);
});

it("downloads the stored bytes unchanged and dismisses the notice", async () => {
  await seedLibrary(BROKEN);
  const screen = await mount();
  fireEvent.click(screen.getByRole("button", {name: "Download saved copy"}));
  expect(downloads).toHaveLength(1);
  expect(Array.from(downloads[0].bytes)).toEqual(Array.from(new TextEncoder().encode(BROKEN)));
  expect(downloads[0].fileName).toBe("workbook.msheet");
  fireEvent.click(screen.getByRole("button", {name: "Dismiss"}));
  await vi.waitFor(() => expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull());
  expect(library().workbooks.find(record => record.entry.id !== library().activeId)!.document).toBe(BROKEN);
});

it("reports the notice in French", async () => {
  await seedLibrary(BROKEN); localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "fr"}));
  const screen = await mount();
  expect(screen.getByRole("button", {name: "Télécharger la copie enregistrée"})).toBeTruthy();
});

it("opens a normal autosave with no notice", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "42"}]});
  const bytes = (await new RuntimeMsheetFormatAdapter({}).export(source.snapshot().workbook.document())).bytes; source.dispose();
  await seedLibrary(new TextDecoder().decode(bytes));
  const screen = await mount();
  expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("42");
  expect(library().workbooks).toHaveLength(1);
});
