// @vitest-environment jsdom
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {seedLibrary, librarySnapshot} from "./workbook-library-test-storage";
import {storedDocument} from "../browser-persistence/__tests__/indexeddb-test-storage";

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
  vi.stubGlobal("Worker", undefined); installIndexedDb();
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
const library = librarySnapshot;
const BROKEN = new Uint8Array([0x1f, 0x8b, 0xff, 0x00]);

it("hides the saved-copy download when storage could not read bytes", async () => {
  const record = await seedLibrary(BROKEN);
  await storedDocument(indexedDB, record.entry.id, "old string document");
  const screen = await mount();
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain("could not be opened");
  expect(screen.queryByRole("button", {name: "Download saved copy"})).toBeNull();
  expect(downloads).toHaveLength(0);
  expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
});

it("starts a usable new workbook with a notice, keeping the unopenable stored copy byte-identical across edits", async () => {
  await seedLibrary(BROKEN);
  const storedId = (await library()).activeId;
  const screen = await mount();
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain("could not be opened");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");});
  await vi.waitFor(async () => {
    const current = await library();
    expect(current.activeId).not.toBe(storedId);
    expect((await new RuntimeMsheetFormatAdapter({}).import(current.workbooks.find(record => record.entry.id === current.activeId)!.document)).document.sheets["sheet-1"].cells).toHaveLength(1);
  });
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === storedId)!.document).toEqual(BROKEN);
  expect(current.workbooks.find(record => record.entry.id === storedId)!.entry.version).toBe(1);
});

it("downloads the stored bytes unchanged and dismisses the notice", async () => {
  await seedLibrary(BROKEN);
  const screen = await mount();
  fireEvent.click(screen.getByRole("button", {name: "Download saved copy"}));
  expect(downloads).toHaveLength(1);
  expect(Array.from(downloads[0].bytes)).toEqual([0x1f, 0x8b, 0xff, 0x00]);
  expect(downloads[0].fileName).toBe("workbook.msheet");
  fireEvent.click(screen.getByRole("button", {name: "Dismiss"}));
  await vi.waitFor(() => expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull());
  const current = await library();
  expect(current.workbooks.find(record => record.entry.id !== current.activeId)!.document).toEqual(BROKEN);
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
  await seedLibrary(bytes);
  const screen = await mount();
  expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("42");
  expect((await library()).workbooks).toHaveLength(1);
});
