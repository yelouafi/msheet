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
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {gzipNativeTestFile, readNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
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
  await vi.waitFor(() => expect(downloads).toHaveLength(1));
  expect(Array.from(downloads[0].bytes)).toEqual([0x1f, 0x8b, 0xff, 0x00]);
  expect(downloads[0].fileName).toBe("Untitled spreadsheet.msheet");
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

const FILTER_REASON = "The workbook could not be opened because filtering and calculation did not settle.";
async function unsettledFilterBytes() {
  const source = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "=10"}, {row: 1, col: 1, input: "x"},
    ]})).status).toBe("committed");
    expect((await source.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    const bytes = (await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).export(source.snapshot().workbook.document())).bytes;
    const text = await readNativeTestFile(bytes);
    expect(text).toContain('"=10"');
    return gzipNativeTestFile(text.replace('"=10"', '"=IF(SUBTOTAL(103,B2:B2)=1,0,10)"'));
  } finally {source.dispose();}
}
async function seedNamed(bytes: Uint8Array, name: string | null = "Quarterly report", fileName = "original.msheet") {
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(bytes, name, fileName);
  await repository.setActive(record.entry.id);
  return record;
}
async function keptLibraryRow(screen: ReturnType<typeof within>, id: string) {
  fireEvent.click(screen.getByRole("menuitem", {name: "File"}));
  fireEvent.click(screen.getByRole("menuitem", {name: "Workbooks"}));
  await vi.waitFor(() => expect(screen.getAllByTestId("library-entry")).toHaveLength(2));
  const row = screen.getAllByTestId("library-entry").find((row: HTMLElement) => row.getAttribute("data-workbook-id") === id)!;
  return within(row);
}

it.each([
  ["en", FILTER_REASON],
  ["fr", "Le classeur n’a pas pu être ouvert car le filtrage et le calcul ne se sont pas stabilisés."],
] as const)("opening a non-settling filter file shows its specific reason in %s", async (language, reason) => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount(), before = session.snapshot().workbook;
  const bytes = await unsettledFilterBytes();
  const file = new File([bytes], "loop.msheet");
  Object.defineProperty(file, "arrayBuffer", {value: async () => bytes.buffer});
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [file]}});
  await vi.waitFor(() => expect(screen.getByRole("alert").textContent).toBe(reason));
  expect(session.snapshot().workbook).toBe(before);
  expect((await library()).workbooks).toHaveLength(1);
});

it.each([
  ["en", 'The saved workbook “Quarterly report” could not be opened, so a new workbook was started. The saved copy is kept in this browser.', FILTER_REASON],
  ["fr", 'Le classeur enregistré « Quarterly report » n’a pas pu être ouvert ; un nouveau classeur a été créé. La copie enregistrée est conservée dans ce navigateur.',
    "Le classeur n’a pas pu être ouvert car le filtrage et le calcul ne se sont pas stabilisés."],
] as const)("startup names the kept non-settling workbook and explains the refusal in %s", async (language, notice, reason) => {
  const bytes = await unsettledFilterBytes(), stored = await seedNamed(bytes);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount();
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain(notice);
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain(reason);
  expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
});

it("opening the kept unopenable entry later from the library reports its reason and preserves the active workbook", async () => {
  const stored = await seedNamed(await unsettledFilterBytes());
  const screen = await mount(), before = session.snapshot().workbook;
  fireEvent.click(screen.getByRole("button", {name: "Dismiss"}));
  const row = await keptLibraryRow(screen, stored.entry.id);
  fireEvent.click(row.getByRole("button", {name: "Open"}));
  await vi.waitFor(() => expect(screen.getByRole("alert").textContent).toContain(FILTER_REASON));
  expect(session.snapshot().workbook).toBe(before);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
  expect(current.activeId).not.toBe(stored.entry.id);
});

it.each([
  ["Quarterly report", "original.xlsx", "Quarterly report.msheet"],
  [null, "original.msheet", "original.msheet"],
  [null, "original.xlsx", "original.msheet"],
] as const)("notice and library download exact stored bytes with the same filename (%s, %s)", async (name, fileName, expectedName) => {
  const stored = await seedNamed(BROKEN, name, fileName), screen = await mount();
  fireEvent.click(screen.getByRole("button", {name: "Download saved copy"}));
  const row = await keptLibraryRow(screen, stored.entry.id);
  fireEvent.click(row.getByRole("button", {name: "Download"}));
  await vi.waitFor(() => expect(downloads).toHaveLength(2));
  expect(downloads[0].fileName).toBe(expectedName);
  expect(downloads[1].fileName).toBe(expectedName);
  expect(Array.from(downloads[0].bytes)).toEqual([31, 139, 255, 0]);
  expect(Array.from(downloads[1].bytes)).toEqual([31, 139, 255, 0]);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
});
