// @vitest-environment jsdom
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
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

it("shows a load failure for an autosave missing its evaluation offset and keeps the saved bytes", async () => {
  const source = createWorkbookSession({}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect(await source.execute({kind: "cells.edit", sheetId: "sheet-1", row: 0, col: 0, input: "=1"})).toMatchObject({status: "committed"});
    const exported = await new RuntimeMsheetFormatAdapter({}).export(source.snapshot().workbook.document());
    const envelope = JSON.parse(await readNativeTestFile(exported.bytes));
    delete envelope.document.results.evaluation.timeZoneOffsetMinutes;
    delete envelope.document.results.formulaEvaluations["sheet-1"].pairs[0].timeZoneOffsetMinutes;
    bytes = await gzipNativeTestFile(JSON.stringify(envelope));
  } finally {source.dispose();}
  const record = await seedLibrary(bytes);
  const screen = await mount();
  expect(screen.getByTestId("unopenable-workbook-notice").textContent).toContain("could not be opened");
  expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
  const stored = await library();
  expect(stored.workbooks).toHaveLength(2);
  expect(stored.activeId).not.toBe(record.entry.id);
  expect(stored.workbooks.find(workbook => workbook.entry.id === record.entry.id)!.document).toEqual(bytes);
});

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
  fireEvent.click(screen.getByRole("menuitem", {name: "Workbooks…"}));
  await vi.waitFor(() => expect(screen.getAllByTestId("library-entry")).toHaveLength(2));
  const row = screen.getAllByTestId("library-entry").find((row: HTMLElement) => row.getAttribute("data-workbook-id") === id)!;
  return within(row);
}

it.each([
  ["en", "loop.msheet could not be opened: its filters and formulas keep changing each other’s results (circular filter dependency)."],
  ["fr", "loop.msheet n’a pas pu être ouvert : ses filtres et ses formules modifient sans cesse leurs résultats respectifs (dépendance circulaire des filtres)."],
] as const)("opening a non-settling filter file shows its specific reason in %s", async (language, reason) => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount(), before = session.snapshot().workbook;
  const bytes = await unsettledFilterBytes();
  const file = new File([bytes], "loop.msheet");
  Object.defineProperty(file, "arrayBuffer", {value: async () => bytes.buffer});
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [file]}});
  await vi.waitFor(() => expect(screen.getByTestId("workbook-message-text").textContent).toBe(reason));
  expect(session.snapshot().workbook).toBe(before);
  expect((await library()).workbooks).toHaveLength(1);
  expect(screen.getAllByRole("alert")).toHaveLength(1);
  const banner = screen.getByRole("alert");
  const saved = screen.getByText(language === "fr" ? "Enregistré localement" : "Saved locally");
  expect(document.querySelector('[role="status"]')).toBe(saved);
  // The save state lives in the identity header; notices sit in the message area under the formula bar (docs/ui-shell.md).
  expect(saved.closest("header")).not.toBeNull();
  expect(saved.compareDocumentPosition(banner) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(4);
  expect(screen.getByTestId("workbook-message-layer").contains(banner)).toBe(true);
  const dismiss = screen.getByRole("button", {name: language === "fr" ? "Ignorer" : "Dismiss"});
  expect(dismiss.className).toContain("focus-visible:ring-offset-2");
  dismiss.focus(); fireEvent.click(dismiss);
  expect(screen.queryByRole("alert")).toBeNull();
  expect(document.activeElement).toBe(screen.getByTestId("workbook-grid"));
});

it.each([
  ["en", '“Quarterly report” could not be opened because its filters and formulas keep changing each other’s results (circular filter dependency). A new workbook was started; the saved copy is kept in this browser (File > Workbooks).', "Download saved copy", "Dismiss"],
  ["fr", '« Quarterly report » n’a pas pu être ouvert : ses filtres et ses formules modifient sans cesse leurs résultats respectifs (dépendance circulaire des filtres). Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs).', "Télécharger la copie enregistrée", "Ignorer"],
] as const)("startup names the kept non-settling workbook and explains the refusal in %s", async (language, notice, download, dismiss) => {
  const bytes = await unsettledFilterBytes(), stored = await seedNamed(bytes);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount();
  const banner = screen.getByTestId("unopenable-workbook-notice");
  expect(within(banner).getByTestId("workbook-message-text").textContent).toBe(notice);
  expect(within(banner).getAllByRole("button")).toHaveLength(2);
  expect(within(banner).getByRole("button", {name: download})).toBeTruthy();
  expect(banner.className).toContain("bg-warning-subtle");
  expect(banner.className).toContain("border-b");
  expect(banner.className).toContain("items-start justify-between");
  expect(banner.className).not.toContain("flex-wrap");
  expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
  const saved = screen.getByText(language === "fr" ? "Enregistré localement" : "Saved locally");
  expect(saved.getAttribute("role")).toBe("status");
  expect(saved.closest("header")).not.toBeNull();
  expect(document.querySelector('[role="status"]')).toBe(saved);
  expect(screen.getAllByText(language === "fr" ? "Enregistré localement" : "Saved locally")).toHaveLength(1);
  expect(saved.compareDocumentPosition(screen.getByTestId("workbook-grid")) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(4);
  expect(banner.getAttribute("role")).toBe("alert");
  expect(saved.compareDocumentPosition(banner) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(4);
  expect(screen.getByTestId("workbook-message-layer").contains(banner)).toBe(true);
  const button = within(banner).getByRole("button", {name: dismiss});
  expect(button.className).toContain("focus-visible:ring-offset-2");
  button.focus(); fireEvent.click(button);
  await vi.waitFor(() => expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull());
  expect(document.activeElement).toBe(screen.getByTestId("workbook-grid"));
});

it.each([
  ["en", "Quarterly report", '“Quarterly report” could not be opened because the saved file is damaged or is not an msheet workbook. A new workbook was started; the saved copy is kept in this browser (File > Workbooks).'],
  ["fr", "Quarterly report", '« Quarterly report » n’a pas pu être ouvert : le fichier enregistré est endommagé ou n’est pas un classeur msheet. Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs).'],
  ["en", "Quarterly report for the international sales team and regional offices", '“Quarterly report for the international s…” could not be opened because the saved file is damaged or is not an msheet workbook. A new workbook was started; the saved copy is kept in this browser (File > Workbooks).'],
  ["fr", "Quarterly report for the international sales team and regional offices", '« Quarterly report for the international s… » n’a pas pu être ouvert : le fichier enregistré est endommagé ou n’est pas un classeur msheet. Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs).'],
] as const)("startup uses a dedicated compression reason and truncates long names in %s (%s)", async (language, name, message) => {
  await seedNamed(BROKEN, name);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount(), text = within(screen.getByTestId("unopenable-workbook-notice")).getByTestId("workbook-message-text");
  expect(text.textContent).toBe(message);
  expect(text.title).toBe(name);
  expect((await library()).workbooks).toHaveLength(2);
});

it.each([
  ["en", "File", "Workbooks…", "Open", "Dismiss", "Quarterly report could not be opened: its filters and formulas keep changing each other’s results (circular filter dependency)."],
  ["fr", "Fichier", "Classeurs…", "Ouvrir", "Ignorer", "Quarterly report n’a pas pu être ouvert : ses filtres et ses formules modifient sans cesse leurs résultats respectifs (dépendance circulaire des filtres)."],
] as const)("opening the kept unopenable entry later from the library reports its reason and preserves the active workbook in %s", async (language, fileMenu, workbooks, open, dismiss, message) => {
  const stored = await seedNamed(await unsettledFilterBytes());
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount(), before = session.snapshot().workbook;
  fireEvent.click(screen.getByRole("button", {name: dismiss}));
  await vi.waitFor(() => expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull());
  fireEvent.click(screen.getByRole("menuitem", {name: fileMenu}));
  fireEvent.click(screen.getByRole("menuitem", {name: workbooks}));
  await vi.waitFor(() => expect(screen.getAllByTestId("library-entry")).toHaveLength(2));
  const row = within(screen.getAllByTestId("library-entry").find(row => row.getAttribute("data-workbook-id") === stored.entry.id)!);
  fireEvent.click(row.getByRole("button", {name: open}));
  await vi.waitFor(() => expect(screen.getByTestId("workbook-message-text").textContent).toBe(message));
  expect(session.snapshot().workbook).toBe(before);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
  expect(current.activeId).not.toBe(stored.entry.id);
  expect(screen.getByRole("alert").className).toContain("bg-warning-subtle");
  const dismissButton = screen.getByRole("button", {name: dismiss});
  dismissButton.focus(); fireEvent.click(dismissButton);
  expect(screen.queryByRole("alert")).toBeNull();
  expect(screen.getByRole("dialog").contains(document.activeElement)).toBe(true);
});

it.each([
  ["en", "{bad", '“Quarterly report” could not be opened because the saved file is corrupt (invalid JSON). A new workbook was started; the saved copy is kept in this browser (File > Workbooks).'],
  ["fr", "{bad", '« Quarterly report » n’a pas pu être ouvert : le fichier enregistré est corrompu (JSON invalide). Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs).'],
  ["en", '{"format":"msheet","version":5,"document":{}}', '“Quarterly report” could not be opened because its data is incomplete or invalid. A new workbook was started; the saved copy is kept in this browser (File > Workbooks).'],
  ["fr", '{"format":"msheet","version":5,"document":{}}', '« Quarterly report » n’a pas pu être ouvert : ses données sont incomplètes ou non valides. Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs).'],
] as const)("startup explains invalid saved data with a notice fragment in %s (%s)", async (language, json, message) => {
  const bytes = await gzipNativeTestFile(json), stored = await seedNamed(bytes);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount();
  expect(screen.getByTestId("workbook-message-text").textContent).toBe(message);
  expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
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

it.each([
  ["en", "An untitled workbook could not be opened because the saved file is damaged or is not an msheet workbook. A new workbook was started; the saved copy is kept in this browser (File > Workbooks)."],
  ["fr", "Un classeur sans titre n’a pas pu être ouvert : le fichier enregistré est endommagé ou n’est pas un classeur msheet. Un nouveau classeur a été créé ; la copie enregistrée est conservée dans ce navigateur (Fichier > Classeurs)."],
] as const)("startup describes an unnamed stored workbook without quotes in %s", async (language, message) => {
  const stored = await seedLibrary(BROKEN);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount();
  expect(screen.getByTestId("workbook-message-text").textContent).toBe(message);
  expect(screen.getAllByRole("alert")).toHaveLength(1);
  const current = await library();
  expect(current.workbooks).toHaveLength(2);
  expect(current.workbooks.find(record => record.entry.id === stored.entry.id)).toEqual(stored);
});

it.each([
  ["en", "Saved locally", "Dismiss", "broken.msheet could not be opened: the file is damaged or is not an msheet workbook. Try the original or a backup copy."],
  ["fr", "Enregistré localement", "Ignorer", "broken.msheet n’a pas pu être ouvert : le fichier est endommagé ou n’est pas un classeur msheet. Essayez l’original ou une copie de sauvegarde."],
] as const)("shows a file refusal over the startup notice in the one message area, then the startup notice again, in %s", async (language, status, dismiss, refusal) => {
  await seedLibrary(BROKEN);
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const screen = await mount(), before = session.snapshot().workbook;
  const startupText = screen.getByTestId("unopenable-workbook-notice").textContent;
  const file = new File([BROKEN], "broken.msheet");
  Object.defineProperty(file, "arrayBuffer", {value: async () => BROKEN.buffer});
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [file]}});
  // An error outranks the startup warning: the refusal is shown and the startup notice waits behind it.
  await vi.waitFor(() => expect(screen.queryByText(refusal)).not.toBeNull());
  expect(screen.getAllByRole("alert")).toHaveLength(1);
  expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull();
  const area = screen.getByTestId("workbook-message-area"), banner = screen.getByText(refusal).closest('[role="alert"]')!;
  expect(area.dataset.tier).toBe("error");
  expect(area.contains(banner)).toBe(true);
  expect(within(area).getByTestId("workbook-message-area-queued").textContent).toBe(language === "fr" ? "+1 de plus" : "+1 more");
  expect(screen.getByTestId("workbook-message-layer").contains(area)).toBe(true);
  const saved = screen.getByText(status);
  expect(document.querySelector('[role="status"]')).toBe(saved);
  expect(saved.closest("header")).not.toBeNull();
  expect(session.snapshot().workbook).toBe(before);
  expect((await library()).workbooks).toHaveLength(2);
  const refusalDismiss = within(banner as HTMLElement).getByRole("button", {name: dismiss});
  expect(refusalDismiss.className).toContain("focus-visible:ring-2");
  expect(refusalDismiss.className).toContain("focus-visible:ring-danger");
  expect(refusalDismiss.className).toContain("focus-visible:ring-offset-2");
  refusalDismiss.focus();
  await userEvent.keyboard("{Enter}");
  expect(screen.getAllByRole("alert")).toHaveLength(1);
  const notice = screen.getByTestId("unopenable-workbook-notice");
  expect(notice.textContent).toBe(startupText);
  expect(screen.getByTestId("workbook-message-area").dataset.tier).toBe("warning");
  expect(document.activeElement).toBe(screen.getByTestId("workbook-grid"));
  const startupDismiss = within(notice).getByRole("button", {name: dismiss});
  expect(startupDismiss.className).toContain("focus-visible:ring-2");
  expect(startupDismiss.className).toContain("focus-visible:ring-warning");
  expect(startupDismiss.className).toContain("focus-visible:ring-offset-2");
  startupDismiss.focus();
  await userEvent.keyboard("{Enter}");
  await vi.waitFor(() => expect(screen.queryAllByRole("alert")).toHaveLength(0));
  expect(document.activeElement).toBe(screen.getByTestId("workbook-grid"));
});
