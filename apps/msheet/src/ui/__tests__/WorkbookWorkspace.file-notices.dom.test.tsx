// @vitest-environment jsdom
// After opening a disk file the user edits a browser copy, and a clean download is confirmed; loss diagnostics keep
// their warning row, which then carries the browser-copy sentence as its first line (one row: an information row
// would expire behind the warning).
import {act, cleanup, render} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import type {WorkbookFileNotice} from "../WorkbookFileWarnings";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("File notice tests must not load the legacy store.");});

let session: WorkbookSession, controller: WorkbookInteractionController;
beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, () => {}); controller = new WorkbookInteractionController(session, () => {});});
afterEach(() => {cleanup(); controller.dispose(); session.dispose(); vi.useRealTimers(); vi.restoreAllMocks();});

type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
const element = (props: Props = {}) => <WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
  persistenceState="saved" viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} {...props} />;
const diagnostics = [{code: "tables-and-filters", message: "One filter exported.", sheetName: "Sales"}];
const area = () => document.querySelector<HTMLElement>('[data-testid="workbook-message-area"]');
const rows = () => {
  const shown = area();
  return shown ? {tier: shown.dataset.tier, text: shown.querySelector('[data-testid="workbook-message-text"]')!.textContent,
    queued: shown.querySelector('[data-testid="workbook-message-area-queued"]')?.textContent ?? null} : null;
};
const COPY = "You are editing a copy saved in this browser. The original file “Budget.xlsx” is not changed.";

it("tells the user a cleanly opened file is a browser copy, as an information row that times out", () => {
  vi.useFakeTimers({shouldAdvanceTime: true});
  const view = render(element());
  view.rerender(element({fileNotice: {fileName: "Budget.xlsx", operation: "open", diagnostics: []}}));
  expect(rows()).toEqual({tier: "info", text: COPY, queued: null});
  expect(view.getByTestId("workbook-file-opened").getAttribute("role")).toBe("status");
  act(() => {vi.advanceTimersByTime(5_100);});
  expect(rows()).toBeNull();
});

it("shows the notice the host passes when the workspace mounts for the opened workbook", () => {
  render(element({fileNotice: {fileName: "Budget.msheet", operation: "open", diagnostics: []}}));
  expect(rows()).toEqual({tier: "info", queued: null,
    text: "You are editing a copy saved in this browser. The original file “Budget.msheet” is not changed."});
});

it("puts the browser-copy sentence first in the one warning row when the opened file has diagnostics", () => {
  vi.useFakeTimers({shouldAdvanceTime: true});
  const view = render(element());
  view.rerender(element({fileNotice: {fileName: "Budget.xlsx", operation: "open", diagnostics}}));
  const warnings = view.getByTestId("workbook-file-warnings");
  expect(rows()).toMatchObject({tier: "warning", queued: null});
  expect(Array.from(warnings.querySelector('[data-testid="workbook-message-text"]')!.children).map(child => child.tagName)).toEqual(["P", "DETAILS"]);
  expect(view.getByTestId("workbook-file-copy-notice").textContent).toBe(COPY);
  expect(view.queryByTestId("workbook-file-opened")).toBeNull();
  // The sentence is not lost behind the warning: it stays as long as the warning row.
  act(() => {vi.advanceTimersByTime(6_000);});
  expect(view.getByTestId("workbook-file-copy-notice").textContent).toBe(COPY);
});

it.each([
  ["en", "Downloaded Q3.msheet"],
  ["fr", "Fichier téléchargé : Q3.msheet"],
] as const)("confirms a clean download in %s; a download with diagnostics shows only its warning row", (displayLanguage, text) => {
  const view = render(element({displayLanguage}));
  view.rerender(element({displayLanguage, fileNotice: {fileName: "Q3.msheet", operation: "save", diagnostics: []}}));
  expect(rows()).toEqual({tier: "info", text, queued: null});
  view.getByTestId("workbook-file-downloaded").querySelector("button")!.click();
  view.rerender(element({displayLanguage, fileNotice: {fileName: "Q3.xlsx", operation: "save", diagnostics}}));
  expect(rows()).toMatchObject({tier: "warning", queued: null});
  expect(view.queryByTestId("workbook-file-downloaded")).toBeNull();
  expect(view.queryByTestId("workbook-file-copy-notice")).toBeNull();
});

it("words the browser-copy notice in French and shows none for a cancelled open", () => {
  const view = render(element({displayLanguage: "fr"}));
  const cancelled: WorkbookFileNotice = {fileName: "Budget.xlsx", operation: "cancel", diagnostics: []};
  view.rerender(element({displayLanguage: "fr", fileNotice: cancelled}));
  expect(rows()).toEqual({tier: "info", text: "Ouverture annulée", queued: null});
  view.rerender(element({displayLanguage: "fr", fileNotice: {fileName: "Budget.xlsx", operation: "open", diagnostics: []}}));
  expect(rows()).toEqual({tier: "info", queued: "+1 de plus",
    text: "Vous modifiez une copie enregistrée dans ce navigateur. Le fichier d’origine « Budget.xlsx » n’est pas modifié."});
});

it("shows the replacement removal error before the successful-open notice and retains XLSX warnings", () => {
  const view = render(element());
  view.rerender(element({fileNotice: {fileName: "Budget.xlsx", operation: "open", diagnostics, replacementRemovalFailed: true}}));
  expect(rows()).toEqual({tier: "error", text: "The file was opened, but the previous saved copy could not be removed.", queued: "+1 more"});
  expect(view.getAllByTestId("workbook-replacement-error")).toHaveLength(1);
  const dismiss = view.getByTestId("workbook-replacement-error").querySelector("button")!;
  act(() => dismiss.click());
  expect(view.queryByTestId("workbook-replacement-error")).toBeNull();
  expect(view.getAllByTestId("workbook-file-warnings")).toHaveLength(1);
  expect(rows()).toEqual({tier: "warning", text: "You are editing a copy saved in this browser. The original file “Budget.xlsx” is not changed.1 compatibility warningSales: One filter exported.", queued: null});
});
