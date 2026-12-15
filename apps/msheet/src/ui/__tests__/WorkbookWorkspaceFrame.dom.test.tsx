// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {useSyncExternalStore} from "react";
import {installIndexedDb} from "../../browser-persistence/__tests__/indexeddb-test-storage";
import {IndexedDbWorkbookLibrary} from "../../browser-persistence/workbook-library";
import {openWorkbookLibraryHost, type WorkbookLibraryHost, type WorkbookOpenProgress} from "../../browser-persistence/workbook-library-host";
import {WorkbookWorkspaceFrame} from "../WorkbookWorkspaceFrame";

let host: WorkbookLibraryHost | undefined;
afterEach(async () => {cleanup(); host?.dispose(); await host?.flush(); host = undefined; vi.unstubAllGlobals();});

it.each([
  ["en", "Opening Large.msheet — Reading file", "Opening Large.msheet", "Reading file", "Preparing workbook", "Calculating", "Saving", "Cancel"],
  ["fr", "Ouverture de Large.msheet — Lecture du fichier", "Ouverture de Large.msheet", "Lecture du fichier", "Préparation du classeur", "Calcul en cours", "Enregistrement", "Annuler"],
] as const)("shows every open stage in %s outside the inert root; Cancel unlocks the unchanged workbook", async (language, readingStatus, visibleTitle, reading, preparing, calculating, saving, cancel) => {
  const repository = new IndexedDbWorkbookLibrary(installIndexedDb());
  host = await openWorkbookLibraryHost(repository, {runtime: {}, onError: error => {throw error;}});
  const opened = host, entry = host.entry, session = host.session, stored = await repository.get(entry.id), entries = await host.list();
  function Host() {
    useSyncExternalStore(opened.subscribe, () => opened.progress);
    return <WorkbookWorkspaceFrame busy={opened.busy} progress={opened.progress} onCancel={opened.cancelOpen} displayLanguage={language}>
      <input aria-label="Cell edit" />
    </WorkbookWorkspaceFrame>;
  }
  const view = render(<Host />);
  const status = view.getByTestId("workbook-open-status");
  expect(status.getAttribute("role")).toBe("status"); expect(status.textContent).toBe("");
  let release!: (value: ArrayBuffer) => void;
  const result = opened.import({name: "Large.msheet", size: stored.document.length,
    arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = resolve;})} as File);
  await waitFor(() => expect(status.textContent).toBe(readingStatus));
  const root = view.getByTestId("workbook-workspace-root"), notice = view.getByTestId("workbook-open-progress");
  expect(root.hasAttribute("inert")).toBe(true); expect(root.hasAttribute("aria-busy")).toBe(false);
  expect(root.contains(notice)).toBe(false); expect(view.getAllByRole("button")).toHaveLength(1);
  // The file name is read once (by the status); the visible text is hidden from assistive technology.
  expect(notice.querySelector('[aria-hidden="true"]')?.textContent).toContain(visibleTitle);
  expect(notice.querySelector('[aria-hidden="true"]')?.textContent).toContain(reading);
  expect(view.getByTestId("kit-spinner").className).toContain("motion-reduce:animate-none");
  const lock = view.getByTestId("workbook-open-lock");
  expect(root.contains(lock)).toBe(false); expect(lock.className).toContain("cursor-progress"); expect(lock.className).toContain("bg-backdrop");
  expect((view.getByRole("button", {name: cancel}) as HTMLButtonElement).disabled).toBe(false);
  expect(view.getByRole("button", {name: cancel}).getAttribute("aria-keyshortcuts")).toBe("Escape");
  expect(notice.querySelector("kbd")?.textContent).toBe("Esc");
  await waitFor(() => expect(release).toBeTypeOf("function"));
  fireEvent.click(view.getByRole("button", {name: cancel}));
  expect(await result).toBeNull();
  await waitFor(() => expect(root.hasAttribute("inert")).toBe(false));
  expect(view.queryByTestId("workbook-open-progress")).toBeNull(); expect(view.queryByTestId("workbook-open-lock")).toBeNull();
  expect(status.textContent).toBe("");
  expect(opened.session).toBe(session); expect(opened.entry).toBe(entry); expect(await opened.list()).toEqual(entries); expect(await opened.list()).toHaveLength(1);
  release(new Uint8Array(stored.document).buffer);
  // The same frame translates every later stage without changing layout.
  for (const [stage, label] of [["preparing", preparing], ["calculating", calculating], ["saving", saving]] as const) {
    const progress: WorkbookOpenProgress = {fileName: "Large.msheet", phase: stage, stage};
    view.rerender(<WorkbookWorkspaceFrame busy progress={progress} onCancel={opened.cancelOpen} displayLanguage={language}><input aria-label="Cell edit" /></WorkbookWorkspaceFrame>);
    expect(view.getByTestId("workbook-open-status").textContent).toContain(label);
    expect(view.getByTestId("workbook-workspace-root").contains(view.getByTestId("workbook-open-progress"))).toBe(false);
  }
});

const frame = (progress: WorkbookOpenProgress | null, onCancel = () => {}, busy = progress !== null) =>
  <WorkbookWorkspaceFrame busy={busy} progress={progress} onCancel={onCancel} displayLanguage="en">
    <div data-testid="workbook-grid-region"><div data-testid="workbook-grid" tabIndex={0} /></div>
  </WorkbookWorkspaceFrame>;
const reading: WorkbookOpenProgress = {fileName: "Annual budget 2026 (final, reviewed).xlsx", phase: "reading", stage: "reading"};

it("focuses Cancel when the notice appears, cancels on Escape and returns focus to the grid afterwards", () => {
  const onCancel = vi.fn();
  const view = render(frame(null, onCancel));
  const grid = view.getByTestId("workbook-grid"); grid.focus();
  view.rerender(frame(reading, onCancel));
  expect(document.activeElement).toBe(view.getByRole("button", {name: "Cancel"}));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(onCancel).toHaveBeenCalledTimes(1);
  fireEvent.keyDown(document.body, {key: "a"});
  expect(onCancel).toHaveBeenCalledTimes(1);
  view.rerender(frame(null, onCancel));
  expect(document.activeElement).toBe(grid);
});

it("keeps the file extension visible when the name truncates and anchors the notice to the grid region's top edge", () => {
  const rect = {top: 96, left: 40, width: 700, height: 400, right: 740, bottom: 496, x: 40, y: 96, toJSON: () => ({})} as DOMRect;
  const view = render(frame(null));
  vi.spyOn(view.getByTestId("workbook-grid-region"), "getBoundingClientRect").mockReturnValue(rect);
  view.rerender(frame(reading));
  const layer = view.getByTestId("workbook-open-notice-layer");
  expect([layer.style.top, layer.style.left, layer.style.width]).toEqual(["96px", "40px", "700px"]);
  const name = view.getByTitle(reading.fileName);
  expect(name.children).toHaveLength(2);
  expect(name.children[0]!.className).toContain("truncate"); expect(name.children[0]!.textContent).toBe("Annual budget 2026 (final, reviewed)");
  expect(name.children[1]!.className).toContain("shrink-0"); expect(name.children[1]!.textContent).toBe(".xlsx");
});
