// @vitest-environment jsdom
// Version history in the mounted workspace with the real library host: Save confirms without waiting for its snapshot,
// and a snapshot failure shows the host's warning until dismissed.
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import type {WorkbookSession} from "@msheet/session/runtime";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); mockGridLayout();
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); installIndexedDb();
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
  const screen = within(element);
  await waitFor(() => expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved"));
  return screen;
};
/** Types `input` into A1 and presses mod+S. */
const editAndSave = (screen: ReturnType<typeof within>, input: string) => {
  act(() => {session.beginEdit(input);});
  fireEvent.keyDown(within(screen.getByTestId("workbook-grid")).getByLabelText("Cell editor"), {key: "s", ctrlKey: true});
};

it("confirms Save while its version-history snapshot is still being written, and keeps the confirmation", async () => {
  let release!: () => void;
  const held = new Promise<void>(resolve => {release = resolve;});
  const snapshots: string[] = [];
  const snapshot = IndexedDbWorkbookLibrary.prototype.snapshot;
  // Only Save's snapshot is held; the edit's autosave snapshot goes through.
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "snapshot").mockImplementation(async function (this: IndexedDbWorkbookLibrary, ...args) {
    snapshots.push(args[2]); if (args[2] === "manual") await held; return snapshot.apply(this, args);
  });
  const screen = await mount();
  editAndSave(screen, "42");
  await waitFor(() => expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("All changes are saved in this browser."));
  await waitFor(() => expect(snapshots).toEqual(["auto", "manual"]));
  for (let index = 0; index < 20; index++) await act(async () => {await Promise.resolve();});
  expect(screen.getByTestId("workbook-save-confirmation").textContent).toBe("All changes are saved in this browser.");
  expect(screen.queryByTestId("workbook-history-warning")).toBeNull();
  await act(async () => {release(); await held;});
});

it("shows the host's warning when a snapshot cannot be kept, and dismissing it clears it", async () => {
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "snapshot").mockRejectedValue(new Error("Storage failed."));
  const screen = await mount();
  editAndSave(screen, "42");
  // Save's confirmation shows first; the warning is queued behind it.
  const confirmation = await screen.findByTestId("workbook-save-confirmation");
  await waitFor(() => expect(screen.getByRole("button", {name: /^Show next message \(1 more\)/})).toBeTruthy());
  fireEvent.click(within(confirmation).getByRole("button", {name: "Dismiss notification"}));
  const warning = await screen.findByTestId("workbook-history-warning");
  expect(within(warning).getByTestId("workbook-message-text").textContent)
    .toBe("A version of this workbook could not be kept in its version history (browser storage may be full). Your changes are saved.");
  expect(screen.getByTestId("workbook-save-state").dataset.saveState).toBe("saved");
  fireEvent.click(within(warning).getByRole("button", {name: "Dismiss notification"}));
  await waitFor(() => expect(screen.queryByTestId("workbook-history-warning")).toBeNull());
});
