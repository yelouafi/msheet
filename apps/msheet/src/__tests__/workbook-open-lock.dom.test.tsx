// @vitest-environment jsdom
// The real workspace (not a stand-in) behind the open lock: document shortcuts, focus, Escape and the header.
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import type {WorkbookSession} from "@msheet/session/runtime";
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {activeStoredWorkbook} from "./workbook-library-test-storage";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); mockGridLayout();
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); installIndexedDb();
  vi.spyOn(console, "error").mockImplementation(() => {});
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "en"}));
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
/** A file whose read stays suspended until released. */
const suspendedFile = (name: string, bytes: Uint8Array) => {
  let release!: () => void, started = false;
  const file = new File([], name, {type: "application/vnd.msheet"});
  Object.defineProperty(file, "size", {value: bytes.length});
  Object.defineProperty(file, "arrayBuffer", {value: () => {started = true; return new Promise<ArrayBuffer>(resolve => {release = () => resolve(new Uint8Array(bytes).buffer);});}});
  return {file, release: () => release(), started: () => started};
};

it("ignores document shortcuts while a file opens, then lets the open succeed", async () => {
  const screen = await mount();
  const before = await activeStoredWorkbook(), snapshot = session.snapshot(), sessionBefore = session;
  const opening = suspendedFile("Large.msheet", before.document);
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [opening.file]}});
  await waitFor(() => expect(opening.started()).toBe(true));
  expect(screen.getByTestId("workbook-workspace-root").hasAttribute("inert")).toBe(true);
  // Alt+= (AutoSum) is a document-level shortcut: inert does not stop it, the workspace must.
  fireEvent.keyDown(document.body, {key: "=", code: "Equal", altKey: true});
  expect(session.snapshot()).toBe(snapshot); expect(session.snapshot().editing).toBeFalsy();
  await act(async () => {opening.release();});
  await waitFor(() => expect(screen.getByTestId("workbook-workspace-root").hasAttribute("inert")).toBe(false));
  expect(screen.queryByTestId("workbook-open-cancelled")).toBeNull();
  expect(session).not.toBe(sessionBefore);
  expect((await activeStoredWorkbook()).entry.fileName).toBe("Large.msheet");
});

it("focuses Cancel when the notice appears, cancels on Escape, shows Open cancelled and returns focus to the grid", async () => {
  const screen = await mount();
  const before = await activeStoredWorkbook(), sessionBefore = session;
  const opening = suspendedFile("Large.msheet", before.document);
  fireEvent.change(screen.getByTestId("workbook-open-file"), {target: {files: [opening.file]}});
  await waitFor(() => expect(screen.getByTestId("workbook-open-progress")).toBeTruthy());
  const cancel = within(screen.getByTestId("workbook-open-progress")).getByRole("button", {name: "Cancel"});
  expect(document.activeElement).toBe(cancel);
  expect(screen.getByTestId("workbook-open-lock").getAttribute("aria-hidden")).toBe("true");
  expect(screen.getByTestId("workbook-open-lock").className).toContain("cursor-progress");
  // The header says nothing about saving during an open.
  expect(screen.queryByTestId("workbook-save-state")?.textContent ?? "").not.toContain("Saving");
  fireEvent.keyDown(document.activeElement!, {key: "Escape", code: "Escape"});
  await waitFor(() => expect(screen.queryByTestId("workbook-open-progress")).toBeNull());
  await waitFor(() => expect(screen.getByTestId("workbook-open-cancelled").textContent).toBe("Open cancelled"));
  expect(screen.getByTestId("workbook-workspace-root").hasAttribute("inert")).toBe(false);
  await waitFor(() => expect(document.activeElement).toBe(screen.getByTestId("workbook-grid")));
  expect(session).toBe(sessionBefore); expect(await activeStoredWorkbook()).toEqual(before);
  opening.release();
});
